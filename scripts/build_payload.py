#!/usr/bin/env python3
"""Combine theme + questionnaire + content + bindings into a render payload.

CRITICAL: this module pulls option data via `question_binding.bind()`, NOT by
matching question_ref to question_ref. The parser-assigned q01..qNN refs in
the questionnaire JSON are *positional* in the workbook; they do NOT line up
with the theme library's refs whenever the theme reorders questions
(adherence theme is the canonical example: 1,3,5,9,2,4,6,7,8,10).

P0 (2026-07): date formatters, criteria cleanup, theme-library-driven
dimension intros / category headers / category labels.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

SKILL_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_ROOT / "scripts"))

from question_binding import bind  # noqa: E402


# ---------------------------------------------------------------------------
# Date formatters (P0-1)
# ---------------------------------------------------------------------------
_DATE_RANGE_RE = re.compile(
    r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?\s*[-–—至到]\s*"
    r"(\d{1,2})\s*月\s*(\d{1,2})\s*日?"
)


def _format_cover_period(survey_period: str) -> str:
    """Convert '2026年04月01日-04月30日' → '2026.04.01-04.30'."""
    if not survey_period:
        return ""
    m = _DATE_RANGE_RE.search(survey_period)
    if m:
        y1, mo1, d1, mo2, d2 = m.groups()
        return f"{y1}.{int(mo1):02d}.{int(d1):02d}-{int(mo2):02d}.{int(d2):02d}"
    return survey_period  # fallback: pass through unchanged


def _format_survey_month(survey_period: str) -> str:
    """Convert '2026年04月01日-04月30日' → '2026年4月' (no leading zero)."""
    if not survey_period:
        return ""
    m = _DATE_RANGE_RE.search(survey_period)
    if m:
        y1, mo1 = m.group(1), m.group(2)
        return f"{y1}年{int(mo1)}月"
    return survey_period


# ---------------------------------------------------------------------------
# Criteria cleanup (P0-3)
# ---------------------------------------------------------------------------
_CRITERIA_PREFIX_RE = re.compile(r"^[A-D]\.\s*")


def _clean_criteria(text: str) -> str:
    """Strip leading 'A.' / 'B.' / 'C.' / 'D.' from criteria text."""
    if not text:
        return text
    return _CRITERIA_PREFIX_RE.sub("", text).strip()


# ---------------------------------------------------------------------------
def _load_theme(library_path: Path, theme_name: str) -> dict:
    lib = json.loads(library_path.read_text(encoding="utf-8"))
    for t in lib["themes"]:
        if t["theme"] == theme_name:
            return t
    raise KeyError(f"theme '{theme_name}' not found in library")


def build(content: dict, questionnaire: dict, theme: dict) -> dict:
    meta = content.get("meta", {}) or {}
    analysis = content.get("question_analysis", {}) or {}

    binding_report = bind(theme, questionnaire)
    if not binding_report["passed"]:
        # We still build a partial payload, but caller is expected to have
        # rejected the run during preflight. We mark the failure so any
        # downstream consumer can see it.
        pass
    bindings_by_ref = {b["theme_ref"]: b for b in binding_report["bindings"]}

    raw_period = meta.get("survey_period", "")

    cover = {
        "theme_short": meta.get("theme", ""),
        "region": meta.get("region", ""),
        "period": _format_cover_period(raw_period),
        "service_provider": meta.get("service_provider", ""),
        "product": meta.get("product", ""),
        "brand": meta.get("brand", ""),
    }
    survey_info = {
        "region": meta.get("region", ""),
        "product": meta.get("product", ""),
        "brand": meta.get("brand", ""),
        "valid_count": meta.get("valid_count", 0),
        "survey_period": _format_survey_month(raw_period),
        "process": "明确主题目标→确定问卷调研方式并分配任务→发放问卷→回收统计分析→解读结果形成报告",
    }

    dimensions = []
    for dim in theme["dimensions"]:
        questions: list[dict] = []
        for qref in dim["question_refs"]:
            tq = next(q for q in theme["questions"] if q["question_ref"] == qref)
            b = bindings_by_ref.get(qref)
            ablock = analysis.get(qref, {}) or {}
            options = b["options"] if b else []

            # --- category labels: theme_library wins (P1) ---
            lib_labels = tq.get("category_labels")  # list[str] or None
            ai_labels = ablock.get("category_labels", []) or []
            if lib_labels:
                labels = lib_labels
            else:
                labels = ai_labels

            # --- category header: theme_library wins (P1) ---
            lib_header = tq.get("category_header")  # str or None
            if lib_header:
                table_header = [lib_header, "评价标准", "患者人数", "占比"]
            else:
                table_header = ["分类", "评价标准", "患者人数", "占比"]

            rows = []
            for j, opt in enumerate(options):
                rows.append({
                    "category": labels[j] if j < len(labels) else f"分类{j+1}",
                    "criteria": _clean_criteria(opt.get("text", "")),
                    "count": opt.get("count", 0),
                    "pct": opt.get("pct", ""),
                })
            questions.append({
                "ref": qref,
                "display_number": tq["display_number"],
                "source_number": tq["source_question_number"],
                "questionnaire_number": b["questionnaire_number"] if b else None,
                "analysis_title": tq["analysis_title"],
                "question_text": tq["question_text"],
                "intro": ablock.get("intro", ""),
                "table_header": table_header,
                "rows": rows,
                "insights": ablock.get("insights", []) or [],
            })
        dimensions.append({
            "dimension_id": dim["dimension_id"],
            "dimension_name": dim["dimension_name"],
            "intro": dim.get("intro", ""),  # P1: from theme_library
            "questions": questions,
        })

    summary = content.get("summary", {}) or {}

    payload = {
        "meta": meta,
        "cover": cover,
        "overview": content.get("overview", ""),
        "background": list(content.get("background", []) or []),
        "objectives": list(content.get("objectives", []) or []),
        "survey_info": survey_info,
        "dimensions": dimensions,
        "summary": {
            "overall": summary.get("overall", ""),
            "strengths": list(summary.get("strengths", []) or []),
            "gaps": list(summary.get("gaps", []) or []),
            "recommendations": list(summary.get("recommendations", []) or []),
            "outlook": list(summary.get("outlook", []) or []),
        },
        "theme": {
            "theme": theme["theme"],
            "brand": theme["brand"],
            "product": theme["product"],
            "dimension_count": len(theme["dimensions"]),
            "question_count": len(theme["questions"]),
        },
        "binding_passed": binding_report["passed"],
    }
    return payload


def main() -> int:
    parser = argparse.ArgumentParser(description="Build render payload.")
    parser.add_argument("--content", required=True)
    parser.add_argument("--questionnaire", required=True)
    parser.add_argument("--theme-name", required=True)
    parser.add_argument("--theme-library", default=str(SKILL_ROOT / "data/theme_library.json"))
    parser.add_argument("--output", required=True)
    args = parser.parse_args()

    content = json.loads(Path(args.content).read_text(encoding="utf-8"))
    questionnaire = json.loads(Path(args.questionnaire).read_text(encoding="utf-8"))
    theme = _load_theme(Path(args.theme_library), args.theme_name)

    payload = build(content, questionnaire, theme)
    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
