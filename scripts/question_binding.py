#!/usr/bin/env python3
"""Strict question binding between a parsed questionnaire and a theme.

CONTRACT (the bug this fixes):
* parser yields questions in workbook order, keyed by display index q01..qNN.
* theme yields questions in workbook-row order of Sheet1, which may NOT
  agree with the questionnaire's original source-number order
  (e.g. adherence theme stores 1,3,5,9,2,4,6,7,8,10).

Therefore binding MUST use the theme's `source_question_number` to look the
question up in the questionnaire, never the parser-assigned `question_ref`.

After locating by number, the theme question text and the questionnaire
question text must agree under normalization:
  - exact   : raw strings equal
  - normalized: equal after NFKC + zero-width strip + punctuation unification
  - none    : reject (no fuzzy fallback per user spec, G-2)

Only `exact` and `normalized` matches are allowed to bind. `fuzzy` similarity
is computed only to populate suggestion candidates in the error message.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any

ZERO_WIDTH = ("\u200b", "\u200c", "\u200d", "\ufeff")

# Punctuation unification table (中文标点 → ASCII)
PUNCT_MAP = {
    "（": "(", "）": ")",
    "，": ",",
    "。": ".",
    "：": ":",
    "；": ";",
    "？": "?",
    "！": "!",
    "“": '"', "”": '"',
    "‘": "'", "’": "'",
    "—": "-", "–": "-",
    "、": ",",
    "《": "<", "》": ">",
    "【": "[", "】": "]",
    "「": "[", "」": "]",
    "『": "[", "』": "]",
    "\u3000": " ",  # full-width space
    "\t": " ",
}


def normalize_text(value: Any) -> str:
    """NFKC + zero-width strip + whitespace collapse + punctuation unify."""
    if value is None:
        return ""
    s = str(value)
    for z in ZERO_WIDTH:
        s = s.replace(z, "")
    s = unicodedata.normalize("NFKC", s)
    s = "".join(PUNCT_MAP.get(ch, ch) for ch in s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def text_match_kind(a: str, b: str) -> str:
    """Return 'exact' | 'normalized' | 'none'."""
    if a == b:
        return "exact"
    if normalize_text(a) == normalize_text(b):
        return "normalized"
    return "none"


def _char_overlap(a: str, b: str) -> float:
    sa, sb = set(a), set(b)
    if not sa or not sb:
        return 0.0
    return len(sa & sb) / max(len(sa), len(sb))


def _suggest(theme_text: str, candidates: list[dict], top: int = 3) -> list[dict]:
    """Best-effort suggestions for error messages only. Never used to bind."""
    norm_theme = normalize_text(theme_text)
    scored = []
    for q in candidates:
        scored.append((
            _char_overlap(norm_theme, normalize_text(q.get("text", ""))),
            q,
        ))
    scored.sort(key=lambda x: x[0], reverse=True)
    return [
        {"number": q["number"], "text": q.get("text", ""), "overlap": round(score, 3)}
        for score, q in scored[:top]
    ]


def bind(theme: dict, questionnaire: dict) -> dict:
    """Return {'bindings': [...], 'errors': [...]}.

    `errors` is a list of dicts with the standard preflight shape so the caller
    can merge them straight into content_preflight.json.
    """
    by_number: dict[int, dict] = {
        q["number"]: q for q in questionnaire.get("questions", [])
    }

    bindings: list[dict] = []
    errors: list[dict] = []

    for tq in theme.get("questions", []):
        tref = tq["question_ref"]
        src_num = tq["source_question_number"]
        wq = by_number.get(src_num)
        if wq is None:
            suggestions = _suggest(tq["question_text"], list(by_number.values()))
            errors.append({
                "location": f"binding.{tref}",
                "actual": f"questionnaire has no number={src_num}",
                "expected": f"题号 {src_num}，题干『{tq['question_text']}』",
                "fix": "检查问卷题号是否与主题库 source_question_number 一致",
                "suggestions": suggestions,
                "message": (
                    f"binding.{tref}：问卷未找到题号 {src_num}；"
                    f"期望题干『{tq['question_text']}』；检查问卷与主题库的题号对齐"
                ),
            })
            continue

        kind = text_match_kind(tq["question_text"], wq.get("text", ""))
        if kind == "none":
            errors.append({
                "location": f"binding.{tref}.text",
                "actual": wq.get("text", ""),
                "expected": tq["question_text"],
                "fix": "对齐问卷题干与主题库题干（仅允许 exact 或 normalized 匹配）",
                "match_kind": "none",
                "message": (
                    f"binding.{tref}：题干不一致；"
                    f"问卷题号 {src_num} 题干『{wq.get('text','')}』；"
                    f"主题库题干『{tq['question_text']}』；仅允许 exact/normalized 匹配"
                ),
            })
            continue

        bindings.append({
            "theme_ref": tref,
            "theme_source_number": src_num,
            "display_number": tq["display_number"],
            "analysis_title": tq["analysis_title"],
            "dimension_id": tq["dimension_id"],
            "dimension_name": tq["dimension_name"],
            "theme_question_text": tq["question_text"],
            "questionnaire_number": wq["number"],
            "questionnaire_text": wq.get("text", ""),
            "text_match": kind,
            "options": wq.get("options", []),
            "total": wq.get("total"),
            "question_type": tq.get("question_type"),  # may be None
        })

    return {
        "theme": theme.get("theme"),
        "theme_question_count": len(theme.get("questions", [])),
        "binding_count": len(bindings),
        "passed": not errors,
        "errors": errors,
        "bindings": bindings,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Bind questionnaire to theme.")
    parser.add_argument("--questionnaire", required=True)
    parser.add_argument("--theme-name", required=True)
    parser.add_argument("--theme-library", required=True)
    parser.add_argument("--output", required=True)
    args = parser.parse_args()

    quest = json.loads(Path(args.questionnaire).read_text(encoding="utf-8"))
    lib = json.loads(Path(args.theme_library).read_text(encoding="utf-8"))
    theme = next((t for t in lib["themes"] if t["theme"] == args.theme_name), None)
    if theme is None:
        print(f"theme not found: {args.theme_name}", file=sys.stderr)
        return 2
    result = bind(theme, quest)
    Path(args.output).write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(args.output)
    return 0 if result["passed"] else 2


if __name__ == "__main__":
    sys.exit(main())
