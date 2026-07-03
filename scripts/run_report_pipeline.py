#!/usr/bin/env python3
"""End-to-end pipeline orchestrator.

Stages:
  1. Parse questionnaire xlsx          -> questionnaire.json
  2. Load + merge CLI overrides into   -> content (in memory)
  3. Theme lookup (strict normalize)
  4. Content preflight                 -> content_preflight.json
  5. Build payload                     -> report_payload.json
  6. Template preflight                -> template_preflight.json
  7. Render                            -> report.docx (in run-dir)
  8. Final validate                    -> final_validation.json
  9. On success: copy to --output-docx; emit run_manifest.json
"""
from __future__ import annotations

import argparse
import datetime as _dt
import hashlib
import json
import shutil
import sys
import time
from pathlib import Path

SKILL_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_ROOT / "scripts"))

from parse_questionnaire import parse_sheet
from parse_report_content import load as load_content
from load_theme_library import load_library, find_theme
from preflight_content import run_preflight
from build_payload import build as build_payload
from template_preflight import run as run_template_preflight
from render_from_template import render
from final_validate_docx import validate as validate_report


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _slug(text: str) -> str:
    keep = []
    for ch in text:
        if ch.isalnum() or ch in "-_":
            keep.append(ch)
        else:
            keep.append("-")
    s = "".join(keep)
    return s[:60].strip("-")


def _recursive_str_replace(obj: object, old: str, new: str) -> None:
    """Walk dicts/lists/strings recursively, replacing old→new in place (P1-1)."""
    if isinstance(obj, dict):
        for k, v in obj.items():
            if isinstance(v, str):
                obj[k] = v.replace(old, new)
            elif isinstance(v, (dict, list)):
                _recursive_str_replace(v, old, new)
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            if isinstance(v, str):
                obj[i] = v.replace(old, new)
            elif isinstance(v, (dict, list)):
                _recursive_str_replace(v, old, new)


def main() -> int:
    parser = argparse.ArgumentParser(description="Jiangsu Kangcai patient report pipeline.")
    parser.add_argument("questionnaire", help="path to questionnaire xlsx")
    parser.add_argument("content", help="path to report_content.json")
    parser.add_argument("--output-docx", required=True)
    parser.add_argument("--theme", help="override meta.theme")
    parser.add_argument("--product", help="override meta.product")
    parser.add_argument("--brand", help="override meta.brand")
    parser.add_argument("--region", help="override meta.region")
    parser.add_argument("--survey-period", help="override meta.survey_period")
    parser.add_argument("--valid-count", type=int, help="override meta.valid_count")
    parser.add_argument("--service-provider", help="override meta.service_provider")
    parser.add_argument("--run-dir", help="explicit run directory (default tmp/runs/<ts>-<slug>)")
    parser.add_argument("--template", default=str(SKILL_ROOT / "assets/templates/kangcai-report-template.docx"))
    parser.add_argument("--manifest", default=str(SKILL_ROOT / "assets/templates/manifest.json"))
    parser.add_argument("--theme-library", default=str(SKILL_ROOT / "data/theme_library.json"))
    args = parser.parse_args()

    stage_timings: dict[str, float] = {}

    # ------------------------------------------------------------------ 1
    t0 = time.time()
    questionnaire_xlsx = Path(args.questionnaire).resolve()
    content_path = Path(args.content).resolve()
    quest = parse_sheet(questionnaire_xlsx)
    stage_timings["parse_questionnaire"] = time.time() - t0

    # ------------------------------------------------------------------ 2 (load)
    t0 = time.time()
    content = load_content(content_path)
    meta = content.setdefault("meta", {})
    # Snapshot original values so we can propagate overrides into the text body.
    _orig_meta = dict(meta)
    overrides = {
        "theme": args.theme,
        "product": args.product,
        "brand": args.brand,
        "region": args.region,
        "survey_period": args.survey_period,
        "valid_count": args.valid_count,
        "service_provider": args.service_provider,
    }
    for k, v in overrides.items():
        if v is not None and str(v) != str(meta.get(k)):
            old_val = str(_orig_meta.get(k, ""))
            new_val = str(v)
            meta[k] = v
            # Recursively replace old→new in every string field of the content
            # so the text body stays consistent with meta (P1-1 fix).
            if old_val:
                _recursive_str_replace(content, old_val, new_val)
            else:
                meta[k] = v

    # Fallback brand from theme library if missing
    lib = load_library(Path(args.theme_library))
    theme_name = meta.get("theme")
    if not theme_name:
        print("meta.theme missing (use --theme or set in content)", file=sys.stderr)
        return 2

    theme = find_theme(lib, theme_name)
    meta.setdefault("brand", theme["brand"])
    meta.setdefault("product", theme["product"])
    meta.setdefault("service_provider", lib.get("service_provider_default", "江苏康彩生物科技有限公司"))
    # Sample size fallback: if questionnaire knows it and meta doesn't
    if not meta.get("valid_count") and quest.get("sample_size"):
        meta["valid_count"] = quest["sample_size"]
    stage_timings["load_inputs"] = time.time() - t0

    # ------------------------------------------------------------------ run dir
    ts = _dt.datetime.now().strftime("%Y%m%dT%H%M%S")
    slug = _slug(theme_name)
    run_dir = Path(args.run_dir) if args.run_dir else SKILL_ROOT / "tmp" / "runs" / f"{ts}-{slug}"
    run_dir.mkdir(parents=True, exist_ok=True)

    (run_dir / "questionnaire.json").write_text(json.dumps(quest, ensure_ascii=False, indent=2), encoding="utf-8")
    (run_dir / "theme_config.json").write_text(json.dumps(theme, ensure_ascii=False, indent=2), encoding="utf-8")

    # ------------------------------------------------------------------ 4
    t0 = time.time()
    content_preflight = run_preflight(content, quest, theme)
    (run_dir / "content_preflight.json").write_text(
        json.dumps(content_preflight, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    # Persist binding result separately so reviewers can inspect it directly.
    (run_dir / "bindings.json").write_text(
        json.dumps(content_preflight.get("binding", {}), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    stage_timings["content_preflight"] = time.time() - t0
    if not content_preflight["passed"]:
        _write_manifest(run_dir, args, theme, quest, stage_timings, "FAILED_CONTENT_PREFLIGHT")
        print("content preflight failed; see content_preflight.json", file=sys.stderr)
        return 2

    # ------------------------------------------------------------------ 5
    t0 = time.time()
    payload = build_payload(content, quest, theme)
    (run_dir / "report_payload.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    stage_timings["build_payload"] = time.time() - t0

    # ------------------------------------------------------------------ 6
    t0 = time.time()
    tpl_pf = run_template_preflight(Path(args.template), Path(args.manifest))
    (run_dir / "template_preflight.json").write_text(
        json.dumps(tpl_pf, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    stage_timings["template_preflight"] = time.time() - t0
    if not tpl_pf["passed"]:
        _write_manifest(run_dir, args, theme, quest, stage_timings, "FAILED_TEMPLATE_PREFLIGHT")
        print("template preflight failed", file=sys.stderr)
        return 2

    # ------------------------------------------------------------------ 7
    t0 = time.time()
    tmp_docx = run_dir / "report.docx"
    render(payload, Path(args.template), tmp_docx)
    stage_timings["render"] = time.time() - t0

    # ------------------------------------------------------------------ 8
    t0 = time.time()
    final = validate_report(
        tmp_docx,
        payload=payload,
        theme_question_count=len(theme["questions"]),
        dimension_count=len(theme["dimensions"]),
        expected_brand=meta.get("brand"),
        expected_region=meta.get("region"),
        expected_period=meta.get("survey_period"),
        expected_valid_count=meta.get("valid_count"),
    )
    (run_dir / "final_validation.json").write_text(
        json.dumps(final, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    stage_timings["final_validation"] = time.time() - t0

    output_docx = Path(args.output_docx).resolve()
    status = "OK"
    if final["passed"]:
        output_docx.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(tmp_docx, output_docx)
    else:
        status = "FAILED_FINAL_VALIDATION"
        if tmp_docx.exists():
            tmp_docx.unlink()

    _write_manifest(run_dir, args, theme, quest, stage_timings, status,
                    output_docx if status == "OK" else None)

    print(json.dumps({
        "run_dir": str(run_dir),
        "status": status,
        "output_docx": str(output_docx) if status == "OK" else None,
        "final_passed": final["passed"],
        "content_passed": content_preflight["passed"],
    }, ensure_ascii=False, indent=2))
    return 0 if status == "OK" else 2


def _write_manifest(run_dir: Path, args, theme: dict, quest: dict,
                    timings: dict, status: str, output_docx: Path | None = None) -> None:
    qpath = Path(args.questionnaire).resolve()
    cpath = Path(args.content).resolve()
    tpath = Path(args.template).resolve()
    libpath = Path(args.theme_library).resolve()
    manifest = {
        "status": status,
        "generated_at": _dt.datetime.now().isoformat(timespec="seconds"),
        "inputs": {
            "questionnaire": {"path": str(qpath), "sha256": _sha(qpath)},
            "report_content": {"path": str(cpath), "sha256": _sha(cpath)},
        },
        "template": {"path": str(tpath), "sha256": _sha(tpath)},
        "theme_library": {"path": str(libpath), "sha256": _sha(libpath)},
        "theme": theme["theme"],
        "question_count": len(theme["questions"]),
        "dimension_count": len(theme["dimensions"]),
        "sample_size": quest.get("sample_size"),
        "stage_timings": timings,
        "output_docx": str(output_docx) if output_docx else None,
    }
    (run_dir / "run_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    sys.exit(main())
