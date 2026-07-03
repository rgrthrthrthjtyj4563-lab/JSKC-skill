#!/usr/bin/env python3
"""Load and shallow-validate report_content.json.

Heavy semantic checks live in preflight_content.py; this script only
parses the file and enforces the *shape* required by the rest of the
pipeline.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

REQUIRED_META = (
    "theme",
    "product",
    "brand",
    "region",
    "survey_period",
    "valid_count",
    "service_provider",
)
REQUIRED_TOP = (
    "meta",
    "overview",
    "background",
    "objectives",
    "question_analysis",
    "summary",
)
REQUIRED_SUMMARY = (
    "overall",
    "strengths",
    "gaps",
    "recommendations",
    "outlook",
)


def _err(path: str, actual: Any, expected: str, fix: str) -> str:
    return f"{path}：{actual!r}；{expected}；{fix}"


def load(path: Path) -> dict:
    data = json.loads(path.read_text(encoding="utf-8"))
    errs = []
    if not isinstance(data, dict):
        raise ValueError("report_content.json root must be an object")
    for k in REQUIRED_TOP:
        if k not in data:
            errs.append(_err(f"$.{k}", None, "must exist", f"add top-level '{k}'"))
    meta = data.get("meta") or {}
    for k in REQUIRED_META:
        if k not in meta:
            errs.append(_err(f"$.meta.{k}", None, "must exist", f"add meta field '{k}'"))
    summary = data.get("summary") or {}
    for k in REQUIRED_SUMMARY:
        if k not in summary:
            errs.append(_err(f"$.summary.{k}", None, "must exist", f"add summary field '{k}'"))
    if errs:
        raise ValueError("report_content.json shape errors:\n" + "\n".join(errs))
    return data


def main() -> int:
    parser = argparse.ArgumentParser(description="Parse report_content.json (shape check only).")
    parser.add_argument("input_file")
    parser.add_argument("-o", "--output", required=True)
    args = parser.parse_args()
    data = load(Path(args.input_file))
    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(out)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(2)
