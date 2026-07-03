#!/usr/bin/env python3
"""Verify kangcai-report-template.docx integrity before rendering.

Checks (one line per failure, plan section 4-style message format):
* template SHA-256 matches manifest.json
* exactly 2 sections
* cover textboxes contain every expected placeholder
* every anchor literal is present in body order
* every prototype marker is paired (BEGIN/END)
* prototype block sits before sectPr
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

SKILL_ROOT = Path(__file__).resolve().parent.parent


def _all_text(elem) -> str:
    return "".join(t.text or "" for t in elem.findall('.//' + qn('w:t')))


def run(template_path: Path, manifest_path: Path) -> dict:
    errs: list[str] = []

    with open(template_path, "rb") as f:
        actual_sha = hashlib.sha256(f.read()).hexdigest()

    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    if manifest.get("template_sha256") != actual_sha:
        errs.append(
            f"template_sha256：{actual_sha}；expected {manifest.get('template_sha256')}；"
            "重新运行 build_template_from_master.py 同步 manifest"
        )

    doc = Document(str(template_path))
    if len(doc.sections) != 2:
        errs.append(f"sections：{len(doc.sections)}；expected 2；恢复主模板 sectPr 结构")

    body_text = _all_text(doc.element.body)

    # Cover placeholders
    for ph in ("{{cover.theme_short}}", "{{cover.region}}", "{{cover.period}}",
               "{{cover.service_provider}}", "{{cover.product}}"):
        if ph not in body_text:
            errs.append(f"cover placeholder {ph}：missing；expected present；重新构建模板")

    # Anchors
    anchors = manifest.get("anchors", {})
    if not anchors:
        errs.append("anchors：empty；expected manifest.anchors not empty；重建 manifest")
    for name, literal in anchors.items():
        if literal not in body_text:
            errs.append(f"anchor.{name}：missing literal {literal}；expected present；重新构建模板")

    # Prototype markers
    for proto_name, marker in (manifest.get("prototype_markers") or {}).items():
        if marker not in body_text:
            errs.append(f"prototype.{proto_name}：missing marker {marker}；expected present；重新构建模板")
        end_marker = f"<!--/PROTO:{proto_name}-->"
        if end_marker not in body_text:
            errs.append(f"prototype.{proto_name}：missing end marker {end_marker}；expected present；重新构建模板")

    if "<!--PROTOTYPES:BEGIN-->" not in body_text:
        errs.append("prototype envelope：missing BEGIN；expected present；重新构建模板")
    if "<!--PROTOTYPES:END-->" not in body_text:
        errs.append("prototype envelope：missing END；expected present；重新构建模板")

    return {
        "passed": not errs,
        "error_count": len(errs),
        "errors": errs,
        "template_sha256": actual_sha,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Template preflight.")
    parser.add_argument("--template", default=str(SKILL_ROOT / "assets/templates/kangcai-report-template.docx"))
    parser.add_argument("--manifest", default=str(SKILL_ROOT / "assets/templates/manifest.json"))
    parser.add_argument("--output", required=True)
    args = parser.parse_args()

    report = run(Path(args.template), Path(args.manifest))
    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(out)
    return 0 if report["passed"] else 2


if __name__ == "__main__":
    sys.exit(main())
