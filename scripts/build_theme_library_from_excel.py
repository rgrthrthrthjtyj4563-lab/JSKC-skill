#!/usr/bin/env python3
"""Build theme_library.json from the customer's "固定主题-维度-分析表.xlsx".

This is the authoritative source for theme structure (10 themes, ~117 questions).
It handles merged cells for 维度描述 (column G) and can optionally migrate
category_header / category_labels from an existing theme_library.json.

Usage:
    python3 scripts/build_theme_library_from_excel.py \
        "【江苏康彩模板】固定主题-维度-分析表.xlsx" \
        --output data/theme_library.json \
        [--old-lib data/theme_library.old.json]      # migrate category patch
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path
from typing import Any

import openpyxl


# ---------------------------------------------------------------------------
# Merged cell resolution
# ---------------------------------------------------------------------------
def _build_merged_value_map(ws) -> dict[tuple[int, int], Any]:
    """Map (row, col) → top-left value for every merged cell range."""
    m: dict[tuple[int, int], Any] = {}
    for mc in ws.merged_cells.ranges:
        val = ws.cell(mc.min_row, mc.min_col).value
        if val is not None and str(val).strip():
            for r in range(mc.min_row, mc.max_row + 1):
                for c in range(mc.min_col, mc.max_col + 1):
                    m[(r, c)] = val
    return m


def _cell_text(ws, row: int, col: int, merged: dict) -> str | None:
    """Return cell value, resolving merged cells. Strips whitespace."""
    raw = ws.cell(row, col).value
    if raw is not None and str(raw).strip():
        return str(raw).strip()
    v = merged.get((row, col))
    if v is not None:
        return str(v).strip()
    return None


# ---------------------------------------------------------------------------
# Excel → theme library
# ---------------------------------------------------------------------------
def build_library(excel_path: Path, old_lib_path: Path | None = None) -> dict:
    wb = openpyxl.load_workbook(str(excel_path), data_only=True)
    ws = wb[wb.sheetnames[0]]

    if ws.max_row < 2:
        raise ValueError("Excel has no data rows (header only)")

    merged_map = _build_merged_value_map(ws)

    # --- Compute SHA-256 of source ---
    src_bytes = excel_path.read_bytes()
    src_hash = hashlib.sha256(src_bytes).hexdigest()

    # --- Read all rows ---
    rows = []
    for r in range(2, ws.max_row + 1):
        qnum = ws.cell(r, 3).value  # 题号
        if qnum is None:
            continue  # skip empty rows
        try:
            source_num = int(qnum)
        except (ValueError, TypeError):
            raise ValueError(f"Row {r}: 题号 is not a valid integer: {qnum!r}")

        theme_raw = _cell_text(ws, r, 2, merged_map)
        if not theme_raw:
            raise ValueError(f"Row {r}: missing 问卷主题")

        brand = _cell_text(ws, r, 1, merged_map) or ""
        question_text = _cell_text(ws, r, 4, merged_map) or ""
        dim_id = _cell_text(ws, r, 5, merged_map) or ""
        dim_name = _cell_text(ws, r, 6, merged_map) or ""
        dim_desc = _cell_text(ws, r, 7, merged_map) or ""
        analysis_title = _cell_text(ws, r, 8, merged_map) or ""

        rows.append({
            "row": r,
            "theme": theme_raw,
            "brand": brand,
            "source_number": source_num,
            "question_text": question_text,
            "dimension_id": dim_id,
            "dimension_name": dim_name,
            "dimension_desc": dim_desc,
            "analysis_title": analysis_title,
        })

    # --- Group by theme, preserving row order ---
    themes: list[dict] = []
    current_theme_name = None
    current_rows: list[dict] = []

    for row in rows:
        theme_name = row["theme"]
        if theme_name != current_theme_name:
            if current_rows:
                themes.append(_build_theme_entry(current_theme_name, current_rows))
            current_theme_name = theme_name
            current_rows = [row]
        else:
            current_rows.append(row)
    if current_rows:
        themes.append(_build_theme_entry(current_theme_name, current_rows))

    # --- Validate dimension desc consistency ---
    _validate_dimension_descs(themes, rows)

    # --- Migrate category patches from old library ---
    if old_lib_path:
        _migrate_category_patches(themes, old_lib_path)

    # --- Pick service_provider default ---
    svc = "江苏康彩生物科技有限公司"
    for t in themes:
        if "康彩" in t.get("brand", ""):
            svc = t["brand"]
            break

    # --- Detect product from theme name ---
    for t in themes:
        tname = t["theme"]
        if "厄贝沙坦氢氯噻嗪" in tname and not t.get("product"):
            t["product"] = "厄贝沙坦氢氯噻嗪片"
        elif "补中益气口服液" in tname and not t.get("product"):
            t["product"] = "补中益气口服液"

    total_questions = sum(len(t["questions"]) for t in themes)

    return {
        "$schema_version": "1.0.0",
        "source_workbook": excel_path.name,
        "source_sha256": src_hash,
        "source_sheet": ws.title,
        "theme_count": len(themes),
        "question_total": total_questions,
        "service_provider_default": svc,
        "themes": themes,
    }


def _build_theme_entry(theme_name: str, rows: list[dict]) -> dict:
    """Build one theme entry from its rows."""
    # Deduplicate dimensions (same dim_id + dim_name within a theme)
    seen_dims: dict[tuple[str, str], dict] = {}
    dim_order: list[tuple[str, str]] = []

    for row in rows:
        key = (row["dimension_id"], row["dimension_name"])
        if key not in seen_dims:
            seen_dims[key] = {
                "dimension_id": row["dimension_id"],
                "dimension_name": row["dimension_name"],
                "intro": row.get("dimension_desc", ""),
                "question_refs": [],
            }
            dim_order.append(key)

    # Build questions in row order, assign q01/q02...
    display_num = 0
    questions = []
    for row in rows:
        display_num += 1
        dim_key = (row["dimension_id"], row["dimension_name"])
        qref = f"q{display_num:02d}"
        seen_dims[dim_key]["question_refs"].append(qref)
        questions.append({
            "source_question_number": row["source_number"],
            "question_ref": qref,
            "display_number": display_num,
            "question_text": row["question_text"],
            "dimension_id": row["dimension_id"],
            "dimension_name": row["dimension_name"],
            "analysis_title": row["analysis_title"],
            "excel_row": row["row"],
            "question_type": "single",
        })

    dimensions = [seen_dims[k] for k in dim_order]
    brand = rows[0]["brand"]

    return {
        "theme": theme_name,
        "theme_raw": theme_name,
        "brand": brand,
        "product": "",  # filled by caller
        "dimensions": dimensions,
        "questions": questions,
    }


def _validate_dimension_descs(themes: list[dict], rows: list[dict]) -> None:
    """Detect conflicts: same theme+dim with multiple different descriptions."""
    conflicts = []
    for t in themes:
        desc_map: dict[tuple[str, str], str] = {}
        for dim in t["dimensions"]:
            key = (t["theme"], dim["dimension_id"], dim["dimension_name"])
            intro = dim.get("intro", "")
            if not intro:
                continue
            if key in desc_map and desc_map[key] != intro:
                conflicts.append(
                    f"{t['theme']} / {dim['dimension_id']} {dim['dimension_name']}: "
                    f"'{desc_map[key][:40]}...' ≠ '{intro[:40]}...'"
                )
            desc_map[key] = intro
    if conflicts:
        raise ValueError(
            "Dimension description conflicts detected:\n  " + "\n  ".join(conflicts)
        )


def _migrate_category_patches(themes: list[dict], old_lib_path: Path) -> None:
    """Read category_header / category_labels from old theme_library.json
    and apply to matching questions (by theme + source_question_number + question_text)."""
    old = json.loads(old_lib_path.read_text(encoding="utf-8"))
    migrated = 0
    for t in themes:
        old_t = None
        for ot in old.get("themes", []):
            if ot["theme"] == t["theme"]:
                old_t = ot
                break
        if not old_t:
            continue
        for q in t["questions"]:
            # Match by source_question_number + question_text
            for oq in old_t.get("questions", []):
                if (oq.get("source_question_number") == q["source_question_number"]
                        and oq.get("question_text") == q["question_text"]):
                    if "category_header" in oq:
                        q["category_header"] = oq["category_header"]
                        migrated += 1
                    if "category_labels" in oq:
                        q["category_labels"] = oq["category_labels"]
                    break
    if migrated:
        print(f"Migrated category patches for {migrated} questions from old library",
              file=sys.stderr)


# ---------------------------------------------------------------------------
def main() -> int:
    parser = argparse.ArgumentParser(
        description="Build theme_library.json from customer Excel"
    )
    parser.add_argument("excel", type=Path, help="Path to 固定主题-维度-分析表.xlsx")
    parser.add_argument("--output", type=Path, required=True,
                        help="Output path for theme_library.json")
    parser.add_argument("--old-lib", type=Path, default=None,
                        help="Old theme_library.json to migrate category patches from")
    args = parser.parse_args()

    if not args.excel.exists():
        print(f"ERROR: Excel not found: {args.excel}", file=sys.stderr)
        return 1

    lib = build_library(args.excel, args.old_lib)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(
        json.dumps(lib, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(f"Wrote {lib['theme_count']} themes, {lib['question_total']} questions → {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
