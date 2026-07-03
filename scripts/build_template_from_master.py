#!/usr/bin/env python3
"""Build `kangcai-report-template.docx` and manifest.json from master-reference.docx.

Strategy (option A2 — local object reconstruction):
* Open master-reference.docx **in place** (we never blank document.body).
* Replace the cover textbox text with placeholders (keeps drawings, fonts,
  positions, background image, section properties intact).
* Replace dynamic paragraphs/tables in the body with anchor paragraphs
  (``{{block.X}}`` / ``{{repeat.Y}}``).
* Keep fixed section headings exactly as authored.
* Move one copy of every dynamic-object prototype (dimension heading,
  question heading, four-column table, analysis paragraph, summary item
  paragraphs, recommendation item, outlook item) to the very end of the
  body — just before ``w:sectPr`` — inside a marker paragraph wrapper.
  The renderer reads those prototypes from the template and clones them
  into the anchor positions, then deletes the prototype block before
  saving the final docx.

This script runs once during skill construction. The resulting
``kangcai-report-template.docx`` and ``manifest.json`` are the artifacts the
runtime pipeline depends on.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import re
import sys
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.oxml.ns import qn

# ---------------------------------------------------------------------------
SKILL_ROOT = Path(__file__).resolve().parent.parent
MASTER = SKILL_ROOT / "assets" / "source" / "master-reference.docx"
TEMPLATE_OUT = SKILL_ROOT / "assets" / "templates" / "kangcai-report-template.docx"
MANIFEST_OUT = SKILL_ROOT / "assets" / "templates" / "manifest.json"

# Cover textbox replacements (recognised by exact text match).
COVER_REPLACEMENTS = {
    "——厄贝沙坦氢氯噻嗪片产品满意度调研（患者版）-上海市": "——{{cover.theme_short}}-{{cover.region}}",
    "2026.04.01-04.30": "{{cover.period}}",
    "江苏康彩生物科技有限公司": "{{cover.service_provider}}",
    "品种：厄贝沙坦氢氯噻嗪片": "品种：{{cover.product}}",
}

# Anchors recognised by the renderer.
ANCHOR_OVERVIEW              = "{{block.overview}}"
ANCHOR_BACKGROUND            = "{{block.background}}"
ANCHOR_OBJECTIVES            = "{{repeat.objectives}}"
ANCHOR_SURVEY_INFO           = "{{block.survey_info}}"
ANCHOR_DIMENSIONS            = "{{repeat.dimensions}}"
ANCHOR_OVERALL               = "{{block.overall}}"
ANCHOR_STRENGTHS             = "{{repeat.strengths}}"
ANCHOR_GAPS                  = "{{repeat.gaps}}"
ANCHOR_RECOMMENDATIONS       = "{{repeat.recommendations}}"
ANCHOR_OUTLOOK               = "{{repeat.outlook}}"

# Fixed text segments — we KEEP these paragraphs exactly as in the master.
FIXED_KEEP_SUBSTRINGS = (
    "报告概述",
    "调研基本信息",
    "调研的核心目的如下：",
    "样本统计与关键分析",
    "总结",
    "（一）总体评价",
    "2.存在不足",                  # master uses this odd label; we keep it
    "（二）针对性建议",
    "基于调研发现的优势和不足，提出以下针对性建议：",
    "（三）未来展望",
)

# Prototype markers — we add one sentinel paragraph before/after each prototype
# block so the renderer can locate them robustly.
PROTOTYPE_MARKERS = {
    "dimension_heading":     "<!--PROTO:dimension_heading-->",
    "dimension_intro":       "<!--PROTO:dimension_intro-->",
    "question_heading":      "<!--PROTO:question_heading-->",
    "question_intro":        "<!--PROTO:question_intro-->",
    "question_table":        "<!--PROTO:question_table-->",
    "analysis_paragraph":    "<!--PROTO:analysis_paragraph-->",
    "strength_item":         "<!--PROTO:strength_item-->",
    "gap_item":              "<!--PROTO:gap_item-->",
    "recommendation_item":   "<!--PROTO:recommendation_item-->",
    "outlook_item":          "<!--PROTO:outlook_item-->",
}

# ---------------------------------------------------------------------------
def _para_text(elem) -> str:
    runs = elem.findall('.//' + qn('w:t'))
    return "".join(r.text or "" for r in runs)


def _replace_textbox_text(p_elem, mapping: dict[str, str], replaced: list[str]) -> None:
    """Replace text inside w:txbxContent w:p that exactly matches a key."""
    for tb in p_elem.findall('.//' + qn('w:txbxContent')):
        for tb_p in tb.findall(qn('w:p')):
            ts = tb_p.findall('.//' + qn('w:t'))
            joined = "".join(t.text or "" for t in ts)
            if joined in mapping:
                # Put new text on the first run, clear others.
                if ts:
                    ts[0].text = mapping[joined]
                    for extra in ts[1:]:
                        extra.text = ""
                replaced.append(f"{joined!r} -> {mapping[joined]!r}")


def _make_anchor_paragraph(template_para_for_style, text: str):
    """Create a fresh <w:p> reusing the pPr (style) from a template paragraph."""
    from docx.oxml import OxmlElement
    new_p = OxmlElement('w:p')
    # Copy pPr if any
    src_pPr = template_para_for_style.find(qn('w:pPr'))
    if src_pPr is not None:
        new_p.append(copy.deepcopy(src_pPr))
    r = OxmlElement('w:r')
    # Copy rPr from first run, if present
    first_run = template_para_for_style.find(qn('w:r'))
    if first_run is not None:
        src_rPr = first_run.find(qn('w:rPr'))
        if src_rPr is not None:
            r.append(copy.deepcopy(src_rPr))
    t = OxmlElement('w:t')
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    r.append(t)
    new_p.append(r)
    return new_p


def _make_marker_paragraph(text: str):
    """A bare paragraph holding a sentinel text (used to bookend prototypes)."""
    from docx.oxml import OxmlElement
    p = OxmlElement('w:p')
    r = OxmlElement('w:r')
    t = OxmlElement('w:t')
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    r.append(t)
    p.append(r)
    return p


# ---------------------------------------------------------------------------
# The exact body indexes we modify are tied to the master document.
# We verified them in stage 5 exploration; we re-verify by content matching
# so the script aborts loudly if the master changes.
PLAN = [
    # (action, body_index, expected_substring, anchor_or_marker_text)
    ("anchor",  2,  "本报告基于上海市高血压患者", ANCHOR_OVERVIEW),
    ("anchor",  4,  "调研背景与目的",             ANCHOR_BACKGROUND),
    # 5 = '调研的核心目的如下：'  → keep
    ("anchor",  6,  "全面评估上海地区高血压",     ANCHOR_OBJECTIVES),
    ("delete",  7,  "精准识别影响患者用药",       None),
    ("delete",  8,  "分析患者用药依从性",         None),
    ("delete",  9,  "为优化药品说明书",           None),
    ("delete", 10,  "助力提升上海地区",           None),
    ("anchor", 11,  "调研范围：上海市",           ANCHOR_SURVEY_INFO),
    ("delete", 12,  "样本规模：有效样本1859例", None),
    ("delete", 13,  "调研进程：明确主题目标",     None),
    # 14 = '样本统计与关键分析'  → keep
    ("anchor", 15,  "（一）疗效表现分析",         "PROTO_DIMENSION_HEADING"),  # promote to prototype
]

# We assemble the dynamic-question region (indexes 15 .. 93) and summary
# regions in code below — there are too many to list line-by-line.


def _resolve_index(body, target_text: str, start: int = 0, end: int | None = None) -> int:
    """Find the index of the first body element whose joined text contains target_text."""
    end = end if end is not None else len(body)
    for i in range(start, end):
        elem = body[i]
        if elem.tag == qn('w:p'):
            if target_text in _para_text(elem):
                return i
        elif elem.tag == qn('w:tbl'):
            tb_text = "".join(t.text or "" for t in elem.findall('.//' + qn('w:t')))
            if target_text in tb_text:
                return i
    raise KeyError(f"text not found in body window [{start}:{end}]: {target_text!r}")


# ---------------------------------------------------------------------------
def build() -> dict:
    doc = Document(str(MASTER))
    body = doc.element.body

    # --- Cover textbox placeholders ---
    cover_replaced = []
    _replace_textbox_text(body[0], COVER_REPLACEMENTS, cover_replaced)

    # --- Helper to delete a body element by index, keeping list stable ---
    def _drop(idx: int) -> None:
        elem = body[idx]
        body.remove(elem)

    def _replace_with_anchor(idx: int, anchor_text: str) -> None:
        old = body[idx]
        new = _make_anchor_paragraph(old, anchor_text)
        body.insert(idx, new)
        body.remove(old)

    # ----- Stage A : grab prototype OOXML from the master before mutating  -----
    proto_map: dict[str, list] = {}

    # Resolve key indexes at the time of building
    idx_dim_heading       = _resolve_index(body, "（一）疗效表现分析")
    idx_dim_intro         = idx_dim_heading + 1
    idx_q_heading         = _resolve_index(body, "1.药品起效速度（题目1）")
    idx_q_intro           = idx_q_heading + 1
    idx_q_table           = _resolve_index(body, "起效等级")  # first table
    idx_analysis_para     = idx_q_table + 1                    # first analysis paragraph after first table
    idx_overall_text      = _resolve_index(body, "本次上海地区患者满意度调研显示")
    idx_strength_title    = _resolve_index(body, "降压疗效稳定可靠：")
    idx_strength_body     = idx_strength_title + 1
    idx_gap_title         = _resolve_index(body, "服药频率不合理")
    idx_gap_body          = idx_gap_title + 1
    idx_rec_title         = _resolve_index(body, "1.优化慢病用药服务")
    idx_rec_body          = idx_rec_title + 1
    idx_outlook_title     = _resolve_index(body, "1.深耕区域慢病市场")
    idx_outlook_body      = idx_outlook_title + 1

    proto_map = {
        "dimension_heading":   [copy.deepcopy(body[idx_dim_heading])],
        "dimension_intro":     [copy.deepcopy(body[idx_dim_intro])],
        "question_heading":    [copy.deepcopy(body[idx_q_heading])],
        "question_intro":      [copy.deepcopy(body[idx_q_intro])],
        "question_table":      [copy.deepcopy(body[idx_q_table])],
        "analysis_paragraph":  [copy.deepcopy(body[idx_analysis_para])],
        "strength_item":       [copy.deepcopy(body[idx_strength_title]),
                                copy.deepcopy(body[idx_strength_body])],
        "gap_item":            [copy.deepcopy(body[idx_gap_title]),
                                copy.deepcopy(body[idx_gap_body])],
        "recommendation_item": [copy.deepcopy(body[idx_rec_title]),
                                copy.deepcopy(body[idx_rec_body])],
        "outlook_item":        [copy.deepcopy(body[idx_outlook_title]),
                                copy.deepcopy(body[idx_outlook_body])],
    }

    # ----- Stage B : replace dynamic regions with anchors -----
    # We process in *reverse* body order so earlier indexes stay valid.

    # 1) Survey info block 11..13 -> single anchor at 11
    idx_survey_block_start = _resolve_index(body, "调研范围：上海市")
    survey_block_end = idx_survey_block_start
    while True:
        nxt = survey_block_end + 1
        if nxt < len(body) and _para_text(body[nxt]).startswith(("样本规模", "调研进程", "调研时间")):
            survey_block_end = nxt
        else:
            break
    # delete back-to-front
    for i in range(survey_block_end, idx_survey_block_start, -1):
        _drop(i)
    _replace_with_anchor(idx_survey_block_start, ANCHOR_SURVEY_INFO)

    # 2) Objectives 6..10 -> single anchor at first
    idx_obj_start = _resolve_index(body, "全面评估上海地区高血压")
    obj_end = idx_obj_start
    obj_keywords = ("精准识别影响患者", "分析患者用药依从性", "为优化药品说明书", "助力提升上海地区")
    while True:
        nxt = obj_end + 1
        if nxt < len(body) and any(k in _para_text(body[nxt]) for k in obj_keywords):
            obj_end = nxt
        else:
            break
    for i in range(obj_end, idx_obj_start, -1):
        _drop(i)
    _replace_with_anchor(idx_obj_start, ANCHOR_OBJECTIVES)

    # 3) Background paragraph at index of '调研背景与目的'
    idx_bg = _resolve_index(body, "调研背景与目的")
    _replace_with_anchor(idx_bg, ANCHOR_BACKGROUND)

    # 4) Overview paragraph (after '报告概述')
    idx_ov = _resolve_index(body, "本报告基于上海市高血压患者")
    _replace_with_anchor(idx_ov, ANCHOR_OVERVIEW)

    # 5) Dimensions / questions / tables — collapse the whole region into ONE anchor.
    # That region spans from '（一）疗效表现分析' to before '总结'.
    idx_dim_start = _resolve_index(body, "（一）疗效表现分析")
    idx_summary_heading = _resolve_index(body, "总结", start=idx_dim_start + 1)
    # Verify '总结' is the section heading, not a substring inside an analysis para.
    if _para_text(body[idx_summary_heading]).strip() != "总结":
        # advance until we find an exact match
        for i in range(idx_dim_start + 1, len(body)):
            if body[i].tag == qn('w:p') and _para_text(body[i]).strip() == "总结":
                idx_summary_heading = i
                break
    # Drop everything in [idx_dim_start, idx_summary_heading-1]
    for i in range(idx_summary_heading - 1, idx_dim_start - 1, -1):
        _drop(i)
    # Insert dimension anchor at the (now-empty) position
    anchor_para = _make_marker_paragraph(ANCHOR_DIMENSIONS)
    body.insert(idx_dim_start, anchor_para)

    # 6) Summary regions
    # 6a) Overall paragraph after '（一）总体评价'
    idx_overall_text2 = _resolve_index(body, "本次上海地区患者满意度调研显示")
    _replace_with_anchor(idx_overall_text2, ANCHOR_OVERALL)

    # 6b) Strengths — collapse all '降压疗效稳定可靠：' through last strength item
    idx_str_start = _resolve_index(body, "降压疗效稳定可靠：")
    # The strengths region ends at '2.存在不足' which we KEEP.
    idx_gaps_label = _resolve_index(body, "2.存在不足", start=idx_str_start)
    for i in range(idx_gaps_label - 1, idx_str_start - 1, -1):
        _drop(i)
    body.insert(idx_str_start, _make_marker_paragraph(ANCHOR_STRENGTHS))

    # 6c) Gaps — from after '2.存在不足' to '（二）针对性建议'
    idx_gaps_label2 = _resolve_index(body, "2.存在不足")
    idx_rec_heading = _resolve_index(body, "（二）针对性建议", start=idx_gaps_label2)
    for i in range(idx_rec_heading - 1, idx_gaps_label2, -1):
        _drop(i)
    body.insert(idx_gaps_label2 + 1, _make_marker_paragraph(ANCHOR_GAPS))

    # 6d) Recommendations — from after '基于调研发现…' to '（三）未来展望'
    idx_rec_intro = _resolve_index(body, "基于调研发现的优势和不足")
    idx_outlook_heading = _resolve_index(body, "（三）未来展望", start=idx_rec_intro)
    for i in range(idx_outlook_heading - 1, idx_rec_intro, -1):
        _drop(i)
    body.insert(idx_rec_intro + 1, _make_marker_paragraph(ANCHOR_RECOMMENDATIONS))

    # 6e) Outlook — from after '（三）未来展望' to sectPr
    idx_outlook_heading2 = _resolve_index(body, "（三）未来展望")
    # Find sectPr index
    sect_idx = None
    for i in range(len(body) - 1, -1, -1):
        if body[i].tag == qn('w:sectPr'):
            sect_idx = i
            break
    if sect_idx is None:
        raise RuntimeError("master has no sectPr at body end")
    for i in range(sect_idx - 1, idx_outlook_heading2, -1):
        _drop(i)
    body.insert(idx_outlook_heading2 + 1, _make_marker_paragraph(ANCHOR_OUTLOOK))

    # ----- Stage C : append prototype block at end of body (before sectPr) -----
    # Re-find sectPr
    for i in range(len(body) - 1, -1, -1):
        if body[i].tag == qn('w:sectPr'):
            sect_idx = i
            break
    # Header marker for the prototype area (helps the renderer locate & purge it).
    prototype_header = _make_marker_paragraph("<!--PROTOTYPES:BEGIN-->")
    body.insert(sect_idx, prototype_header)
    insert_at = sect_idx + 1  # after our header

    for proto_name, oxml_list in proto_map.items():
        body.insert(insert_at, _make_marker_paragraph(PROTOTYPE_MARKERS[proto_name]))
        insert_at += 1
        for elem in oxml_list:
            body.insert(insert_at, elem)
            insert_at += 1
        body.insert(insert_at, _make_marker_paragraph(f"<!--/PROTO:{proto_name}-->"))
        insert_at += 1
    body.insert(insert_at, _make_marker_paragraph("<!--PROTOTYPES:END-->"))

    # ----- Save -----
    TEMPLATE_OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(TEMPLATE_OUT))

    # ----- Manifest -----
    with open(TEMPLATE_OUT, "rb") as f:
        tpl_sha = hashlib.sha256(f.read()).hexdigest()
    with open(MASTER, "rb") as f:
        master_sha = hashlib.sha256(f.read()).hexdigest()

    manifest = {
        "$schema_version": "1.0.0",
        "template_file": "kangcai-report-template.docx",
        "template_sha256": tpl_sha,
        "master_reference_sha256": master_sha,
        "cover_textbox_replacements": cover_replaced,
        "anchors": {
            "overview": ANCHOR_OVERVIEW,
            "background": ANCHOR_BACKGROUND,
            "objectives": ANCHOR_OBJECTIVES,
            "survey_info": ANCHOR_SURVEY_INFO,
            "dimensions": ANCHOR_DIMENSIONS,
            "overall": ANCHOR_OVERALL,
            "strengths": ANCHOR_STRENGTHS,
            "gaps": ANCHOR_GAPS,
            "recommendations": ANCHOR_RECOMMENDATIONS,
            "outlook": ANCHOR_OUTLOOK,
        },
        "prototype_markers": PROTOTYPE_MARKERS,
        "fixed_keep_substrings": FIXED_KEEP_SUBSTRINGS,
    }
    MANIFEST_OUT.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


def main() -> int:
    if not MASTER.exists():
        print(f"missing master: {MASTER}", file=sys.stderr)
        return 2
    m = build()
    print(f"[OK] template: {TEMPLATE_OUT}")
    print(f"[OK] manifest: {MANIFEST_OUT}")
    print(f"  cover replacements: {len(m['cover_textbox_replacements'])}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
