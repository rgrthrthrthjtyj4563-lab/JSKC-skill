"""Regression tests for the Jiangsu Kangcai patient report skill.

After the real-world validation rejected the first cut, this suite was
rewritten to exercise the three risks the previous round missed:
  1. theme reorders questions (adherence 1,3,5,9,2,4,6,7,8,10)
  2. percent strings like '1%' must NOT be silently multiplied to 100%
  3. final validation must reject tampered tables and swapped questions
"""
from __future__ import annotations

import copy
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

THIS = Path(__file__).resolve()
SKILL_ROOT = THIS.parent.parent
sys.path.insert(0, str(SKILL_ROOT / "scripts"))

from parse_questionnaire import parse_sheet, _to_pct  # noqa: E402
from load_theme_library import load_library, find_theme, normalize_theme  # noqa: E402
from parse_report_content import load as load_content  # noqa: E402
from preflight_content import run_preflight  # noqa: E402
from build_payload import build as build_payload, _format_cover_period, _format_survey_month, _clean_criteria  # noqa: E402
from question_binding import bind, text_match_kind, normalize_text  # noqa: E402
from template_preflight import run as run_template_preflight  # noqa: E402
from render_from_template import render  # noqa: E402
from final_validate_docx import validate as validate_report  # noqa: E402

FIX = SKILL_ROOT / "tests" / "fixtures"
REAL = FIX / "real"
TEMPLATE = SKILL_ROOT / "assets" / "templates" / "kangcai-report-template.docx"
MANIFEST = SKILL_ROOT / "assets" / "templates" / "manifest.json"
THEME_LIB = SKILL_ROOT / "data" / "theme_library.json"


def _load_payload(content_path: Path, quest_path: Path, theme_name: str) -> dict:
    content = json.loads(content_path.read_text(encoding="utf-8"))
    quest = parse_sheet(quest_path)
    theme = find_theme(load_library(THEME_LIB), theme_name)
    return build_payload(content, quest, theme)


# ---------------------------------------------------------------------------
# Theme library shape (preserved from the original suite)
# ---------------------------------------------------------------------------
class ThemeLibraryTests(unittest.TestCase):
    def setUp(self):
        self.lib = load_library(THEME_LIB)

    def test_theme_and_question_totals(self):
        self.assertEqual(self.lib["theme_count"], 10)
        self.assertEqual(self.lib["question_total"], 117)

    def test_satisfaction_shape(self):
        t = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        self.assertEqual(len(t["questions"]), 12)
        self.assertEqual(len(t["dimensions"]), 6)

    def test_adherence_shape(self):
        t = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片依从性与用药习惯的调研问卷-患者")
        self.assertEqual(len(t["questions"]), 10)
        self.assertEqual(len(t["dimensions"]), 4)

    def test_efficacy_shape(self):
        t = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片用药体验与疗效反馈-患者调查问卷")
        self.assertEqual(len(t["questions"]), 14)
        self.assertEqual(len(t["dimensions"]), 6)

    def test_adherence_source_order_is_reordered(self):
        """The bug-class this fixes: adherence rearranges questions."""
        t = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片依从性与用药习惯的调研问卷-患者")
        src_nums = [q["source_question_number"] for q in t["questions"]]
        self.assertEqual(src_nums, [1, 3, 5, 9, 2, 4, 6, 7, 8, 10])

    def test_only_sheet1_referenced(self):
        self.assertNotIn("Sheet1 (2)", THEME_LIB.read_text(encoding="utf-8"))


# ---------------------------------------------------------------------------
# B-fix-1: _to_pct must not silently convert '1%' to '100%'
# ---------------------------------------------------------------------------
class PercentParsingTests(unittest.TestCase):
    def test_string_one_percent_stays_one(self):
        self.assertEqual(_to_pct("1%"), "1.00%")

    def test_string_zero_percent_stays_zero(self):
        self.assertEqual(_to_pct("0%"), "0.00%")

    def test_string_thirtyfive_point_nineninine(self):
        self.assertEqual(_to_pct("35.99%"), "35.99%")

    def test_string_one_hundred_percent(self):
        self.assertEqual(_to_pct("100%"), "100.00%")

    def test_numeric_with_pct_format(self):
        # Excel percent format reads as fraction; format ends with '%'
        self.assertEqual(_to_pct(0.3599, "0.00%"), "35.99%")

    def test_numeric_zero_pct_format_format(self):
        self.assertEqual(_to_pct(0.01, "0%"), "1.00%")

    def test_numeric_without_format_decimal_fraction(self):
        self.assertEqual(_to_pct(0.01, None), "1.00%")

    def test_numeric_without_format_pct_value(self):
        # 35 (not 0.35) with no format -> taken as percent value
        self.assertEqual(_to_pct(35.0, "General"), "35.00%")

    def test_over_100_not_clamped(self):
        # 调整 4：禁止静默截断
        self.assertEqual(_to_pct("150%"), "150.00%")

    def test_negative_not_clamped(self):
        self.assertEqual(_to_pct("-3%"), "-3.00%")

    def test_probe_xlsx_q1_d_is_one_percent(self):
        """The pct-one-percent-probe fixture must parse D as 1.00%, not 100%."""
        data = parse_sheet(FIX / "pct-one-percent-probe.xlsx")
        self.assertEqual(data["question_count"], 1)
        opts = data["questions"][0]["options"]
        d = next(o for o in opts if o["label"] == "D")
        self.assertEqual(d["pct"], "1.00%")
        self.assertEqual(d["count"], 17)


# ---------------------------------------------------------------------------
# B-fix-2: binding by source_question_number, not by positional ref
# ---------------------------------------------------------------------------
class QuestionBindingTests(unittest.TestCase):
    def setUp(self):
        self.lib = load_library(THEME_LIB)

    def test_normalize_unifies_punctuation(self):
        # Full-width and half-width parentheses should normalize together
        self.assertEqual(normalize_text("题目（5）"), normalize_text("题目(5)"))

    def test_match_kind(self):
        self.assertEqual(text_match_kind("ABC", "ABC"), "exact")
        self.assertEqual(text_match_kind("ABC（5）", "ABC(5)"), "normalized")
        self.assertEqual(text_match_kind("ABC", "DEF"), "none")

    def test_adherence_binding_uses_source_not_ref(self):
        """Real adherence questionnaire is in 1..10 order, theme is reordered.
        Binding must connect theme.q02 (source #3) to questionnaire number 3."""
        quest = parse_sheet(REAL / "adherence-chongqing.xlsx")
        theme = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片依从性与用药习惯的调研问卷-患者")
        r = bind(theme, quest)
        self.assertTrue(r["passed"], r["errors"])
        # Every binding must be exact
        for b in r["bindings"]:
            self.assertEqual(b["text_match"], "exact",
                             f"{b['theme_ref']} match={b['text_match']}")
        # theme q02 -> questionnaire number 3
        q02 = next(b for b in r["bindings"] if b["theme_ref"] == "q02")
        self.assertEqual(q02["questionnaire_number"], 3)
        self.assertEqual(q02["theme_source_number"], 3)
        # theme q04 -> questionnaire number 9
        q04 = next(b for b in r["bindings"] if b["theme_ref"] == "q04")
        self.assertEqual(q04["questionnaire_number"], 9)

    def test_binding_rejects_swapped_question_texts(self):
        """If the questionnaire's question #5 has a different text than what
        the theme expects for source #5, binding must record a 'none' match."""
        quest = parse_sheet(REAL / "adherence-chongqing.xlsx")
        # Mutate questionnaire: change q5's text to something off-topic
        for q in quest["questions"]:
            if q["number"] == 5:
                q["text"] = "完全无关的题干，用于测试错绑检测。"
                break
        theme = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片依从性与用药习惯的调研问卷-患者")
        r = bind(theme, quest)
        self.assertFalse(r["passed"])
        # The error message should reference both the theme ref and the source number
        msgs = [e["message"] for e in r["errors"]]
        self.assertTrue(any("q03" in m and "5" in m for m in msgs),
                        f"expected mismatch error for theme q03 (src#5); got: {msgs}")

    def test_binding_rejects_missing_source_number(self):
        quest = parse_sheet(REAL / "adherence-chongqing.xlsx")
        # Drop question #5 entirely
        quest["questions"] = [q for q in quest["questions"] if q["number"] != 5]
        quest["question_count"] = len(quest["questions"])
        theme = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片依从性与用药习惯的调研问卷-患者")
        r = bind(theme, quest)
        self.assertFalse(r["passed"])
        self.assertTrue(any("q03" in e["location"] for e in r["errors"]))


# ---------------------------------------------------------------------------
# B-fix-3: preflight uses bindings; new numeric self-consistency
# ---------------------------------------------------------------------------
class PreflightTests(unittest.TestCase):
    def setUp(self):
        self.lib = load_library(THEME_LIB)

    def test_master_baseline_passes(self):
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        theme = find_theme(self.lib, content["meta"]["theme"])
        r = run_preflight(content, quest, theme)
        self.assertTrue(r["passed"], r["errors"])

    def test_real_adherence_passes(self):
        content = json.loads((REAL / "adherence-chongqing-content.json").read_text(encoding="utf-8"))
        quest = parse_sheet(REAL / "adherence-chongqing.xlsx")
        theme = find_theme(self.lib, content["meta"]["theme"])
        r = run_preflight(content, quest, theme)
        self.assertTrue(r["passed"], r["errors"])

    def test_real_efficacy_passes(self):
        content = json.loads((REAL / "efficacy-zhejiang-content.json").read_text(encoding="utf-8"))
        quest = parse_sheet(REAL / "efficacy-zhejiang.xlsx")
        theme = find_theme(self.lib, content["meta"]["theme"])
        r = run_preflight(content, quest, theme)
        self.assertTrue(r["passed"], r["errors"])

    def test_pct_vs_count_inconsistency_rejected(self):
        """Tamper a pct without changing count → preflight must reject."""
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        # q01 first option originally 669/35.99%; bump pct to 99% (count still 669)
        for i, q in enumerate(quest["questions"]):
            if q["number"] == 1:
                quest["questions"][i]["options"][0]["pct"] = "99.00%"
                break
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        theme = find_theme(self.lib, content["meta"]["theme"])
        r = run_preflight(content, quest, theme)
        self.assertFalse(r["passed"])
        self.assertTrue(any("pct=99.0" in str(e["actual"]) for e in r["errors"]),
                        f"expected pct/count mismatch error, got {r['errors']}")

    def test_pct_out_of_range_rejected(self):
        """Value > 100% (e.g. legacy '1%' bug producing '100%' would survive,
        but '150%' must be rejected)."""
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        for q in quest["questions"]:
            if q["number"] == 1:
                q["options"][0]["pct"] = "150.00%"
                break
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        theme = find_theme(self.lib, content["meta"]["theme"])
        r = run_preflight(content, quest, theme)
        self.assertFalse(r["passed"])
        self.assertTrue(any("0%–100%" in e["expected"] for e in r["errors"]))

    def test_banned_medical_phrase_in_overview_rejected(self):
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        content["overview"] = content["overview"] + "本品安全性极高、无风险。"
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        theme = find_theme(self.lib, content["meta"]["theme"])
        r = run_preflight(content, quest, theme)
        self.assertFalse(r["passed"])

    def test_question_type_warning_when_unset(self):
        """After P2-5 upgrade: all 82 questions are now 'single'.
        No question_type warnings should appear. P1 category-label migration
        warnings (12 for master fixture) are expected and non-blocking."""
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        theme = find_theme(self.lib, content["meta"]["theme"])
        r = run_preflight(content, quest, theme)
        # 12 warnings from P1: AI category_labels differ from theme library (expected, non-blocking)
        self.assertEqual(r["warning_count"], 12)
        self.assertTrue(r["passed"])

    def test_question_type_single_enforces_sum(self):
        """When a question is explicitly 'single', sum(pct) must be ≈100."""
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        # Set q01's pct values to clearly not sum to 100
        for q in quest["questions"]:
            if q["number"] == 1:
                q["options"][0]["pct"] = "20.00%"
                q["options"][0]["count"] = 372  # 20% of 1859
                break
        # Override theme to mark q01 as 'single'
        theme = copy.deepcopy(find_theme(self.lib, content["meta"]["theme"]))
        theme["questions"][0]["question_type"] = "single"
        r = run_preflight(content, quest, theme)
        self.assertFalse(r["passed"])
        self.assertTrue(any("sum_pct" in e["location"] for e in r["errors"]))


# ---------------------------------------------------------------------------
# Template preflight (preserved)
# ---------------------------------------------------------------------------
class TemplatePreflightTests(unittest.TestCase):
    def test_template_passes(self):
        r = run_template_preflight(TEMPLATE, MANIFEST)
        self.assertTrue(r["passed"], r["errors"])


# ---------------------------------------------------------------------------
# B-fix-5: final_validate reads payload and rejects tampered tables
# ---------------------------------------------------------------------------
class FinalValidatePayloadTests(unittest.TestCase):
    def _make_docx(self, tmp: Path, fixture: str = "master"):
        content_path = FIX / f"{fixture}-content.json"
        quest_path = FIX / f"{fixture}-questionnaire.xlsx"
        content = json.loads(content_path.read_text(encoding="utf-8"))
        quest = parse_sheet(quest_path)
        theme = find_theme(load_library(THEME_LIB), content["meta"]["theme"])
        payload = build_payload(content, quest, theme)
        out = tmp / "out.docx"
        render(payload, TEMPLATE, out)
        return out, payload, theme

    def test_clean_render_passes(self):
        with tempfile.TemporaryDirectory() as t:
            out, payload, theme = self._make_docx(Path(t))
            r = validate_report(
                out,
                payload=payload,
                theme_question_count=len(theme["questions"]),
                dimension_count=len(theme["dimensions"]),
                expected_brand=payload["meta"]["brand"],
                expected_region=payload["meta"]["region"],
                expected_period=payload["meta"]["survey_period"],
                expected_valid_count=payload["meta"]["valid_count"],
            )
            self.assertTrue(r["passed"], r["errors"])

    def test_swapped_table_data_rejected(self):
        """If payload says row[0]=669 but docx shows 999, final must fail."""
        with tempfile.TemporaryDirectory() as t:
            out, payload, theme = self._make_docx(Path(t))
            # Mutate the payload AFTER rendering so docx and payload disagree
            payload["dimensions"][0]["questions"][0]["rows"][0]["count"] = 999
            r = validate_report(
                out,
                payload=payload,
                theme_question_count=len(theme["questions"]),
                dimension_count=len(theme["dimensions"]),
            )
            self.assertFalse(r["passed"])
            self.assertTrue(any("q_table" in e["location"] for e in r["errors"]))

    def test_swapped_question_heading_rejected(self):
        """If payload claims a different analysis_title than what's in docx."""
        with tempfile.TemporaryDirectory() as t:
            out, payload, theme = self._make_docx(Path(t))
            payload["dimensions"][0]["questions"][0]["analysis_title"] = "完全错误的标题"
            r = validate_report(
                out,
                payload=payload,
                theme_question_count=len(theme["questions"]),
                dimension_count=len(theme["dimensions"]),
            )
            self.assertFalse(r["passed"])
            self.assertTrue(any("q_heading" in e["location"] for e in r["errors"]))


# ---------------------------------------------------------------------------
# End-to-end on real questionnaires
# ---------------------------------------------------------------------------
class RealQuestionnaireE2ETests(unittest.TestCase):
    """Drive the full pipeline on the two real xlsx that originally caught
    the bugs. This is the regression of last resort."""

    def _run(self, real_basename: str, theme_name: str, valid_count: int):
        with tempfile.TemporaryDirectory() as tmp:
            content = json.loads(
                (REAL / f"{real_basename}-content.json").read_text(encoding="utf-8")
            )
            quest = parse_sheet(REAL / f"{real_basename}.xlsx")
            theme = find_theme(load_library(THEME_LIB), theme_name)
            pre = run_preflight(content, quest, theme)
            self.assertTrue(pre["passed"], pre["errors"])
            payload = build_payload(content, quest, theme)
            out = Path(tmp) / "out.docx"
            render(payload, TEMPLATE, out)
            fin = validate_report(
                out,
                payload=payload,
                theme_question_count=len(theme["questions"]),
                dimension_count=len(theme["dimensions"]),
                expected_brand=payload["meta"]["brand"],
                expected_region=payload["meta"]["region"],
                expected_period=payload["meta"]["survey_period"],
                expected_valid_count=payload["meta"]["valid_count"],
            )
            self.assertTrue(fin["passed"], fin["errors"])

    def test_real_adherence_chongqing(self):
        self._run("adherence-chongqing",
                  "厄贝沙坦氢氯噻嗪片依从性与用药习惯的调研问卷-患者", 941)

    def test_real_efficacy_zhejiang(self):
        self._run("efficacy-zhejiang",
                  "厄贝沙坦氢氯噻嗪片用药体验与疗效反馈-患者调查问卷", 1445)

    def test_real_efficacy_q6_d_is_one_percent_not_100(self):
        """Direct regression for the headline P0-2 bug."""
        quest = parse_sheet(REAL / "efficacy-zhejiang.xlsx")
        # q6 = the 6th question by display_number (also source #6 here)
        q6 = next(q for q in quest["questions"] if q["number"] == 6)
        d = next(o for o in q6["options"] if o["label"] == "D")
        self.assertEqual(d["pct"], "1.00%")
        self.assertEqual(d["count"], 17)


class StructureTests(unittest.TestCase):
    def test_no_external_dependencies_listed_in_skill_md(self):
        text = (SKILL_ROOT / "SKILL.md").read_text(encoding="utf-8")
        for tok in ("Fix-JLK", "fix_jlk", "外部主模板", "/爱诺问卷模板/"):
            self.assertNotIn(tok, text)

    def test_no_chart_or_embed_in_template(self):
        from docx import Document
        from docx.oxml.ns import qn
        d = Document(str(TEMPLATE))
        self.assertEqual(len(d.element.body.findall('.//' + qn('c:chart'))), 0)
        self.assertEqual(len(d.element.body.findall('.//' + qn('w:object'))), 0)


# ---------------------------------------------------------------------------
# P0 regression: theme library from Excel (10 themes, 117 questions)
# ---------------------------------------------------------------------------
class ExcelThemeLibraryTests(unittest.TestCase):
    def setUp(self):
        self.lib = load_library(THEME_LIB)

    def test_10_themes_117_questions(self):
        self.assertEqual(self.lib["theme_count"], 10)
        self.assertEqual(self.lib["question_total"], 117)

    def test_new_themes_exist(self):
        """The 3 new themes (110) from the latest Excel must be findable."""
        new_themes = [
            "厄贝沙坦氢氯噻嗪片-疾病认知水平-患者",
            "厄贝沙坦氢氯噻嗪片对特定疾病领域的调研（原发性高血压）-患者",
            "补中益气口服液的价格敏感度调研-患者",
        ]
        for name in new_themes:
            t = find_theme(self.lib, name)
            self.assertEqual(t["theme"], name)
            self.assertGreater(len(t["questions"]), 0)
            self.assertGreater(len(t["dimensions"]), 0)

    def test_all_dimensions_have_intros(self):
        """Every dimension across all 10 themes must have a non-empty intro."""
        for t in self.lib["themes"]:
            for dim in t["dimensions"]:
                self.assertIn("intro", dim, f"{t['theme']} dim missing intro")
                self.assertGreater(len(dim["intro"]), 20,
                                   f"{t['theme']}/{dim['dimension_id']} intro too short: {dim['intro'][:30]}")

    def test_category_patches_preserved_after_rebuild(self):
        """Theme 1 still has category_header/labels after Excel rebuild + migration."""
        t = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        for q in t["questions"]:
            self.assertIn("category_header", q, f"{q['question_ref']} missing category_header")
            self.assertIn("category_labels", q, f"{q['question_ref']} missing category_labels")
            self.assertEqual(len(q["category_labels"]), 4,
                             f"{q['question_ref']} should have 4 labels")

    def test_question_refs_are_q01_q02_format(self):
        """question_ref must be q01/q02 by display order, not raw source_number."""
        t = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片用药体验与疗效反馈-患者调查问卷")
        refs = [q["question_ref"] for q in t["questions"]]
        self.assertEqual(refs[0], "q01")
        self.assertEqual(refs[-1], f"q{len(t['questions']):02d}")

    def test_source_number_matches_excel(self):
        """source_question_number must match Excel 题号 (not display order)."""
        t = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        # Satisfaction theme: Excel rows are 1,2,11,3,4,7,10,12,5,6,8,9
        # Display order is 1..12, source_numbers differ
        src_nums = [q["source_question_number"] for q in t["questions"]]
        self.assertEqual(src_nums, [1, 2, 11, 3, 4, 7, 10, 12, 5, 6, 8, 9])

    def test_old_theme_e2e_still_works(self):
        """Verify satisfaction theme pipeline still passes with new library."""
        import copy, tempfile
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        theme = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        result = run_preflight(content, quest, theme)
        self.assertTrue(result["passed"], f"Preflight failed: {result['errors'][:3]}")


# ---------------------------------------------------------------------------
class DateFormatterTests(unittest.TestCase):
    def test_cover_period_standard(self):
        self.assertEqual(
            _format_cover_period("2026年04月01日-04月30日"),
            "2026.04.01-04.30",
        )

    def test_cover_period_single_digit_month_day(self):
        self.assertEqual(
            _format_cover_period("2026年5月1日-5月31日"),
            "2026.05.01-05.31",
        )

    def test_cover_period_dash(self):
        self.assertEqual(
            _format_cover_period("2026年05月01日—05月31日"),
            "2026.05.01-05.31",
        )

    def test_cover_period_empty(self):
        self.assertEqual(_format_cover_period(""), "")

    def test_cover_period_unrecognised(self):
        self.assertEqual(
            _format_cover_period("2026年春季"),
            "2026年春季",
        )

    def test_survey_month_standard(self):
        self.assertEqual(
            _format_survey_month("2026年04月01日-04月30日"),
            "2026年4月",
        )

    def test_survey_month_single_digit(self):
        self.assertEqual(
            _format_survey_month("2026年12月01日-12月31日"),
            "2026年12月",
        )

    def test_survey_month_empty(self):
        self.assertEqual(_format_survey_month(""), "")


# ---------------------------------------------------------------------------
# P0 regression: criteria cleanup
# ---------------------------------------------------------------------------
class CriteriaCleanupTests(unittest.TestCase):
    def test_strips_A_prefix(self):
        self.assertEqual(
            _clean_criteria("A.短时间内就能感受到血压下降"),
            "短时间内就能感受到血压下降",
        )

    def test_strips_B_prefix(self):
        self.assertEqual(
            _clean_criteria("B.全天血压波动小，基本稳定"),
            "全天血压波动小，基本稳定",
        )

    def test_strips_C_prefix(self):
        self.assertEqual(
            _clean_criteria("C.偶有波动但可接受"),
            "偶有波动但可接受",
        )

    def test_strips_D_prefix(self):
        self.assertEqual(
            _clean_criteria("D.血压波动较大，难以稳定"),
            "血压波动较大，难以稳定",
        )

    def test_no_prefix_unchanged(self):
        self.assertEqual(
            _clean_criteria("价格实惠无负担"),
            "价格实惠无负担",
        )

    def test_empty_unchanged(self):
        self.assertEqual(_clean_criteria(""), "")

    def test_prefix_with_extra_whitespace(self):
        self.assertEqual(
            _clean_criteria("A.  短时间内就能感受到血压下降"),
            "短时间内就能感受到血压下降",
        )


# ---------------------------------------------------------------------------
# P1 regression: theme library now carries dimension intros + category data
# ---------------------------------------------------------------------------
class ThemeLibraryP0ExtrasTests(unittest.TestCase):
    def setUp(self):
        self.lib = load_library(THEME_LIB)

    def test_satisfaction_theme_has_dimension_intros(self):
        """Theme 1 (satisfaction) must have intros from master-reference.docx."""
        t = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        for dim in t["dimensions"]:
            self.assertIn("intro", dim)
            self.assertGreater(len(dim.get("intro", "")), 50,
                               f"dim {dim['dimension_id']} intro too short")

    def test_all_themes_have_dimension_intros(self):
        """All 10 themes now have dimension intros from Excel 维度描述 column."""
        for theme_name in [t["theme"] for t in self.lib["themes"]]:
            t = find_theme(self.lib, theme_name)
            for dim in t["dimensions"]:
                self.assertIn("intro", dim,
                              f"{theme_name} / {dim['dimension_id']} missing intro")
                self.assertGreater(len(dim.get("intro", "")), 20,
                                   f"{theme_name} / {dim['dimension_id']} intro too short")

    def test_satisfaction_questions_have_category_header_and_labels(self):
        t = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        for q in t["questions"]:
            self.assertIn("category_header", q,
                          f"{q['question_ref']} missing category_header")
            self.assertGreater(len(q.get("category_header", "")), 0,
                               f"{q['question_ref']} category_header empty")
            self.assertIn("category_labels", q,
                          f"{q['question_ref']} missing category_labels")
            self.assertEqual(len(q.get("category_labels", [])), 4,
                             f"{q['question_ref']} needs 4 labels, got {len(q.get('category_labels',[]))}")

    def test_category_header_vary_per_question(self):
        """Each question has its own category header (not a single generic label)."""
        t = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        headers = [q["category_header"] for q in t["questions"]]
        unique = set(headers)
        self.assertGreater(len(unique), 1, "All questions share the same header — expected varied")


# ---------------------------------------------------------------------------
# P1 regression: category_labels migration — AI not required when lib has them
# ---------------------------------------------------------------------------
class CategoryLabelsMigrationTests(unittest.TestCase):
    def setUp(self):
        self.lib = load_library(THEME_LIB)
        self.theme = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")

    def test_no_category_labels_in_content_passes_when_lib_has_them(self):
        """Theme 1 has category_labels in library → AI can omit them entirely."""
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        for ref in list(content["question_analysis"].keys()):
            if "category_labels" in content["question_analysis"][ref]:
                del content["question_analysis"][ref]["category_labels"]
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        result = run_preflight(content, quest, self.theme)
        self.assertTrue(result["passed"],
                        f"Expected pass without category_labels, got errors: {result['errors']}")

    def test_ai_labels_different_from_lib_produces_warning_not_error(self):
        """AI provides different labels → warning, not error; preflight still passes."""
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        content["question_analysis"]["q01"]["category_labels"] = ["很快", "还行", "很慢", "无感"]
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        result = run_preflight(content, quest, self.theme)
        self.assertTrue(result["passed"],
                        f"Expected pass even with mismatched labels, got errors: {result['errors']}")
        self.assertGreater(result["warning_count"], 0,
                           "Expected at least 1 warning for mismatched labels")

    def test_ai_labels_matching_lib_passes_clean(self):
        """AI provides labels identical to library → pass, no warnings about labels."""
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        # Set labels to match library
        t = find_theme(self.lib, "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        for q in t["questions"]:
            content["question_analysis"][q["question_ref"]]["category_labels"] = q["category_labels"]
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        result = run_preflight(content, quest, self.theme)
        self.assertTrue(result["passed"],
                        f"Expected pass with matching labels, got errors: {result['errors']}")
        label_warnings = [w for w in result["warnings"] if "category_labels" in w.get("location", "")]
        self.assertEqual(len(label_warnings), 0,
                         f"Expected 0 label warnings, got: {label_warnings}")


# ---------------------------------------------------------------------------
# P0 regression: count ban in insights
# ---------------------------------------------------------------------------
class InsightsCountBanTests(unittest.TestCase):
    def setUp(self):
        self.content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        self.questionnaire = quest
        self.theme = find_theme(load_library(THEME_LIB),
                                "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")

    def test_insight_with_count_reference_rejected(self):
        """An insight containing '669人' must be rejected."""
        # Tamper a valid insight
        self.content["question_analysis"]["q01"]["insights"][0] = \
            "调研显示，669人认为起效快，占比35.99%，整体表现良好。"
        result = run_preflight(self.content, self.questionnaire, self.theme)
        self.assertFalse(result["passed"], "Expected preflight to reject count in insight")
        self.assertTrue(
            any("禁止引用人数" in e.get("expected", "") for e in result["errors"]),
            f"No count-ban error found in: {result['errors']}",
        )

    def test_insight_without_count_passes(self):
        """An insight with only percentages should pass."""
        self.content["question_analysis"]["q01"]["insights"][0] = \
            "调研结果显示，35.99%患者认为起效速度较快且能在短时间内感受到血压下降，34.97%认为符合预期，近七成整体认可起效表现良好。"
        result = run_preflight(self.content, self.questionnaire, self.theme)
        self.assertTrue(result["passed"], result.get("errors", []))


# ---------------------------------------------------------------------------
# P0 regression: cover period in payload
# ---------------------------------------------------------------------------
class CoverPeriodPayloadTests(unittest.TestCase):
    def test_cover_period_is_formatted(self):
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        theme = find_theme(load_library(THEME_LIB),
                           "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        payload = build_payload(content, quest, theme)
        self.assertEqual(payload["cover"]["period"], "2026.04.01-04.30")
        self.assertEqual(payload["survey_info"]["survey_period"], "2026年4月")

    def test_criteria_cleaned_in_payload(self):
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        theme = find_theme(load_library(THEME_LIB),
                           "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        payload = build_payload(content, quest, theme)
        # Check first question's first row criteria
        q1 = payload["dimensions"][0]["questions"][0]
        first_criteria = q1["rows"][0]["criteria"]
        self.assertFalse(
            first_criteria.startswith(("A.", "B.", "C.", "D.")),
            f"Criteria not cleaned: {first_criteria!r}",
        )

    def test_dimension_intro_from_library(self):
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        theme = find_theme(load_library(THEME_LIB),
                           "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        payload = build_payload(content, quest, theme)
        dim1 = payload["dimensions"][0]
        self.assertGreater(len(dim1.get("intro", "")), 50,
                           "Dimension intro not populated from theme library")

    def test_category_header_in_payload(self):
        content = json.loads((FIX / "master-content.json").read_text(encoding="utf-8"))
        quest = parse_sheet(FIX / "master-questionnaire.xlsx")
        theme = find_theme(load_library(THEME_LIB),
                           "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）")
        payload = build_payload(content, quest, theme)
        q1 = payload["dimensions"][0]["questions"][0]
        self.assertEqual(q1["table_header"][0], "起效等级")


if __name__ == "__main__":
    unittest.main()
