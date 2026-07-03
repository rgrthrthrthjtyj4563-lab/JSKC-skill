#!/usr/bin/env python3
"""Build deterministic test fixtures for three themes.

* master-questionnaire.xlsx / master-content.json
    — REAL data extracted verbatim from master-reference.docx
      (12 questions, Shanghai, 1859 respondents, 2026年04月).
* adherence-questionnaire.xlsx / adherence-content.json
    — SYNTHETIC data, fixed values, 10 questions.
* efficacy-questionnaire.xlsx / efficacy-content.json
    — SYNTHETIC data, fixed values, 14 questions.

All synthetic data is deterministic (no random seed needed because we use
fixed values directly). Synthetic fixtures carry an explicit
"_synthetic": true marker in their content JSON so anyone reading the file
knows the numbers are made-up for tests only.
"""
from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook

SKILL_ROOT = Path(__file__).resolve().parent.parent
FIX_DIR = SKILL_ROOT / "tests" / "fixtures"
FIX_DIR.mkdir(parents=True, exist_ok=True)


def _write_xlsx(out_path: Path, questions: list[dict]) -> None:
    """questions: list of dicts with keys: source_number, text, total, options
       options: list of {label, text, count, pct}.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    row = 1
    for q in questions:
        n_opts = len(q["options"])
        ws.cell(row, 1, f"{q['source_number']}.{q['text']}")
        ws.cell(row, 2, "总计")
        for j, opt in enumerate(q["options"]):
            ws.cell(row, 3 + j, f"{opt['label']}.{opt['text']}")
        ws.cell(row + 1, 2, q["total"])
        for j, opt in enumerate(q["options"]):
            ws.cell(row + 1, 3 + j, opt["count"])
        for j, opt in enumerate(q["options"]):
            ws.cell(row + 2, 3 + j, opt["pct"])
        row += 4  # 3 rows + blank
    wb.save(str(out_path))


# ---------------------------------------------------------------------------
# Theme 1: master satisfaction (real data from master report)
# ---------------------------------------------------------------------------
MASTER_QUESTIONS = [
    # q01 — table 1 (source #1)
    {"source_number": 1, "text": "您对厄贝沙坦氢氯噻嗪片的起效速度满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"短时间内就能感受到血压下降","count":669,"pct":"35.99%"},
         {"label":"B","text":"起效速度符合预期","count":650,"pct":"34.97%"},
         {"label":"C","text":"起效略慢但能接受","count":241,"pct":"12.96%"},
         {"label":"D","text":"起效慢影响治疗信心","count":299,"pct":"16.08%"},
     ]},
    # q02 — table 2 (source #2)
    {"source_number": 2, "text": "您对厄贝沙坦氢氯噻嗪片服用后血压的稳定性满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"全天血压波动小","count":587,"pct":"31.58%"},
         {"label":"B","text":"仅偶尔有小幅波动","count":728,"pct":"39.16%"},
         {"label":"C","text":"血压波动幅度较大","count":209,"pct":"11.24%"},
         {"label":"D","text":"血压有波动但不确定原因","count":335,"pct":"18.02%"},
     ]},
    # q03 — table 3 (source #11)
    {"source_number": 11, "text": "您对厄贝沙坦氢氯噻嗪片长期服用（如3个月以上）的疗效稳定性满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"长期疗效稳定无下降","count":669,"pct":"35.99%"},
         {"label":"B","text":"长期疗效基本稳定","count":594,"pct":"31.95%"},
         {"label":"C","text":"长期疗效略有波动","count":185,"pct":"9.95%"},
         {"label":"D","text":"目前未长期服用","count":411,"pct":"22.11%"},
     ]},
    # q04 — table 4 (source #3)
    {"source_number": 3, "text": "您对厄贝沙坦氢氯噻嗪片的安全性满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"未出现不良反应","count":669,"pct":"35.99%"},
         {"label":"B","text":"仅出现轻微不适且可忍受","count":501,"pct":"26.95%"},
         {"label":"C","text":"出现不良反应但不影响用药","count":223,"pct":"11.99%"},
         {"label":"D","text":"听说会出现不良反应，有所顾虑","count":466,"pct":"25.07%"},
     ]},
    # q05 — table 5 (source #4)
    {"source_number": 4, "text": "您对厄贝沙坦氢氯噻嗪片的服药频率满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"频率合理易坚持","count":427,"pct":"22.97%"},
         {"label":"B","text":"基本不影响日常安排","count":278,"pct":"14.95%"},
         {"label":"C","text":"偶尔会因频率问题漏服","count":501,"pct":"26.95%"},
         {"label":"D","text":"长期服用难以坚持","count":653,"pct":"35.13%"},
     ]},
    # q06 — table 6 (source #7)
    {"source_number": 7, "text": "您对厄贝沙坦氢氯噻嗪片说明书中“用法用量”描述的清晰度满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"内容清晰易理解","count":483,"pct":"25.98%"},
         {"label":"B","text":"核心信息明确","count":613,"pct":"32.98%"},
         {"label":"C","text":"部分表述不够通俗","count":427,"pct":"22.97%"},
         {"label":"D","text":"内容难读懂","count":336,"pct":"18.07%"},
     ]},
    # q07 — table 7 (source #10)
    {"source_number": 10, "text": "您对厄贝沙坦氢氯噻嗪片的药品外观（如药片颜色、形状）满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"外观规整易识别","count":483,"pct":"25.98%"},
         {"label":"B","text":"外观无明显问题","count":632,"pct":"34.00%"},
         {"label":"C","text":"外观无特殊优势","count":427,"pct":"22.97%"},
         {"label":"D","text":"外观易与其他药片混淆","count":317,"pct":"17.05%"},
     ]},
    # q08 — table 8 (source #12)
    {"source_number": 12, "text": "您对厄贝沙坦氢氯噻嗪片的药品有效期（如保质期时长）满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"有效期长便于储存","count":687,"pct":"36.96%"},
         {"label":"B","text":"有效期能满足使用需求","count":557,"pct":"29.96%"},
         {"label":"C","text":"有效期较短需频繁购买","count":316,"pct":"17.00%"},
         {"label":"D","text":"有效期过短","count":299,"pct":"16.08%"},
     ]},
    # q09 — table 9 (source #5)
    {"source_number": 5, "text": "您对厄贝沙坦氢氯噻嗪片的价格满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"价格实惠无负担","count":557,"pct":"29.96%"},
         {"label":"B","text":"价格合理可接受","count":613,"pct":"32.97%"},
         {"label":"C","text":"价格略高但能承担","count":446,"pct":"23.99%"},
         {"label":"D","text":"长期服用，经济压力大","count":243,"pct":"13.08%"},
     ]},
    # q10 — table 10 (source #6)
    {"source_number": 6, "text": "您对购买厄贝沙坦氢氯噻嗪片的渠道便利性（如药店距离、线上购买）满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"购买渠道多且便捷","count":743,"pct":"39.97%"},
         {"label":"B","text":"能轻松找到购买渠道","count":892,"pct":"47.98%"},
         {"label":"C","text":"购买渠道有限但能买到","count":185,"pct":"9.95%"},
         {"label":"D","text":"购买困难","count":39,"pct":"2.10%"},
     ]},
    # q11 — table 11 (source #8)
    {"source_number": 8, "text": "您对厄贝沙坦氢氯噻嗪片服用后生活质量（如睡眠、活动能力）改善效果的满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"生活质量大幅提升","count":446,"pct":"23.99%"},
         {"label":"B","text":"生活质量有明显改善","count":725,"pct":"39.00%"},
         {"label":"C","text":"生活质量无明显变化","count":241,"pct":"12.96%"},
         {"label":"D","text":"感觉情绪低落，对生活质量有影响","count":447,"pct":"24.05%"},
     ]},
    # q12 — table 12 (source #9)
    {"source_number": 9, "text": "您对厄贝沙坦氢氯噻嗪片的品牌信任度满意度如何？", "total": 1859,
     "options": [
         {"label":"A","text":"完全信任该品牌","count":408,"pct":"21.94%"},
         {"label":"B","text":"对品牌有一定信任","count":260,"pct":"13.99%"},
         {"label":"C","text":"对品牌信任度一般","count":464,"pct":"24.96%"},
         {"label":"D","text":"对品牌无了解","count":727,"pct":"39.11%"},
     ]},
]

# ---------------------------------------------------------------------------
# Theme 2: adherence — SYNTHETIC questionnaire in ORIGINAL questionnaire order
# (1..10), matching real-world data shape. The theme rearranges these via
# source_question_number (1,3,5,9,2,4,6,7,8,10); the binding module is
# responsible for mapping them back to theme refs.
# Question texts MUST match theme_library.questions[*].question_text exactly
# so that text_match_kind == exact for every row.
# ---------------------------------------------------------------------------
ADHERENCE_RAW_QUESTIONS_BY_SRC = {
    1: ("您服用厄贝沙坦氢氯噻嗪片的主要原因是什么？", [
        ("A","控制高血压","420","35.00%"),
        ("B","医生处方建议","480","40.00%"),
        ("C","家人推荐","180","15.00%"),
        ("D","其他原因","120","10.00%"),
    ]),
    2: ("在服用此药期间，您监测血压的频率是？", [
        ("A","每天监测","360","30.00%"),
        ("B","每周监测","540","45.00%"),
        ("C","每月监测","180","15.00%"),
        ("D","几乎不监测","120","10.00%"),
    ]),
    3: ("您对“厄贝沙坦氢氯噻嗪片”的降压作用了解多少？", [
        ("A","非常清楚","300","25.00%"),
        ("B","比较清楚","480","40.00%"),
        ("C","了解一点","300","25.00%"),
        ("D","完全不了解","120","10.00%"),
    ]),
    4: ("服药期间，您是否主动避免饮酒或高盐饮食？", [
        ("A","始终避免","540","45.00%"),
        ("B","大多数时候避免","360","30.00%"),
        ("C","偶尔避免","180","15.00%"),
        ("D","从不避免","120","10.00%"),
    ]),
    5: ("您如何获取关于此药的用药知识？", [
        ("A","医生药师告知","540","45.00%"),
        ("B","药品说明书","300","25.00%"),
        ("C","网络或社交媒体","240","20.00%"),
        ("D","亲友介绍","120","10.00%"),
    ]),
    6: ("您是否会自行调整（增加或减少）厄贝沙坦氢氯噻嗪片的服用剂量？", [
        ("A","从不调整","600","50.00%"),
        ("B","偶尔根据血压调整","360","30.00%"),
        ("C","经常自行调整","180","15.00%"),
        ("D","血压稳定时停药","60","5.00%"),
    ]),
    7: ("您主要通过什么方式来提醒自己按时服药？", [
        ("A","手机提醒","420","35.00%"),
        ("B","药盒分装","300","25.00%"),
        ("C","家人提醒","240","20.00%"),
        ("D","无固定提醒","240","20.00%"),
    ]),
    8: ("您是否同时服用其他降压药或保健品？", [
        ("A","否","600","50.00%"),
        ("B","偶尔联合服用","240","20.00%"),
        ("C","长期联合服用","240","20.00%"),
        ("D","仅服保健品","120","10.00%"),
    ]),
    9: ("您是否参加过与厄贝沙坦氢氯噻嗪片用药相关的健康讲座或培训？", [
        ("A","多次参加","240","20.00%"),
        ("B","参加过一次","360","30.00%"),
        ("C","听说过未参加","360","30.00%"),
        ("D","从未参加","240","20.00%"),
    ]),
    10: ("您认为通过哪些方式可以提高患者服用厄贝沙坦氢氯噻嗪片的依从性？", [
        ("A","定期复诊提醒","480","40.00%"),
        ("B","用药随访服务","360","30.00%"),
        ("C","血压远程监测","240","20.00%"),
        ("D","健康教育材料","120","10.00%"),
    ]),
}

# Total for adherence: 1200 = 420+480+180+120 etc. We pass sample_size=1200.
ADHERENCE_QUESTIONS = [
    {
        "source_number": sn,
        "text": tx,
        "total": 1200,
        "options": [
            {"label": L, "text": T, "count": int(C), "pct": P}
            for (L, T, C, P) in opts
        ],
    }
    for sn, (tx, opts) in ADHERENCE_RAW_QUESTIONS_BY_SRC.items()
]

# ---------------------------------------------------------------------------
# Theme 3: efficacy (synthetic, 14 questions)
# Theme name: 厄贝沙坦氢氯噻嗪片用药体验与疗效反馈-患者调查问卷
# ---------------------------------------------------------------------------
EFFICACY_QUESTIONS = []
for i in range(1, 15):
    EFFICACY_QUESTIONS.append({
        "source_number": i,
        "text": f"疗效反馈测试题{i}：本次合成数据仅用于流水线验证？",
        "total": 1500,
        "options": [
            {"label":"A","text":f"高度认可（题{i}）","count":600,"pct":"40.00%"},
            {"label":"B","text":f"基本认可（题{i}）","count":450,"pct":"30.00%"},
            {"label":"C","text":f"一般感受（题{i}）","count":300,"pct":"20.00%"},
            {"label":"D","text":f"需改进（题{i}）","count":150,"pct":"10.00%"},
        ],
    })


# ---------------------------------------------------------------------------
# Content builder helpers (deterministic, satisfies preflight length rules)
# ---------------------------------------------------------------------------
def _build_content(
    theme: str,
    product: str,
    brand: str,
    region: str,
    survey_period: str,
    valid_count: int,
    questions_with_meta: list[dict],  # combined questionnaire-ish entries
    is_synthetic: bool = False,
) -> dict:
    """questions_with_meta: list of dicts containing keys:
         ref, source_number, analysis_title, question_text, options(list of dict)
       Returns a complete report_content.json structure that passes preflight.
    """
    n = len(questions_with_meta)

    def pad(text: str, target: int) -> str:
        # P1-2 fix: never truncate; only append full filler sentences.
        filler = "据本次样本反馈，相关情况详见后文分析。"
        while len(text) < target:
            text += filler
        return text

    overview = pad(
        f"本报告基于{region}{valid_count}名受访患者关于{theme}的样本反馈，"
        f"围绕患者真实用药感受与产品改进方向开展系统性梳理。"
        f"本次样本结果显示，受访患者反馈表明产品在多个维度具备改进空间，"
        f"在本次调研范围内为后续患者支持与产品迭代提供数据参考。", 130
    )

    background = [
        pad(
            f"在{region}地区慢病管理实践不断深入的背景下，{product}（{brand}）作为代表性用药品种，"
            f"其患者真实使用体验越来越受到行业关注。本次样本结果显示，"
            f"受访患者反馈表明产品在不同维度的实际表现存在差异，"
            f"为后续优化提供了重要参考。该分布提示后续患者支持可关注以患者反馈为中心的服务体系建设。",
            130,
        ),
        pad(
            f"本次{survey_period}的调研基于{valid_count}名有效样本，"
            f"覆盖了不同年龄段与用药年限的患者群体。在本次调研范围内，"
            f"通过结构化问卷收集患者评价，"
            f"以期为厂商优化服务、为政策制定提供来自一线患者的真实声音。"
            f"本报告所有结论均严格基于样本数据。",
            130,
        ),
    ]

    objectives = [
        pad(f"在{region}全面评估{product}受访患者反馈的整体分布与维度差异。", 32),
        pad("识别受访患者在用药体验中关注的核心维度，为后续服务优化提供数据基础。", 32),
        pad("梳理患者在不同维度的反馈结构，明确改进优先级与方向。", 32),
        pad("为厂商完善患者支持体系与服务流程提供来自一线样本的依据。", 32),
    ]

    # Question analysis: at least 2 of 3 insights must contain real data
    question_analysis = {}
    for q in questions_with_meta:
        ref = q["ref"]
        opts = q["options"]
        intro = pad(
            f"本题聚焦{q['analysis_title']}相关反馈，"
            f"在本次调研范围内回收{q['total']}份样本，"
            f"用于反映受访患者在该维度的真实感受分布。",
            55,
        )
        ins1 = pad(
            f"从分布来看，{opts[0]['pct']}的受访患者选择“{opts[0]['text']}”，"
            f"{opts[1]['pct']}选择“{opts[1]['text']}”，"
            f"两类合计反映该维度的主流反馈方向。在本次调研范围内，正向反馈呈现稳定占比。",
            65,
        )
        ins2 = pad(
            f"中性与改进反馈方面，{opts[2]['pct']}选择“{opts[2]['text']}”，"
            f"{opts[3]['pct']}选择“{opts[3]['text']}”，"
            f"该分布提示后续患者支持可关注该群体的具体诉求。"
            f"本次样本结果显示需结合服务层面进一步分析。",
            65,
        )
        ins3 = pad(
            f"受访患者反馈表明，该维度反馈整体呈现差异化分布，"
            f"建议结合患者教育、随访沟通等手段提升相关体验。"
            f"在本次调研范围内，相应改进措施有望提升整体满意度水平。",
            65,
        )
        labels = ["认可", "基本认可", "中性", "改进"][: len(opts)]
        # ensure unique labels
        labels = [f"{lab}{i+1}" if labels.count(lab) > 1 else lab for i, lab in enumerate(labels)]
        question_analysis[ref] = {
            "intro": intro,
            "category_labels": labels,
            "insights": [ins1, ins2, ins3],
        }

    summary = {
        "overall": pad(
            f"本次{region}受访患者对{product}的整体反馈呈现差异化分布，"
            f"在多个维度均有不同程度的正向与改进反馈。本次样本结果显示，"
            f"受访患者反馈表明产品在体验层面具备进一步优化空间，"
            f"为后续服务改进与精细化管理提供了具体方向。", 110),
        "strengths": [
            {"title": "正向反馈占比稳定", "body": pad(
                "在多数题目中超过一半的受访患者给出正向选择，"
                "本次样本结果显示该群体的反馈相对集中，"
                "可作为后续服务建设的基础。", 80)},
            {"title": "数据维度覆盖广", "body": pad(
                "本次调研覆盖了用药行为、用药认知与服务需求等多个维度，"
                "受访患者反馈表明各维度具备独立分析价值。", 80)},
            {"title": "样本基础扎实", "body": pad(
                f"在本次调研范围内共回收{valid_count}份有效样本，"
                "为后续分析提供了稳定的数据底盘。", 80)},
        ],
        "gaps": [
            {"title": "部分维度改进反馈明显", "body": pad(
                "在若干题目中改进类选项占比偏高，"
                "该分布提示后续患者支持可关注相应的服务环节。", 80)},
            {"title": "信息触达存在差异", "body": pad(
                "样本数据表明，受访患者在用药知识与服务触达方面存在差异化反馈，"
                "需结合患者教育进一步加强。", 80)},
        ],
        "recommendations": [
            {"title": "完善患者教育体系", "actions": [
                "建立面向中老年患者的通俗化用药指导材料",
                "结合社区慢病管理开展定期患者教育活动",
            ]},
            {"title": "优化服务触达渠道", "actions": [
                "搭建多渠道随访服务体系",
                "在主要购药渠道布设患者反馈通道",
                "通过数字化工具提升服务可达性",
            ]},
            {"title": "强化反馈闭环", "actions": [
                "建立基于样本的服务优化闭环",
                "对改进类反馈进行专项追踪与回访",
            ]},
        ],
        "outlook": [
            {"title": "深化样本驱动的服务迭代", "body": pad(
                "基于本次样本基础持续完善服务流程，"
                "推动以患者反馈为中心的迭代机制。", 80)},
            {"title": "拓展跨区域比较视角", "body": pad(
                "未来可在本报告基础上引入更多区域样本，"
                "进行横向对比与经验互鉴。", 80)},
            {"title": "构建持续追踪机制", "body": pad(
                "建立长期追踪体系，"
                "动态评估受访患者反馈的演变趋势，"
                "为产品迭代提供持续数据支撑。", 80)},
        ],
    }

    content = {
        "meta": {
            "theme": theme,
            "product": product,
            "brand": brand,
            "region": region,
            "survey_period": survey_period,
            "valid_count": valid_count,
            "service_provider": "江苏康彩生物科技有限公司",
        },
        "overview": overview,
        "background": background,
        "objectives": objectives,
        "question_analysis": question_analysis,
        "summary": summary,
    }
    if is_synthetic:
        content["_synthetic"] = True
        content["_synthetic_note"] = "Synthetic test fixture. Not real patient data."
    return content


def build_master_fixture():
    out_xlsx = FIX_DIR / "master-questionnaire.xlsx"
    _write_xlsx(out_xlsx, MASTER_QUESTIONS)

    # Build content: theme = master satisfaction
    theme_name = "厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版）"
    lib = json.loads((SKILL_ROOT / "data" / "theme_library.json").read_text(encoding="utf-8"))
    theme = next(t for t in lib["themes"] if t["theme"] == theme_name)
    # Pair theme questions with master data (same order)
    qmeta = []
    for tq, raw in zip(theme["questions"], MASTER_QUESTIONS):
        qmeta.append({
            "ref": tq["question_ref"],
            "source_number": raw["source_number"],
            "analysis_title": tq["analysis_title"],
            "question_text": tq["question_text"],
            "options": raw["options"],
            "total": raw["total"],
        })
    content = _build_content(
        theme=theme_name,
        product=theme["product"],
        brand=theme["brand"],
        region="上海市",
        survey_period="2026年04月01日-04月30日",
        valid_count=1859,
        questions_with_meta=qmeta,
        is_synthetic=False,
    )
    (FIX_DIR / "master-content.json").write_text(
        json.dumps(content, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def build_adherence_fixture():
    """Build adherence questionnaire xlsx (source order 1..10) and content JSON.

    The questionnaire is written in original questionnaire row order. The
    content JSON's q01..q10 refer to theme display order (1,3,5,9,2,4,6,7,8,10),
    so we look each ref's options up via theme.source_question_number, not
    by positional index.
    """
    out_xlsx = FIX_DIR / "adherence-questionnaire.xlsx"
    _write_xlsx(out_xlsx, ADHERENCE_QUESTIONS)
    theme_name = "厄贝沙坦氢氯噻嗪片依从性与用药习惯的调研问卷-患者"
    lib = json.loads((SKILL_ROOT / "data" / "theme_library.json").read_text(encoding="utf-8"))
    theme = next(t for t in lib["themes"] if t["theme"] == theme_name)
    by_src = {q["source_number"]: q for q in ADHERENCE_QUESTIONS}
    qmeta = []
    for tq in theme["questions"]:
        raw = by_src[tq["source_question_number"]]
        qmeta.append({
            "ref": tq["question_ref"],
            "source_number": raw["source_number"],
            "analysis_title": tq["analysis_title"],
            "question_text": tq["question_text"],
            "options": raw["options"],
            "total": raw["total"],
        })
    content = _build_content(
        theme=theme_name,
        product=theme["product"],
        brand=theme["brand"],
        region="江苏省南京市",
        survey_period="2026年05月01日-05月31日",
        valid_count=1200,
        questions_with_meta=qmeta,
        is_synthetic=True,
    )
    (FIX_DIR / "adherence-content.json").write_text(
        json.dumps(content, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def build_efficacy_fixture():
    # Theme efficacy uses 14 questions (synthetic). The theme's question texts
    # are taken from theme library; we ignore EFFICACY_QUESTIONS texts because
    # they are placeholders. We do reuse EFFICACY_QUESTIONS options.
    out_xlsx = FIX_DIR / "efficacy-questionnaire.xlsx"
    theme_name = "厄贝沙坦氢氯噻嗪片用药体验与疗效反馈-患者调查问卷"
    lib = json.loads((SKILL_ROOT / "data" / "theme_library.json").read_text(encoding="utf-8"))
    theme = next(t for t in lib["themes"] if t["theme"] == theme_name)
    # Build full questionnaire matching theme question texts in source-number order
    questions = []
    for tq, opts_q in zip(theme["questions"], EFFICACY_QUESTIONS):
        questions.append({
            "source_number": tq["source_question_number"],
            "text": tq["question_text"],
            "total": opts_q["total"],
            "options": opts_q["options"],
        })
    _write_xlsx(out_xlsx, questions)

    qmeta = []
    for tq, raw in zip(theme["questions"], questions):
        qmeta.append({
            "ref": tq["question_ref"],
            "source_number": raw["source_number"],
            "analysis_title": tq["analysis_title"],
            "question_text": tq["question_text"],
            "options": raw["options"],
            "total": raw["total"],
        })
    content = _build_content(
        theme=theme_name,
        product=theme["product"],
        brand=theme["brand"],
        region="江苏省苏州市",
        survey_period="2026年06月01日-06月30日",
        valid_count=1500,
        questions_with_meta=qmeta,
        is_synthetic=True,
    )
    (FIX_DIR / "efficacy-content.json").write_text(
        json.dumps(content, ensure_ascii=False, indent=2), encoding="utf-8"
    )


# ---------------------------------------------------------------------------
# Helper to produce report_content.json from a REAL questionnaire (xlsx) + theme.
# Used by the regression suite to drive real-data E2E without hand-writing JSON.
# ---------------------------------------------------------------------------
def build_content_for_real(
    questionnaire_xlsx: Path,
    theme_name: str,
    *,
    region: str,
    survey_period: str,
    valid_count: int,
    output_json: Path,
):
    import sys as _sys
    _sys.path.insert(0, str(SKILL_ROOT / "scripts"))
    from parse_questionnaire import parse_sheet
    from question_binding import bind

    lib = json.loads((SKILL_ROOT / "data" / "theme_library.json").read_text(encoding="utf-8"))
    theme = next(t for t in lib["themes"] if t["theme"] == theme_name)
    quest = parse_sheet(Path(questionnaire_xlsx))
    binding = bind(theme, quest)
    if not binding["passed"]:
        raise RuntimeError(f"binding failed for {questionnaire_xlsx}: {binding['errors']}")
    qmeta = []
    for b in binding["bindings"]:
        qmeta.append({
            "ref": b["theme_ref"],
            "source_number": b["theme_source_number"],
            "analysis_title": b["analysis_title"],
            "question_text": b["theme_question_text"],
            "options": b["options"],
            "total": b["total"],
        })
    content = _build_content(
        theme=theme_name,
        product=theme["product"],
        brand=theme["brand"],
        region=region,
        survey_period=survey_period,
        valid_count=valid_count,
        questions_with_meta=qmeta,
        is_synthetic=False,
    )
    output_json.parent.mkdir(parents=True, exist_ok=True)
    output_json.write_text(json.dumps(content, ensure_ascii=False, indent=2), encoding="utf-8")
    return output_json


def build_real_fixtures():
    """Generate content JSONs that match the real questionnaires committed to
    tests/fixtures/real/."""
    real_dir = FIX_DIR / "real"
    real_dir.mkdir(exist_ok=True)
    build_content_for_real(
        real_dir / "adherence-chongqing.xlsx",
        "厄贝沙坦氢氯噻嗪片依从性与用药习惯的调研问卷-患者",
        region="重庆市",
        survey_period="2026年07月01日-07月31日",
        valid_count=941,
        output_json=real_dir / "adherence-chongqing-content.json",
    )
    build_content_for_real(
        real_dir / "efficacy-zhejiang.xlsx",
        "厄贝沙坦氢氯噻嗪片用药体验与疗效反馈-患者调查问卷",
        region="浙江省",
        survey_period="2026年07月01日-07月31日",
        valid_count=1445,
        output_json=real_dir / "efficacy-zhejiang-content.json",
    )


def main():
    build_master_fixture()
    build_adherence_fixture()
    build_efficacy_fixture()
    try:
        build_real_fixtures()
    except FileNotFoundError as exc:
        print(f"[WARN] real fixtures not built: {exc}")
    print(f"[OK] fixtures written under {FIX_DIR}")
    for p in sorted(FIX_DIR.iterdir()):
        print(f"  - {p.name}")


if __name__ == "__main__":
    main()
