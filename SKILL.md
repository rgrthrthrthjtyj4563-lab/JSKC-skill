---
name: jiangsu-kangcai-patient-report
description: 江苏康彩患者问卷分析Word报告生成器。把规范化问卷xlsx + 由调用方准备的 report_content.json 渲染为符合主模板视觉与结构的 .docx 报告。覆盖 7 个固定主题、82 条题目，全部以 `data/theme_library.json` 为权威映射。Skill 自包含、不调 LLM、不依赖外部模板路径。
---

# 江苏康彩患者问卷报告 Skill

## 何时使用

* 拿到一份符合契约的问卷 xlsx + 内容 JSON，要求生成可交付的 Word 报告
* 报告主题必须命中 `data/theme_library.json` 的 7 个固定主题之一
* 不要在主题外伪造维度、改题号、改选项、改人数百分比

## 一句话工作流

```
xlsx + report_content.json + --theme "<精确主题名>" → run_report_pipeline.py → report.docx
```

不需要联网，不调 LLM。AI 端的责任是**生成 `report_content.json`**；本 Skill 负责**解析、校验、渲染、最终验证**。

## 命令

主入口：

```bash
python3 scripts/run_report_pipeline.py \
  <questionnaire.xlsx> \
  <report_content.json> \
  --output-docx <output.docx> \
  [--theme "<theme>"] [--region "<region>"] [--brand "<brand>"] \
  [--survey-period "<YYYY-..>" ] [--valid-count <N>] [--service-provider "<provider>"] \
  [--run-dir <run_dir>]
```

CLI 参数 > `report_content.json` > `theme_library.json` 默认值。

## 主题与权威映射

* 唯一权威主题表：由 `scripts/build_theme_library_from_excel.py` 从客户 Excel 一次性生成
* 当前版本：**10 个主题、117 道题**，题目顺序按工作表行序
* 主题扩展：客户更新 Excel 后重跑生成脚本即可，**不需要改代码**

| 主题 | 品牌 | 通用名 | 题数 | 维度 |
|---|---|---|---|---|
| 厄贝沙坦氢氯噻嗪片产品满意度调研 （患者版） | 欣宝维乐 | 厄贝沙坦氢氯噻嗪片 | 12 | 6 |
| 厄贝沙坦氢氯噻嗪片-品牌知名度调研-患者 | 欣宝维乐 | 厄贝沙坦氢氯噻嗪片 | 11 | 5 |
| 厄贝沙坦氢氯噻嗪片-价格敏感度调研-患者 | 欣宝维乐 | 厄贝沙坦氢氯噻嗪片 | 10 | 5 |
| 厄贝沙坦氢氯噻嗪片依从性与用药习惯的调研问卷-患者 | 欣宝维乐 | 厄贝沙坦氢氯噻嗪片 | 10 | 4 |
| 厄贝沙坦氢氯噻嗪片用药体验与疗效反馈-患者调查问卷 | 欣宝维乐 | 厄贝沙坦氢氯噻嗪片 | 14 | 6 |
| 厄贝沙坦氢氯噻嗪片对特定疾病领域的调研（原发性高血压）-患者 | 欣宝维乐 | 厄贝沙坦氢氯噻嗪片 | 11 | 6 |
| 厄贝沙坦氢氯噻嗪片-疾病认知水平-患者 | 欣宝维乐 | 厄贝沙坦氢氯噻嗪片 | 12 | 4 |
| 补中益气口服液产品满意度调研-患者 | 延诺林 | 补中益气口服液 | 13 | 6 |
| 补中益气口服液的用药体验与疗效反馈调研问卷-患者 | 延诺林 | 补中益气口服液 | 12 | 5 |
| 补中益气口服液的价格敏感度调研-患者 | 延诺林 | 补中益气口服液 | 12 | 5 |

匹配规则：

1. 去除空格、零宽字符、连续空格
2. **必须精确匹配规范化后的主题名**
3. 失败时列出最多 5 个相近主题；**禁止模糊自动选择**

## 报告章节结构

```
封面（带文本框，仅替换占位符；日期格式 YYYY.MM.DD-MM.DD）
报告概述
调研基本信息
  调研范围
  调研对象
  样本规模
  调研时间（仅年月，如 2026年5月）
  调研进程
样本统计与关键分析
  （一）<维度>
      维度概述段（来自主题库，固定文案）
      1.<分析标题>（题N）
      引言 / 四列表格 / 3-4 段分析（仅百分比，禁止人数引用）
总结
  （一）总体评价 — 核心优势 / 存在不足
  （二）针对性建议
  （三）未来展望
```

报告中**禁止出现**：目录、图表、嵌入对象、重点问题分析、附件、结算表、免责申明。

## 2026-07 P0 整改（客户反馈驱动）

| # | 问题 | 修复 | 位置 |
|---|---|---|---|
| 1 | 封面日期格式 | 封面显示 `YYYY.MM.DD-MM.DD` 数据周期 | `build_payload._format_cover_period()` |
| 2 | 调研信息排版 | 每字段独立一行，调研时间仅年月 `YYYY年M月` | `render_from_template:survey_info` |
| 3 | 表格分类列 | 第一列表头/标签来自主题库 `category_header` / `category_labels`；评价标准去 `A./B./C./D.` 前缀 | `build_payload:rows` |
| 4 | 分析段深度 | insights 禁止引用人数（`NNN人/NNN位/NNN名`），仅保留百分比 | `preflight_content:P0-4` |
| 5 | 维度概述 | 从主模板提取固定文案写入 `theme_library.dimensions[].intro` | `build_payload:dimensions` |
| 6 | 总结建议 | 内容质量由 AI 负责（契约层约束），模板一致性由结构保证 | `content-contract` |

## 内容契约（关键长度规则）

| 字段 | 规则 |
|---|---|
| `overview` | 120-220 字，必须含 region/valid_count |
| `background` | 恰好 2 段，每段 120-240 字 |
| `objectives` | 3-5 条，每条 30-100 字 |
| 每题 `intro` | 50-120 字 |
| 每题 `category_labels` | 数量 = 选项数，每项 2-12 字、不重复 |
| 每题 `insights` | 3-4 段，每段 60-160 字，**≥2 段含真实数据或概括量化词** |
| `summary.overall` | 100-220 字 |
| `summary.strengths` | 3-5 项 |
| `summary.gaps` | 2-4 项 |
| `summary.recommendations` | 3-5 组，每组 1-3 条 actions |
| `summary.outlook` | 3-4 项 |

详细 schema 见 [`references/payload-schema.md`](references/payload-schema.md) 与 [`references/content-contract.md`](references/content-contract.md)。

## 数据真实性与绑定

**题目绑定（B-fix-2 修复）**：渲染前所有数据通过 `scripts/question_binding.py` 按
`theme.source_question_number` 与问卷的 `number` 字段绑定，**不**按 `question_ref`
位置匹配。该规则保证：

* 主题对题目重排（例如依从性 `1,3,5,9,2,4,6,7,8,10`）时仍能正确取数；
* 题干不匹配时 `bind()` 直接报错，不允许 fuzzy 兜底（调整 2）；
* 仅 `exact` 与 `normalized`（NFKC + 零宽剥离 + 中英文标点等价）算法被认可。

**百分比解析（B-fix-1 修复）**：`parse_questionnaire._to_pct` 区分字符串与数值：

| 输入 | 输出 | 说明 |
|---|---|---|
| `"1%"` (str) | `"1.00%"` | 字符串保留原值，不再 ×100 |
| `"35.99%"` (str) | `"35.99%"` | |
| `0.3599` (num, `number_format="0.00%"`) | `"35.99%"` | Excel 百分数单元格 |
| `35.0` (num, `General`) | `"35.00%"` | 数值 >1 直接当百分数 |
| `150%` | `"150.00%"` | **不静默截断**，留给 Preflight 报错（调整 4） |

**Preflight 校验链（B-fix-3 修复）**：

1. 元数据完整性
2. `question_binding.bind()` — 失败即拒，不再下渗
3. 单题数值自洽：`pct ≈ count/total*100 (±1pp)`、`pct ∈ [0,100]`
4. 单题合计：
   * `question_type="single"` → `sum(pct)≈100 ±1.5%` + `sum(count)≈total ±1`
   * `question_type="multiple"` → 跳过合计校验
   * `question_type=null` → 输出 warning，不阻断（调整 1）
5. 引用数字 / 选项标签 / 文案长度 / 合规表达

**最终验证（B-fix-5 修复）**：`scripts/final_validate_docx.py` 接收 `payload` 参数，
按 body 顺序逐题核对：

* 维度标题 = `dimension_id + dimension_name`
* 题目标题 = `display_number.analysis_title`
* 表格列数 = 4，表头 = payload.table_header
* 数据行字符串 ↔ payload.rows[i] 完全相等（含 count、pct）
* 分析段落 = payload.insights[*]

数据被篡改时 `passed=false`，docx 删除（CLI `--delete-on-fail`）。

## 合规表达

明令禁止的表达：

> 充分证明疗效、疗效稳定可靠、安全性极高、符合临床指南、无风险、强效降压、打造标杆性药品、彻底治愈、100%有效、零副作用

统一改写为：

> 本次样本结果显示…… / 受访患者反馈表明…… / 在本次调研范围内…… / 该分布提示后续患者支持可关注……

完整合规规则见 [`references/compliance-rules.md`](references/compliance-rules.md)。

## 文件结构

```text
江苏康彩-skill/
├── SKILL.md                          # 本文件
├── MANIFEST.sha256                   # skill 内文件指纹
├── agents/openai.yaml                # 入口元数据
├── assets/
│   ├── source/master-reference.docx  # 主模板原档（只读）
│   └── templates/
│       ├── kangcai-report-template.docx
│       └── manifest.json
├── data/theme_library.json           # 主题/维度/题目权威映射
├── references/
│   ├── content-contract.md
│   ├── payload-schema.md
│   ├── template-contract.md
│   └── compliance-rules.md
├── scripts/                          # 流水线（详见 references/template-contract.md）
└── tests/                            # 单测 + 3 套夹具
```

## 运行产物

每次运行生成：

```text
tmp/runs/<timestamp>-<theme-slug>/
├── questionnaire.json
├── theme_config.json
├── content_preflight.json
├── report_payload.json
├── template_preflight.json
├── final_validation.json
├── run_manifest.json
└── report.docx
```

最终验证失败时 `report.docx` 会被删除，诊断 JSON 保留。

## 验证 Skill 本身

```bash
python3 /Users/lee/.codex/skills/.system/skill-creator/scripts/quick_validate.py \
  '/Users/lee/Developer/CompanyProjects/贝医项目/爱诺模版测试集合/爱诺skill合集/江苏康彩-skill'
```

## 测试

```bash
cd 江苏康彩-skill
python3 -m unittest discover -s tests -v
```

## 维护说明

* **主题表变动**：更新客户 Excel `【江苏康彩模板】固定主题-维度-分析表.xlsx`，然后：
  ```bash
  python3 scripts/build_theme_library_from_excel.py \
    "【江苏康彩模板】固定主题-维度-分析表.xlsx" \
    --output data/theme_library.json \
    --old-lib data/theme_library.json
  ```
  此命令自动迁移已有 `category_header/category_labels`。重跑 `MANIFEST.sha256` 更新。
* **主模板换版**：用新主模板覆盖 `assets/source/master-reference.docx`，重跑 `scripts/build_template_from_master.py`，重生成 `assets/templates/manifest.json`
* **内容契约变动**：同步更新 `scripts/preflight_content.py` + `references/content-contract.md` + `tests/`，再跑单测
