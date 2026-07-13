# `report_content.json` 内容契约

调用方（AI Agent 或人工编辑器）准备的输入。本文件不允许包含题号、题干、维度、选项、人数、百分比等结构性数据；这些都来自 `theme_library.json` 与问卷 xlsx。AI 只负责**解释性文案**。

## 优先级：主题库 > AI 输入

以下字段在渲染时**优先使用 `data/theme_library.json`**，AI 提供的值仅作 fallback：

| 字段 | 主题库路径 | AI fallback（已降级） |
|---|---|---|
| 维度概述 | `dimensions[].intro`（来自 Excel `维度描述`） | 无（固定由主题库驱动，P0-5） |
| 表格第一列表头 | `questions[].category_header` | 通用 `"分类"`（主题库缺失时） |
| 表格第一列标签 | `questions[].category_labels` | AI 提供的 `category_labels`（仅主题库缺失时 fallback，并输出 warning） |

**P2 迁移计划**：`category_labels` 当前允许存在于 `report_content.json` 中作为兼容字段，但不再作为有效输入。后续版本将移除该字段。

**主题库生成**：`data/theme_library.json` 由 `scripts/build_theme_library_from_excel.py` 从客户 Excel 一次性生成。客户新增主题/维度/题目时，更新 Excel 后重跑脚本即可。

## 顶层 schema

```jsonc
{
  "meta": {                       // 元数据
    "theme":            "string", // 必须精确等于 theme_library.json 中的主题名
    "product":          "string", // 通用名（厄贝沙坦氢氯噻嗪片 / 补中益气口服液）
    "brand":            "string", // 品牌（欣宝维乐 / 延诺林），可从主题库自动填
    "region":           "string", // 地区，如 "上海市"
    "survey_period":    "string", // 调研时间，如 "2026年04月01日-04月30日"
    "valid_count":      1859,     // 有效样本量（正整数）
    "service_provider": "江苏康彩生物科技有限公司"
  },
  "overview":            "string",   // 120-220 字，必须含 region 与 valid_count 字符串
  "background":          ["..","..",], // 恰好 2 段，每段 120-240 字
  "objectives":          ["..","..","..",], // 3-5 条，每条 30-100 字
  "question_analysis": {
    "q01": {                      // 与主题库 question_ref 完全一致；不能多不能少
      "intro":           "string",         // 50-120 字
      "category_labels": ["..","..","..","..",], // 等于选项数，每项 2-12 字，不重复
      "insights":        ["..","..","..",]       // 3-4 段，每段 60-160 字，≥2 段含数据/量化词
    }
  },
  "summary": {
    "overall":           "string", // 100-220 字
    "strengths": [                 // 3-5 项
      {"title":"...", "body":"..."}
    ],
    "gaps": [                      // 2-4 项
      {"title":"...", "body":"..."}
    ],
    "recommendations": [           // 3-5 组
      {"title":"...", "actions":["...","..."]} // 每组 1-3 条
    ],
    "outlook": [                   // 3-4 项
      {"title":"...", "body":"..."}
    ]
  }
}
```

## 数据真实性

`question_analysis[ref].insights[*]` 中的数字必须满足：

| 类别 | 规则 |
|---|---|
| 百分比 `xx.xx%` | 必须等于某选项 pct 或选项 pct 的子集合合计（±0.11%） |
| ~~人数 `NNN人` / `NNN位` / `NNN名`~~ | **P0-4 起禁止在 insights 中引用！** 客户要求只显示占比，不显示样本量数据。preflight 直接报错。 |
| 概括量化词 | "近七成、超过六成、约半数、过半、多数、少数" 等被白名单接受 |

例外：

* 0% 自动忽略
* 总样本量（`valid_count`）出现在任何位置都不会触发"虚假人数"判定

## 题目绑定（B-fix-2 起强制）

`question_analysis` 的键名是**主题库展示编号**（`q01`、`q02`...），不是问卷原始题号。
渲染前 `scripts/question_binding.py` 用 `theme.source_question_number` 在问卷中查找匹配题目：

* 找不到匹配题号 → 拒绝
* 题干不匹配（仅允许 `exact` 或 `normalized` 模式 — NFKC + 零宽剥离 + 中英文标点等价）→ 拒绝
* fuzzy 模糊匹配**仅用于错误提示中给出候选**，不会放行（调整 2）

例：主题"依从性"在主题库的题目顺序是 `source_number = 1,3,5,9,2,4,6,7,8,10`。
报告中第 2 题（`q02`）= 原题 3，对应表格人数/百分比必须取问卷题 3 的数据。

## 单题数值自洽（B-fix-3 起强制）

* 每个选项 `pct ≈ count / total × 100`（容差 ±1%）
* 每个 `pct ∈ [0, 100]`
* `question_type` 配置时：
  * `single` → `sum(pct) ≈ 100 ±1.5%` 且 `sum(count) ≈ total ±1`
  * `multiple` → 跳过合计校验
  * 未配置（`null`）→ 写入 warnings 字段但不阻断（调整 1）

## 合规表达

禁用词（preflight 直接挂）：

> 充分证明疗效、疗效稳定可靠、安全性极高、符合临床指南、无风险、强效降压、打造标杆性药品、彻底治愈、100%有效、零副作用

推荐句式：

> 本次样本结果显示…… / 受访患者反馈表明…… / 在本次调研范围内…… / 该分布提示后续患者支持可关注……

## 错误格式

preflight 失败时写 `content_preflight.json`，每条错误格式：

```
位置：实际值；期望值；修改方法
```

例：

```
question_analysis.q01.category_labels：len=3；数量必须等于选项数 4；调整分类标签数量
```
