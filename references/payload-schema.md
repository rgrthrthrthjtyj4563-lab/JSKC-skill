# `report_payload.json` 渲染负载

`build_payload.py` 的输出，是渲染器（`render_from_template.py`）的唯一输入数据源。

## 顶层结构

```jsonc
{
  "meta":   { ... },           // 与 report_content.meta 同
  "cover":  {                  // 封面文本框替换
    "theme_short":     "...",
    "region":          "...",
    "period":          "...",  // = meta.survey_period
    "service_provider":"...",
    "product":         "...",
    "brand":           "..."
  },
  "overview":   "string",
  "background": ["..","..",],
  "objectives": ["..", ...],
  "survey_info": {
    "region": "...",
    "product": "...",
    "brand": "...",
    "valid_count": 1859,
    "survey_period": "...",
    "process": "明确主题目标→……"
  },
  "dimensions": [
    {
      "dimension_id":   "（一）",
      "dimension_name": "疗效表现分析",
      "intro":          "",     // 维度级引言（默认空）
      "questions": [
        {
          "ref":             "q01",
          "display_number":  1,
          "source_number":   1,
          "analysis_title":  "药品起效速度（题目1）",
          "question_text":   "您对……？",
          "intro":           "...",
          "table_header":    ["分类", "评价标准", "患者人数", "占比"],
          "rows": [
            {
              "category": "较快",   // 来自 content.category_labels[i]
              "criteria": "短时间内就能感受到血压下降",  // 来自问卷 option.text
              "count":    669,
              "pct":      "35.99%"
            }
          ],
          "insights": ["...", "...", "..."]
        }
      ]
    }
  ],
  "summary": {
    "overall": "...",
    "strengths":       [{"title":"...", "body":"..."}],
    "gaps":            [{"title":"...", "body":"..."}],
    "recommendations": [{"title":"...", "actions":["..."]}],
    "outlook":         [{"title":"...", "body":"..."}]
  },
  "theme": {
    "theme":           "...",
    "brand":           "...",
    "product":         "...",
    "dimension_count": 6,
    "question_count":  12
  }
}
```

## 注意

* `display_number` 决定报告内的连续编号（"1.<analysis_title>"），即使主题表里 source_number 跳跃（满意度主题 q03 的 source_number 是 11）也按 display_number 渲染
* `rows[*].count / pct` 来自问卷 xlsx 解析后的 `option.count / option.pct`，**不允许编辑**
* `rows[*].category` 优先来自 `theme_library.questions[].category_labels`（P1），主题库缺失时才 fallback 到 `report_content.question_analysis[ref].category_labels`
* `rows[*].criteria` 来自 `option.text`，经 `_clean_criteria()` 剥离 `A./B./C./D.` 前缀（P0-3）
* `table_header[0]` 优先来自 `theme_library.questions[].category_header`（P1），主题库缺失时默认 `"分类"`
