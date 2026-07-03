# 模板对象化契约 (A2 局部对象重建)

## 设计原则

* 主模板 `assets/source/master-reference.docx` **只读**，永不修改
* 派生模板 `assets/templates/kangcai-report-template.docx` 由 `scripts/build_template_from_master.py` 一次性生成
* 保留：封面（含文本框、图标、背景）、两个 `w:sectPr`、所有固定章节标题、字体、段落样式、表格样式
* 替换：动态分析区与总结正文，被替换处插入文本锚点
* 末尾"原型库"：将原模板里典型的维度标题/题目标题/题目引言/四列表格/分析段/优势项/不足项/建议项/展望项**深拷贝**一份贴到 `w:sectPr` 之前，作为渲染时克隆的样式源

## 锚点清单

| 锚点 | 替换为 |
|---|---|
| `{{cover.theme_short}}` | 主题短名（封面文本框） |
| `{{cover.region}}`      | 地区 |
| `{{cover.period}}`      | 调研时间 |
| `{{cover.service_provider}}` | 服务商 |
| `{{cover.product}}`     | 通用名 |
| `{{block.overview}}`    | 报告概述正文 |
| `{{block.background}}`  | 背景与目的 2 段 |
| `{{repeat.objectives}}` | 核心目的 3-5 条 |
| `{{block.survey_info}}` | 调研基本信息 3 行 |
| `{{repeat.dimensions}}` | 维度→题目→表格→分析段 重复区 |
| `{{block.overall}}`     | 总体评价正文 |
| `{{repeat.strengths}}`  | 核心优势项 |
| `{{repeat.gaps}}`       | 存在不足项 |
| `{{repeat.recommendations}}` | 针对性建议项 |
| `{{repeat.outlook}}`    | 未来展望项 |

## 原型块

```
<!--PROTOTYPES:BEGIN-->
<!--PROTO:dimension_heading-->  <p>（一）<dim_name></p>  <!--/PROTO:dimension_heading-->
<!--PROTO:dimension_intro-->    <p>...</p>             <!--/PROTO:dimension_intro-->
<!--PROTO:question_heading-->   <p>1.<analysis_title></p> <!--/PROTO:question_heading-->
<!--PROTO:question_intro-->     <p>...</p>             <!--/PROTO:question_intro-->
<!--PROTO:question_table-->     <tbl>4列、首行表头、首行后是数据行原型</tbl> <!--/PROTO:question_table-->
<!--PROTO:analysis_paragraph--> <p>...</p>             <!--/PROTO:analysis_paragraph-->
<!--PROTO:strength_item-->      <p>title:</p><p>body</p> <!--/PROTO:strength_item-->
<!--PROTO:gap_item-->           <p>title:</p><p>body</p> <!--/PROTO:gap_item-->
<!--PROTO:recommendation_item-->  <p>N.title</p><p>actions</p>  <!--/PROTO:recommendation_item-->
<!--PROTO:outlook_item-->       <p>N.title</p><p>body</p> <!--/PROTO:outlook_item-->
<!--PROTOTYPES:END-->
```

## 渲染顺序（`render_from_template.py`）

1. 加载模板
2. 走遍 `body`，深拷贝原型块到内存字典，从 `body` 中删除整段原型库（不再出现在最终 docx 中）
3. 替换封面所有 `{{cover.*}}` 占位符
4. 依次定位每个 `{{block.*}} / {{repeat.*}}` 锚点段，在锚点位置 `addprevious` 插入克隆好的对象，再删除锚点段
5. `dimensions` 锚点处依主题库顺序循环克隆维度标题、题目标题、引言、表格、分析段
6. `summary.strengths/gaps/recommendations/outlook` 在对应锚点处循环克隆
7. 保存 docx

## 模板 SHA-256 链

`assets/templates/manifest.json` 记录 `template_sha256` 与 `master_reference_sha256`。每次重建模板都会重写 manifest；运行时 `template_preflight.py` 重新计算并对比，不一致即报错。

## 渲染失败的可能位置

| 现象 | 检查 |
|---|---|
| `prototypes missing: [...]` | 模板被手改、原型 envelope 损坏 |
| `anchor missing in template: {{...}}` | 模板未重生成或被手改 |
| 渲染后 docx 里残留 `{{...}}` | 渲染器未匹配某锚点，跑 `final_validate_docx.py` 复核 |
| 渲染后字体变了 | 原型段落的 `rPr` 被替换，检查 `_set_paragraph_text` 是否保留首个 run 的 `rPr` |
