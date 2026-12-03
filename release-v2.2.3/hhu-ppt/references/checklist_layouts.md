# 河海汇报母版排版标准

依据《PPT格式Skill核心要素核查表》的“建议格式标准”列。学术正文以核查表对应的汇报原稿为主要构图参考，六套配色共用字体层级、字号、行距与表格样式。强调色、栏目色、页眉细线和河海校名组合按所选主题配色处理。封面、目录、章页和致谢可用该套原生样板。显式选用 `reference` 时沿用原稿的整套视觉母版，随附模板已清除项目文字、数据和非模板图片。

| 项目 | 格式 |
|---|---|
| 画幅与品牌 | 16:9 横向，按母版使用原始尺寸。正文右上放河海校徽校名组合，默认无页码。`reference` 另用原稿的校园背景、蓝色页眉装饰及蓝红波浪。 |
| 正文页大标题 | 延续原稿左上角位置，Franklin Gothic Medium，26 pt，加粗，左对齐。颜色随主题，`reference` 用 `#005BBB`。 |
| 栏目小标题 | 思源宋体 CN Heavy，14 pt，加粗，左对齐。以 Wingdings 方框与标题对齐，使用统一的间距。浅底用深色，主题色标题条使用白字。 |
| 正文 | 中文宋体，英文与数字 Times New Roman。14 pt、左对齐、1.5 倍行距。黑色或近黑正文，少量重点可加粗或用 `#C00000`。说明底板采用所选主题的浅色。 |
| 表格 | 原生可编辑表格，主题色表头、白色表体、浅色细横线。表体 14 pt，表头按内容设置，按换行调整行高和列宽。 |
| 原图与图表 | 依原比例完整放图，图内文字随原图保留。已有图表优先保留，允许调整蓝色系外观。 |

## 正文版式

按页所含信息选版型。不要把原稿的项目名称、栏目个数和页码套到新内容上。

| `standard.kind` | 适用内容与专用字段 |
|---|---|
| `columns` | 双栏说明。用 `columns` 填两项 `title`、`body`。蓝色标题条与浅色正文底板对齐。用 `left_share` 调整左栏宽度。 |
| `text_figure` | 左文右图。用 `heading`、`body` 写要点，用 `figure` 填原图。可填 `summary` 生成同位置的红字总结条。可用 `left_share` 调节图文比例。 |
| `framework` | 研究框架。用 `overview` 说明对象。用 `modules` 填 2–5 项 `title`、`body` 和 `deliverable`。用 `stages` 填 2–6 个有序阶段。模块等宽，以编号和箭头衔接。 |
| `outcomes` | 成果与转化路径。用 `outcomes` 填 2–4 项 `title`、`body` 和可选 `tags` 数组，用 `bridge` 写转化说明，用 `steps` 填 2–5 项 `title` 和可选 `body`。 |
| `schedule` | 计划与调研安排。用 `table` 写阶段、时间、研究任务与调研安排、阶段性成果。表格近全宽，四列时默认任务列最宽。 |
| `team` | 前期基础与团队。用 `groups` 填若干 `title`、`body`，右侧用 `table` 填团队成员。用 `left_share` 调整文字和表格宽度。 |
| `evidence` | 证据页。用 `evidence` 填图表或表格，或用 `figure` 填原图。可选 `note`。 |
| `text` | 单栏分组说明。用 `groups` 填若干 `title`、`body`。 |
| `method` | 方法流程。用 `steps` 填 2–4 项 `title` 与可选 `body`，可配 `figure` 和 `note`。 |
| `comparison` | 双栏对照。用 `columns` 填两项 `title` 与可选 `body`，可两栏都填 `value` 或都填 `figure`，可补 `shared_unit` 与 `note`。 |

`standard.title` 必填，`standard.subtitle` 可选。各版型中的 `body` 接受字符串或段落数组。段落原意和顺序需保留，密集页可用几何分组或拆页。可调栏宽的页面支持 `left_share` 为 0.25 至 0.72。

`figure` 支持 `path`、`caption`、`alt`，路径相对输入 JSON。用 [数据对象](data_objects.md) 填写 `table` 或 `evidence`，省略 `box_cm`。表格可加 `column_widths` 正数比例数组和 `header_size`（12–16 pt，默认 14）。四列表格的默认比例为 19/14/43/24。其他表格默认等宽，按最长文字和实际换行修订。

## 构建入口

学术稿填 `"style": "academic"`，再填已选的 `template`。正文用 `standard`，在大纲中标出方法、证据和来源。`t1`–`t6` 的封面等原生页字段按 [样板页字段](page_fields.md) 填写。旧稿的 `academic` 字段仍可读入，方法、对照、结果和附录页采用本套字阶和配色。

整套使用核查表原稿时选 `reference`。用 `role: "cover"` 填 `fields.title` 及可选的 `subtitle`、`info`、`presenter`，用 `role: "closing"` 填可选的 `fields.title`、`presenter`。学术重排正文与 `reference` 页可用 `notes` 保存文字备注，格式为字符串或段落数组。已有 PPTX 的复杂图表、对象和备注优先用原生对象编辑与保留，按 [构建入口](input_format.md) 重排时核对内容能否完整迁移。

```json
{
  "style": "academic",
  "template": "t2",
  "slides": [
    {"role": "cover", "fields": {"title": "河网监测与调研计划", "subtitle": "课题汇报"}},
    {"standard": {"kind": "columns", "title": "项目背景与研究问题", "columns": [
      {"title": "项目背景", "body": ["现有记录按站点分别归档。"]},
      {"title": "研究问题", "body": ["如何在统一口径下比较各站流量？"]}
    ]}},
    {"role": "closing", "fields": {"message": "敬请指导！"}}
  ]
}
```

## 交付前核查

先核对 16:9 画幅、母版、封面和结束页、默认页码状态，再逐页核对标题层级、中英文字体、对齐、字号、行距、裁切和重叠。核查同级卡片、箭头、总结条和表格表头的可读性。确认原文、数字、图表含义和备注完整，另存输出。长内容优先放宽栏宽、减少装饰或拆页。清单中的字体按中、英文字体属性保存。若渲染环境缺字库或发生字体替换，记录显示限制并在可用的 Office 环境复核。
