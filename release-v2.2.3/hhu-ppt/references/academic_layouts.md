# 河海学术旧版字段

新稿使用 [核查表正文版式](checklist_layouts.md) 的 `standard`。下文供兼容已有的 `academic` 输入。选任一套 `t1`–`t6`，正文都会采用核查表的同一套格式。

## 字阶和留白

- 主标题 26 pt 加粗，栏目小标题和正文 14 pt，正文行距 1.5 倍。长标题可占两行，正文区域随之下移。
- 副标题写章节、对象、年份或统计范围。页脚可放简称，正文默认无页码。
- 主题强调色、标题条和校徽校名组合随所选配色。
- 结果页通常让证据图占主要区域，解释与少量关键值放在旁边。一页若可以只用一幅图讲清，省去 `callouts` 和 `note`，图表会占据整行宽度。附录承载完整数据。

## 页面类型

同一幻灯片的 `academic` 与 `page`、`role`、`layout` 三种旧入口互斥。四种正文均接受 `title`、可选 `subtitle` 和 `footer`。每页根据证据形态选择一种。

| `kind` | 适用内容 | 专用字段 |
|---|---|---|
| `method` | 流程、采样设计、实验设置 | `steps` 写 2–4 条 `title` 与 `body`，可加 `figure` 并将步骤置于左侧，可写 `note` 标明统计口径 |
| `result` | 趋势、主结果或一幅关键证据图 | `evidence` 和 `figure` 二选一，可设 `evidence_title`，可填至多 3 个 `callouts`（`value` 和 `label`）与 `note` |
| `comparison` | 两组记录、条件、站点或材料对照 | `columns` 填两项 `title` 与 `body`，可同填 `value` 并用 `shared_unit` 指定共同单位，或同填 `figure` 在等大的图区对照，`note` 写口径 |
| `appendix` | 完整数据表或补充信息表 | `evidence` 使用 `type: "table"`，按核查表样式生成原生表格 |

`figure` 接受 `path`、可选 `caption` 和 `alt`。路径相对 JSON 文件所在目录。两幅原图使用完整显示，图内比例尺、色标和量纲需在原图里统一。对原生图表与表格，`evidence` 沿用 [数据对象](data_objects.md) 的字段，省略 `box_cm`。用 `highlight_category` 指出要标注的类别编号，图表单位仍由 `unit` 提供。比较多个数值时核对计量口径、时间范围和样本定义。

```json
{
  "academic": {
    "kind": "result",
    "title": "两组流量均在 6 月达到观测期峰值",
    "subtitle": "主要结果 · 5–7 月",
    "footer": "城市河网流量观测",
    "evidence_title": "逐月流量",
    "evidence": {
      "type": "line",
      "categories": ["5 月", "6 月", "7 月"],
      "series": [
        {"name": "实测", "values": [12.4, 15.6, 14.0]},
        {"name": "复测", "values": [12.1, 15.2, 13.9]}
      ],
      "unit": "流量（m³/s）",
      "highlight_category": 2,
      "direct_series_names": true,
      "source": "演示数据"
    },
    "callouts": [{"label": "6 月实测与复测差值", "value": "0.4 m³/s"}],
    "note": "两组流量均在 7 月回落。"
  }
}
```

## 设计审阅

1. 先看 `--qa-dir` 的整套缩略图和页型顺序。确认章节切换、密集证据页和较简洁的总结或对照页形成读得懂的节奏。同一组证据可以保持同构布局。
2. 单页放大确认第一眼看到的对象与大纲的视觉焦点一致。核对标题、小标题对齐，图注跟着图走，比较两边的标注与量纲一致。
3. 检查数据标注压线、图注换行和中英文混排行尾。若正文容量不足，先缩短文案、换版或拆页，再重新渲染。保留原始数据及可编辑的 PPTX 对象。
