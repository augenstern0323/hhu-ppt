# 构建 JSON

输入为 UTF-8 JSON。整套稿件使用一个 `template`。河海学术新稿填写已选定的 `t1`–`t6`，各配色使用同一套 [核查表正文版式](checklist_layouts.md)。用户指定核查表对应的原稿母版时填写 `reference`。该母版的封面和结束页字段见核查表版式说明。

顶层 `style` 按用户选定的风格填写。

| 值 | 幻灯片用法 |
| --- | --- |
| `academic` | 新稿用 `standard` 生成正文。旧 `academic` 页的字段仍可读入，按核查表样式渲染。`t1`–`t6` 可穿插原生样板页 |
| `minimal` | `academic` 页使用 [河海极简](minimal_style.md)，可穿插样板页 |
| `template` | `t1`–`t6` 用 `page`、`role` 或 `layout` 填原生页。`reference` 使用对应原稿的封面、结束页和核查表正文 |

构建脚本兼容省略 `style` 的旧 JSON，按 `academic` 处理。脚本在学术或原模板的 JSON 未指定 `template` 时会使用 `reference`，日常出稿时填入用户选定的编号。

```json
{
  "template": "t1",
  "min_scale": 0.72,
  "slides": [
    {
      "page": 1,
      "shapes": {
        "15": "流域水资源治理",
        "18": "阶段研究汇报",
        "8": {"replace": {"XXX": "李明", "XXXX.XX.XX": "2026.11.30"}}
      }
    },
    {
      "page": 4,
      "shapes": {
        "2": "研究方法与数据",
        "45": "研究范围",
        "46": "确定纳入分析的站点。\n统一各站点的时间口径。",
        "8": "数据来源",
        "9": "查对水文站与公开公报。",
        "10": null,
        "11": null
      },
      "icons": [
        {"id": "palette-01-blue", "x_cm": 29, "y_cm": 3, "width_cm": 1.2}
      ]
    },
    {
      "layout": "M1L02",
      "placeholders": {"0": "结论与展望", "1": ["梳理不同站点的季节差异", "复核异常年份的观测值"]}
    },
    {"page": 10}
  ]
}
```

## 选页和填文字

- `slides` 按输出顺序排列，可以跳过、重排或重复源页。
- `page` 是所选模板内从 1 开始的样板页号。`shapes` 的键为该源页的 `shape_id`，适用于组内文本框。源页上的实际占位符可用 `placeholders` 填写，这批样板页实际使用普通文本框。
- `layout` 使用 [主题与版式指南](style_guide.md) 中的 ID。填写标题、副题、正文或内容类文字占位符时，`placeholders` 的数字键取原生 `idx`，以字符串表示。`M1L09` 的图片槽以及日期、页脚和页码槽由 PowerPoint 编辑。用 `icons` 按坐标插图。
- 文本值可以是字符串、`null`、段落数组，或 `{"replace":{"源文片段":"替换内容"}}`。字符串可写 `\n` 换行，原框含多个段落时按源段落顺序套用格式；数组中每项对应一个段落，项内的换行用软换行。整框 `null`、空字符串或空数组清空文字，数组中的 `null` 保留该段原文并应用样例文本清理。多余段落沿用最后一段的格式。
- `replace` 保留原文其余内容和各文本段的格式，适合替换同一框内的汇报人、日期或混排标题。匹配时优先使用较长的原文片段；每个片段须在该框中实际出现。替换后核对和背景胶囊、装饰线的对齐。
- 默认清空可识别的样例提示，目录名称、章节编号、固定感谢文字和原有图形随样板保留。逐页设置 `"keep_sample_text": true` 可保留样例。少于样板容量时，可用 `null` 清除多余编号或文字，再检查相关装饰。
- 文本框启用自动换行与 DrawingML 自动缩放。`min_scale` 默认 `0.72`，可在 `0.5`–`1` 之间调整估算用的缩放下限。源框明确字号时，脚本按比例估算高度，空间不足会在终端提示。实际字宽、字体替换、竖排和继承字号以打开后的视觉结果为准。
- 复制页沿用母版、版式、背景、裁剪、组图和页内对象。生成稿移除样板中的示例备注。样页中可能有校园照片和通用装饰，若要另选源页或在 PowerPoint 中替换，在大纲中说明。

## 按尺寸插图

- 一个 `icons` 项填写图标 `id`、左上角 `x_cm` 和 `y_cm`，并至少填写 `width_cm` 或 `height_cm`。长度单位均为厘米，原点在画布左上角。
- 只给一个尺寸时按原图比例计算另一边。两边都给出时，默认 `fit: "contain"`，按比例放进目标框并居中；`fit: "stretch"` 指定拉伸。成像范围须在页面内。
- 一个 ID 同时具有 SVG 和 PNG 时，两份原媒体一同嵌入，允许新版 Office 使用 SVG、兼容环境使用 PNG。图标尾部追加到页内对象层，避开标题、正文和原有图形。
- `t1`–`t5`、`icons` 约为 32.006 × 18.000 cm，`t6` 为 33.867 × 19.050 cm。页面的精确 EMU 值见完整盘点。

## 用语义字段填页

```json
{
  "template": "t3",
  "sections": ["观测设计", {"title": "主要结果", "subtitle": "对照与复测"}],
  "slides": [
    {"role": "cover", "fields": {"title": "城市河网暴雨观测", "subtitle": "研究进展汇报", "presenter": "李明", "date": "2026.12.01"}},
    {"role": "agenda"},
    {"role": "section", "section": 2},
    {"page": 4, "fields": {"left_block": ["研究设计", "同一汛期独立复测"], "right_title": "站点和样本", "right_body": "对照两个观测站点的记录。"}},
    {"role": "closing"}
  ]
}
```

- `role` 可选 `cover`、`agenda`、`section` 或 `closing`，与 `page`、`layout` 三选一。用 `fields` 给普通样板页按名字填文字，各页字段见 [语义字段映射](semantic_slots.json) 中的 `fields`。带 `_block` 的字段通常合用一个文本框，数组第一项填小标题，后续项填正文。
- 封面接受 `title`、`subtitle`、`presenter` 和 `date`。自定义整行汇报信息请直接使用 `info`。模板 1 还有 `supplement`。致谢页可选 `message`，按源框的实际段落填。
- `sections` 可由字符串或 `title`、`subtitle` 对象组成。目录根据清单填编号和标题，并移除空条目的文字及单独装饰。模板 1 容纳 6 项，其余模板各容纳 4 项。需拆分时，对每个目录页设 `section_start`，按清单中的 1 起始编号延续，例如模板 3 用 `1` 和 `5`。
- 章页的 `section` 是清单中的 1 起始序号。它填入可用的章标题、副标题和编号。独立章页可用 `fields` 直接指定，字段名按模板映射。
- `shapes` 仍可用于未命名的文本框。脚本会拒绝用 `shapes` 和 `fields` 重复写同一个对象。原生 `layout` 继续使用 `placeholders`。

## 替换样板图

在实际样板页使用 `pictures`。键可为图片形状 ID，页面已有图片对应的 ID 见 [模板盘点](template_inventory.json) 的 `image_refs`。各模板第 4 页的常用图片别名见 [语义字段映射](semantic_slots.json) 的 `photos`。

```json
"pictures": {
  "left_image": {"path": "figures/stations.png", "fit": "contain", "alt": "两个观测站点的位置"},
  "right_image": {"path": "figures/site.jpg", "fit": "cover"}
}
```

- `path` 相对输入 JSON 文件所在目录，也支持绝对路径。可用 PNG、JPEG 及 Pillow 支持的静态位图格式。透明图、需转码的图和需补透明边的图以 PNG 封装。
- `contain` 默认按比例把全图放进原图框，必要时补透明边。圆角和自定义蒙版沿用样板，贴近图片边缘的轴标或图例需在预览里确认。用 `cover` 按比例居中裁切照片。
- 字符串是默认 `contain` 的简写。填 `null` 可移除对应图片对象。原图框的位置、大小、遮罩、分组和对象层序在替换时保留，受原生裁剪或蒙版影响的区域以预览为准。

## 添加科研数据对象与质检

折线图、柱状图和表格见 [数据对象](data_objects.md)。带 `--qa-dir` 构建时，脚本生成离线报告 `index.html`、`report.json`、逐页 PNG 和 `preview.pdf`，并检查文字、越界、样例残留和模板识别出的品牌对象。预览渲染需要 LibreOffice、Poppler 和 `pypdf`。无界面渲染可用 `--fontconfig` 指定包含中文字体的 Fontconfig 文件。

```bash
python3 /path/to/hhu-ppt/scripts/build_ppt.py --input deck.json --output deck.pptx --qa-dir review
```

退出码 `2` 表示构建失败，`3` 表示 PPTX 已生成而预览或质检流程未完成。质检报告中的提示需结合图片核对，尤其是字体替换、蒙版和数据标签。

## 学术正文自动排版

用 `standard` 选 [核查表正文版式](checklist_layouts.md)，可与同套模板的原生 `role` 页混排。已有 `academic` 输入参照 [旧版字段](academic_layouts.md)。
