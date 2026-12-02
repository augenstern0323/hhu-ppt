---
name: hhu-ppt
description: 用随附的河海大学原生模板和校内素材制作可编辑 PPTX，可选河海学术、河海极简或原模板风格，支持原生图表与逐页质检。适用于指定河海大学主题的答辩、开题、组会、课程、科研和校务汇报。
metadata:
  version: "2.2.1"
---

# 河海大学主题 PPT

1. 读用户材料，确定听众、用途和时长。**起草大纲前先确认风格。** 用户已明确指定风格时直接采用。用户明确委托选择时，按用途选择并在大纲中说明。如未指定，用一个问题给出以下选项，等用户选定后再起草大纲。

   - **河海学术**（`academic`）。适合答辩、开题、组会等需要清楚展开方法和证据的汇报。
   - **河海极简**（`minimal`）。适合强调结论和现场节奏的汇报。正文多用白色或浅灰底，允许少量深色转场。
   - **原模板**（`template`）。适合要求严格使用河海原生样板的正式场合。

2. **选河海学术或原模板后，起草大纲前再确认配色。** 按 [六套模板配色](references/style_guide.md#六套模板配色) 列全 `t1`–`t6`，每项同时说清视觉特点与适用场景，可结合汇报用途推荐一套。让用户按编号或配色名选，等选定后再起草大纲。已明确指定一套时直接采用。只说「蓝色」或「红色」时仍需确认具体样式，可把同色系放在前面。用户明确委托选择时，按用途选择并在大纲中说明。河海极简按已有的风格约定选主题模板。
3. **在对话中提交逐页大纲并等待用户确认。** 写明选定的风格与模板。逐页标出结论或问题、证据位置、视觉焦点和一眼要看懂的关系。根据关系建议版型，给正文页组安排有理由的疏密变化。学术汇报采用 [答辩、开题与组会大纲](references/academic_outline.md) 的证据标注方式。
4. 确认后，按 [构建 JSON](references/input_format.md) 编写 UTF-8 JSON，在顶层填写选定的 `style` 和 `template`。使用 `sections` 驱动目录和章页，使用 `fields` 填写样板文字、`pictures` 原位换图。用 `layout` 和 `placeholders` 填原生版式。需要重排正文时，按所选风格查阅 [学术正文版式](references/academic_layouts.md) 或 [河海极简](references/minimal_style.md)。以 [数据对象](references/data_objects.md) 加入科研图表和表格。按需查 [字段映射](references/semantic_slots.json)、[完整盘点](references/template_inventory.json) 或 [图标登记表](assets/icons/index.json)。
5. 使用带 `lxml` 与 `Pillow 9.1+` 的 Python 3.9+。可编辑图表和表格需要 `python-pptx` 与 XlsxWriter。对 Codex 桌面用户，先确认工作区依赖提供的 Python 路径。逐页预览需要 `soffice`、`pdftoppm` 和 `pypdf`。

   ```bash
   python3 /path/to/hhu-ppt/scripts/build_ppt.py --input /path/to/deck.json --output /path/to/deck.pptx --qa-dir /path/to/review
   ```

6. 打开质检报告，先整套检查缩略图和页面节奏，再逐页检查标题层级、图注、图表单位和视觉焦点。处理样例残留、溢出、缺字、页边界与校徽遮挡。遇到预览依赖或字体缺失时，按 [预览说明](references/input_format.md#添加科研数据对象与质检) 处理，或用可用的 PowerPoint/WPS 核对。按用户需要交付可编辑 PPTX 和预览。

源模板及图标库随 Skill 保存。样板页上的文本框、组合图形和校内素材继续使用原生对象。用选定的模板贯穿整套稿，按所需用途选择样板页。
