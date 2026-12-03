---
name: hhu-ppt
description: 用随附的河海大学原生模板和校内素材制作可编辑 PPTX，可选河海学术、河海极简或原模板风格，支持原生图表与逐页质检。适用于指定河海大学主题的答辩、开题、组会、课程、科研和校务汇报。
metadata:
  version: "2.2.2"
---

# 河海大学主题 PPT

1. 读用户材料，确定听众、用途和时长。**起草大纲前先确认风格。** 用户已明确指定风格时直接采用。用户明确委托选择时，按用途选择并在大纲中说明。如未指定，用一个问题给出以下选项，等用户选定后再起草大纲。

   - **河海学术**（`academic`）。适合答辩、开题、组会。依据研究内容选择已确认的河海汇报版式。
   - **河海极简**（`minimal`）。适合强调结论和现场节奏的汇报。正文多用白色或浅灰底，允许少量深色转场。
   - **原模板**（`template`）。适合正式汇报和已有稿件的格式调整。沿用核查表对应原稿的实际母版、封面、结束页和正文结构。

2. 河海学术和原模板默认使用蓝色河海汇报母版 `reference`，遵循 [核查表排版标准](references/checklist_layouts.md)。用户明确指定旧版 `t1`–`t6` 时，继续按 [六套模板配色](references/style_guide.md#六套模板配色) 生成对应原生样板。河海极简按已有的风格约定选主题模板。
3. **在对话中提交逐页大纲并等待用户确认。** 写明选定的风格与模板。逐页标出结论或问题、证据位置、视觉焦点和一眼要看懂的关系。根据关系建议版型，给正文页组安排有理由的疏密变化。学术汇报采用 [答辩、开题与组会大纲](references/academic_outline.md) 的证据标注方式。
4. 确认后，按 [构建 JSON](references/input_format.md) 编写 UTF-8 JSON，在顶层填写选定的 `style` 和 `template`。使用 `reference` 时按 [核查表版式字段](references/checklist_layouts.md) 选择正文构图。用 `t1`–`t6` 时沿用原有 `role`、`page`、`layout` 等入口。极简正文按 [河海极简](references/minimal_style.md) 编写。以 [数据对象](references/data_objects.md) 加入科研图表和表格。
5. 使用带 `lxml` 与 `Pillow 9.1+` 的 Python 3.9+。可编辑图表和表格需要 `python-pptx` 与 XlsxWriter。对 Codex 桌面用户，先确认工作区依赖提供的 Python 路径。逐页预览需要 `soffice`、`pdftoppm` 和 `pypdf`。

   ```bash
   python3 /path/to/hhu-ppt/scripts/build_ppt.py --input /path/to/deck.json --output /path/to/deck.pptx --qa-dir /path/to/review
   ```

6. 打开质检报告，先整套检查缩略图，再逐页核对母版、标题字体及位置、正文行距、对齐、图表单位、重叠和溢出。已有稿件只做格式调整时，保留原文、数据、图表含义和备注，另存新稿。遇到字体缺失或预览限制时，按 [预览说明](references/input_format.md#添加科研数据对象与质检) 处理，或用 PowerPoint/WPS 核对。交付时说明仍需人工确认的项目。

源模板及图标库随 Skill 保存。样板页上的文本框、组合图形和校内素材继续使用原生对象。用选定的模板贯穿整套稿，按所需用途选择样板页。
