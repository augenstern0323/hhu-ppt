"""Hohai minimal layouts, drawn with the same native PowerPoint objects as academic pages."""

import re

from lxml import etree as ET

from academic_layout import A, P, Canvas, KINDS, comparison, get_text, method, require_map


LEFT, RIGHT = 59, 901
WIDTH = RIGHT - LEFT
FOG = "F5F5F7"
NEAR_BLACK = "1D1D1F"
SECONDARY = "626268"
GRID = "E2E5EB"


def tighten_numbers(text):
    """Remove formatting spaces at Han/digit boundaries without joining numbers and units."""
    text = re.sub(r"(?<=[\u3400-\u9fff])[ \u00a0]+(?=[+−-]?[0-9])", "", text)
    return re.sub(r"(?<=[0-9])[ \u00a0]+(?=[\u3400-\u9fff%％‰])", "", text)


class MinimalCanvas(Canvas):
    def __init__(self, slide, dims, palette, blue, background, dark):
        super().__init__(slide, dims, palette, blue, background=background)
        if dark:
            self.theme = {**self.theme, "ink": "F5F6FA", "muted": "B3BDCB", "rule": "343E4D",
                          "accent": "83B6FF" if blue else "FFA4A6", "logo": "t3-image05"}
        else:
            self.theme = {**self.theme, "ink": NEAR_BLACK, "muted": SECONDARY, "rule": GRID}

    def text(self, name, text, box, size, color="ink", bold=False, align="l", check=True):
        return super().text(name, tighten_numbers(text), box, size, color, bold, align, check)

    def line_count(self, text, width, size):
        return super().line_count(tighten_numbers(text), width, size)


def footer(canvas, spec, page_number):
    canvas.text("页脚", get_text(spec, "footer"), (LEFT, 498, 750, 19), 10, "muted")
    canvas.text("页码", f"{page_number:02d}", (843, 498, 58, 19), 10, "muted", align="r", check=False)
    x, y = canvas.centimeters((800, 39))
    width = canvas.centimeters((101, 0))[0]
    return {"id": canvas.theme["logo"], "x_cm": x, "y_cm": y, "width_cm": width}


def header(canvas, title, subtitle):
    title_size = 38
    title_h = 51 + 45 * (min(canvas.line_count(title, 730, title_size), 2) - 1)
    canvas.text("页标题", title, (LEFT, 49, 730, title_h), title_size, bold=True)
    after_title = 49 + title_h
    if not subtitle:
        return after_title + 25
    line_count = min(canvas.line_count(subtitle, WIDTH, 17), 2)
    subtitle_h = 26 + 19 * (line_count - 1)
    canvas.text("页副标题", subtitle, (LEFT, after_title + 6, WIDTH, subtitle_h), 17, "muted")
    return after_title + subtitle_h + 30


def table_panel(canvas, top, bottom):
    panel = canvas.shape("表格区域", (LEFT, top, WIDTH, bottom - top), "FFFFFF")
    geometry = panel.find(f"{P}spPr/{A}prstGeom")
    geometry.set("prst", "roundRect")
    ET.SubElement(geometry.find(A + "avLst"), A + "gd", name="adj", fmla="val 6800")


def evidence(canvas, spec, top, *, appendix=False):
    has_figure = "figure" in spec
    if has_figure == ("evidence" in spec):
        raise ValueError("结果页需要从 evidence（数据对象）和 figure（原图）中选一种")
    data = spec.get("evidence")
    is_table = isinstance(data, dict) and data.get("type") == "table"
    if appendix and not is_table:
        raise ValueError("附录页 evidence 需要原生表格")
    callouts = spec.get("callouts", [])
    if not isinstance(callouts, list) or len(callouts) > 3:
        raise ValueError("结果页 callouts 最多 3 项")
    note = get_text(spec, "note")
    caption = get_text(spec, "evidence_title")
    # A wide table uses the full panel, with any short takeaway below.
    side = bool(callouts and not is_table)
    left, width, bottom = LEFT, (578 if side else WIDTH), 477
    note_h = min(max(1, canvas.line_count(note, WIDTH, 12)), 3) * 16 + 5 if note else 0
    needs_bottom_note = bool(note and not side)
    if needs_bottom_note:
        bottom -= note_h + 9
    if is_table:
        if callouts:
            bottom -= 36
        table_panel(canvas, top, bottom)
        left, width, top, bottom = LEFT + 22, WIDTH - 44, top + 19, bottom - 13
    if caption:
        canvas.text("证据标题", caption, (left, top, width, 28), 18, bold=True)
        top += 34
    box = (left, top, width, bottom - top)
    if has_figure:
        canvas.graphic(spec["figure"], box)
    else:
        canvas.chart(data, box)
    if side:
        x, w = 675, RIGHT - 675
        current = top
        for item in callouts:
            require_map(item, "callouts 项", {"label", "value"})
            canvas.text("关键数值", get_text(item, "value", True), (x, current, w, 38), 29, "accent", True)
            canvas.text("数值说明", get_text(item, "label", True), (x, current + 43, w, 32), 16)
            current += 78
        if note:
            canvas.text("解释正文", note, (x, current + 3, w, max(15, 480 - current)), 17)
    elif callouts:
        gap = 20
        w = (WIDTH - gap * (len(callouts) - 1)) / len(callouts)
        for i, item in enumerate(callouts):
            require_map(item, "callouts 项", {"label", "value"})
            text = get_text(item, "label", True) + "：" + get_text(item, "value", True)
            canvas.text("关键数值", text, (LEFT + (w + gap) * i, bottom + 21, w, 24), 15, "accent", True)
    if needs_bottom_note:
        canvas.text("统计口径", note, (LEFT, 477 - note_h, WIDTH, note_h), 12, "muted")
    return "密" if is_table else "适中" if side else "疏"


def transition(canvas, spec, title):
    subtitle = get_text(spec, "subtitle")
    emphasis = get_text(spec, "emphasis")
    note = get_text(spec, "note")
    unit = get_text(spec, "shared_unit")
    callouts = spec.get("callouts", [])
    if not isinstance(callouts, list) or len(callouts) > 2:
        raise ValueError("命题页 callouts 最多 2 项")
    canvas.text("章节提示", subtitle, (LEFT, 43, 680, 25), 15, "muted")
    headline = title + ("\n" + emphasis if emphasis else "")
    shape = canvas.text("页标题", headline, (LEFT, 138, WIDTH, 163), 56, bold=True)
    if emphasis:
        starts = len(title.replace("\r\n", "\n").split("\n"))
        for paragraph in shape.find(P + "txBody").findall(A + "p")[starts:]:
            paragraph.find(f"{A}r/{A}rPr/{A}solidFill/{A}srgbClr").set("val", canvas.theme["accent"])
    if callouts or note:
        canvas.rule(LEFT, 352, 413)
    if callouts:
        gap = 30
        w = (580 - gap * (len(callouts) - 1)) / len(callouts)
        for i, item in enumerate(callouts):
            require_map(item, "callouts 项", {"label", "value"})
            text = get_text(item, "label", True) + "：" + get_text(item, "value", True)
            canvas.text("数据摘要", text, (LEFT + i * (w + gap), 374, w, 36), 19)
    if unit:
        canvas.text("共同单位", "单位：" + unit, (LEFT, 417, 600, 22), 12, "muted")
    if note:
        y = 443 if unit else 418 if callouts else 373
        canvas.text("命题说明", note, (LEFT, y, WIDTH, 484 - y), 14, "muted")


def compose_minimal(slide, spec, dims, palette, blue, page_number, _total):
    common = {"kind", "title", "subtitle", "footer"}
    fields = {
        "method": {"steps", "figure", "note"},
        "result": {"evidence", "figure", "evidence_title", "callouts", "note"},
        "comparison": {"columns", "shared_unit", "note"},
        "appendix": {"evidence", "evidence_title", "note"},
        "transition": {"tone", "emphasis", "callouts", "shared_unit", "note"},
    }
    kind = spec.get("kind") if isinstance(spec, dict) else None
    if not isinstance(kind, str) or kind not in fields:
        raise ValueError("河海极简 academic.kind 请选择 method、result、comparison、appendix 或 transition")
    require_map(spec, "academic", common | fields[kind])
    title = get_text(spec, "title", True)
    tone = spec.get("tone", "light")
    if tone not in ("light", "dark"):
        raise ValueError("命题页 tone 请选择 light 或 dark")
    dark = kind == "transition" and tone == "dark"
    data = spec.get("evidence")
    fog = isinstance(data, dict) and data.get("type") == "table"
    background = "101721" if dark else FOG if fog else "FFFFFF"
    canvas = MinimalCanvas(slide, dims, palette, blue, background, dark)
    if kind == "transition":
        transition(canvas, spec, title)
        density = "疏"
    else:
        top = header(canvas, title, get_text(spec, "subtitle"))
        if kind == "method":
            density = method(canvas, spec, top, left=LEFT, right=RIGHT, minimal=True)
        elif kind == "comparison":
            density = comparison(canvas, spec, top, left=LEFT, right=RIGHT, minimal=True)
        else:
            density = evidence(canvas, spec, top, appendix=kind == "appendix")
    mark = footer(canvas, spec, page_number)
    return canvas, mark, {"kind": kind, "label": KINDS.get(kind, "命题"), "density": density,
                          "title": tighten_numbers(title), "style": "minimal", "tone": "dark" if dark else "light"}
