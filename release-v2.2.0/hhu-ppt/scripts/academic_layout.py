"""Compose Hohai academic pages as editable DrawingML shapes."""

import math
import unicodedata

from lxml import etree as ET


P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
EMU_CM = 360000
WIDTH, HEIGHT = 960, 540
MARGIN = 38
RIGHT = WIDTH - MARGIN
KINDS = {"method": "方法", "result": "结果", "comparison": "对照", "appendix": "附录"}
BLUE = {"ink": "18344F", "accent": "004098", "muted": "456780", "rule": "D8E2EB",
        "tint": "F1F6FB", "logo": "t4-image11"}
RED = {"ink": "392525", "accent": "A71923", "muted": "875354", "rule": "ECDEDD",
       "tint": "FCF4F2", "logo": "t6-image20"}


def require_map(item, name, keys):
    if not isinstance(item, dict):
        raise ValueError(f"{name} 必须是 JSON 对象")
    unknown = sorted(item.keys() - keys)
    if unknown:
        raise ValueError(f"{name} 含未知字段：{'、'.join(unknown)}")


def get_text(item, key, required=False):
    value = item.get(key, "")
    if not isinstance(value, str) or (required and not value.strip()):
        raise ValueError(f"{key} 需要{'非空' if required else ''}文字")
    return value.strip()


def glyph_width(text):
    return sum(1 if unicodedata.east_asian_width(c) in "WF" else 0.75 if c in "MW" else
               0.31 if c.isspace() or c in "il.,·|" else 0.56 for c in text)


class Canvas:
    """Use a 960 × 540 grid independent of the source slide's physical size."""

    def __init__(self, slide, dims, palette, blue, background="FFFFFF"):
        self.dims = dims
        self.theme = BLUE if blue else RED
        self.font = palette["font"]
        self.tree = slide.find(f"{P}cSld/{P}spTree")
        self.sid = max(int(node.get("id")) for node in self.tree.iter(P + "cNvPr"))
        self.text_rows, self.probes, self.findings, self.media, self.data = {}, [], [], [], []
        slide.set("showMasterSp", "0")
        content = slide.find(P + "cSld")
        props = ET.SubElement(ET.Element(P + "bg"), P + "bgPr")
        self.fill(props, background)
        ET.SubElement(props, A + "effectLst")
        content.insert(0, props.getparent())

    @staticmethod
    def fill(node, color):
        ET.SubElement(ET.SubElement(node, A + "solidFill"), A + "srgbClr", val=color)

    def coord(self, box):
        return tuple(round(v * self.dims[i % 2] / (WIDTH if i % 2 == 0 else HEIGHT))
                     for i, v in enumerate(box))

    def centimeters(self, box):
        return [v / EMU_CM for v in self.coord(box)]

    def shape(self, name, box, color=None):
        x, y, w, h = map(str, self.coord(box))
        self.sid += 1
        shape = ET.SubElement(self.tree, P + "sp")
        nv = ET.SubElement(shape, P + "nvSpPr")
        ET.SubElement(nv, P + "cNvPr", id=str(self.sid), name=name)
        ET.SubElement(nv, P + "cNvSpPr", {} if color else {"txBox": "1"})
        ET.SubElement(nv, P + "nvPr")
        props = ET.SubElement(shape, P + "spPr")
        xf = ET.SubElement(props, A + "xfrm")
        ET.SubElement(xf, A + "off", x=x, y=y)
        ET.SubElement(xf, A + "ext", cx=w, cy=h)
        ET.SubElement(ET.SubElement(props, A + "prstGeom", prst="rect"), A + "avLst")
        if color:
            self.fill(props, color)
        else:
            ET.SubElement(props, A + "noFill")
        ET.SubElement(ET.SubElement(props, A + "ln"), A + "noFill")
        return shape

    def rule(self, x, y, width, height=1, accent=False):
        self.shape("分隔线", (x, y, width, height), self.theme["accent" if accent else "rule"])

    def text(self, name, text, box, size, color="ink", bold=False, align="l", check=True):
        if not text:
            return
        shape = self.shape(name, box)
        body = ET.SubElement(shape, P + "txBody")
        bp = ET.SubElement(body, A + "bodyPr", wrap="square", lIns="0", rIns="0", tIns="0", bIns="0")
        ET.SubElement(bp, A + "noAutofit")
        ET.SubElement(body, A + "lstStyle")
        for line in text.replace("\r\n", "\n").split("\n"):
            p = ET.SubElement(body, A + "p")
            ppr = ET.SubElement(p, A + "pPr", algn=align)
            ET.SubElement(ET.SubElement(ppr, A + "lnSpc"), A + "spcPct", val="112000")
            r = ET.SubElement(p, A + "r")
            props = ET.SubElement(r, A + "rPr", lang="zh-CN", sz=str(size * 100), b=str(int(bold)))
            self.fill(props, self.theme.get(color, color))
            ET.SubElement(props, A + "latin", typeface=self.font)
            ET.SubElement(props, A + "ea", typeface=self.font)
            ET.SubElement(r, A + "t").text = line
            ET.SubElement(p, A + "endParaRPr", lang="zh-CN", sz=str(size * 100))
        self.text_rows[self.sid] = {"shape_id": self.sid, "bbox_cm": self.centimeters(box)}
        if check:
            self.probes.extend({"shape": self.sid, "text": line} for line in text.splitlines() if line.strip())
            needed = self.line_count(text, box[2], size)
            available = box[3] * self.dims[1] / HEIGHT / 12700
            if needed * size * 1.09 > available + 0.8:
                self.findings.append((self.sid, f"「{name}」排版偏满，请缩短文字或拆页。"))
        return shape

    def line_count(self, text, width, size):
        points = width * self.dims[0] / WIDTH / 12700
        return sum(max(1, math.ceil(glyph_width(line) * size / (points * 0.96))) for line in text.splitlines())

    def graphic(self, spec, box):
        require_map(spec, "figure", {"path", "caption", "alt"})
        path = get_text(spec, "path", True)
        caption = get_text(spec, "caption")
        x, y, w, h = box
        if caption:
            self.text("图注", caption, (x, y + h - 26, w, 25), 11, "muted")
            h -= 36
        self.media.append((path, self.coord((x, y, w, h)), get_text(spec, "alt") or caption))

    def chart(self, spec, box):
        if not isinstance(spec, dict) or "box_cm" in spec:
            raise ValueError("evidence 需要数据对象，图表区域由学术版式分配")
        self.data.append({**spec, "box_cm": self.centimeters(box)})


def header(canvas, spec, page, total):
    title = get_text(spec, "title", True)
    subtitle = get_text(spec, "subtitle")
    footer = get_text(spec, "footer")
    lines = min(2, canvas.line_count(title, 750, 26))
    title_height = 37 + 30 * (lines - 1)
    canvas.text("页标题", title, (MARGIN, 30, 750, title_height), 26, bold=True)
    y = 77 + 30 * (lines - 1)
    canvas.text("页副标题", subtitle, (MARGIN, y, 750, 21), 13, "muted", True)
    canvas.rule(MARGIN, y + (28 if subtitle else 9), RIGHT - MARGIN)
    canvas.rule(MARGIN, 505, RIGHT - MARGIN)
    canvas.text("页脚", footer, (MARGIN, 515, 715, 17), 9, "muted", check=False)
    canvas.text("页码", f"{page:02d} / {total:02d}", (862, 515, 60, 17), 9, "muted", align="r", check=False)
    logo_x, logo_y = canvas.centimeters((810, 35))
    logo_w = canvas.centimeters((112, 0))[0]
    return title, y + (49 if subtitle else 32), {
        "id": canvas.theme["logo"], "x_cm": logo_x, "y_cm": logo_y, "width_cm": logo_w,
    }


def step_content(canvas, step, index, x, y, width, height, compact=False, body_size=None):
    require_map(step, "steps 项", {"title", "body"})
    title, body = get_text(step, "title", True), get_text(step, "body")
    number_w = 42 if compact else width
    canvas.text("步骤编号", f"{index:02d}", (x, y, number_w, 34), 18 if compact else 26, "accent", True)
    if compact:
        x, width = x + 45, width - 45
    title_y = y + (0 if compact else 59)
    title_size = 18 if compact and body_size else 16 if compact else 20
    title_height = (24 if compact else 29) + (23 if canvas.line_count(title, width, title_size) > 1 else 0)
    canvas.text("步骤小标题", title, (x, title_y, width, title_height), title_size, bold=True)
    body_y = title_y + title_height + 7
    text_size = body_size or (15 if compact else 17)
    canvas.text("步骤正文", body, (x, body_y, width, max(12, y + height - body_y)), text_size, "ink")


def method(canvas, spec, top, *, left=MARGIN, right=RIGHT, minimal=False):
    steps = spec.get("steps")
    if not isinstance(steps, list) or not 2 <= len(steps) <= 4:
        raise ValueError("方法页 steps 需要 2–4 项")
    note = get_text(spec, "note")
    available = right - left
    if "figure" in spec:
        bottom = 460 if note else 486
        canvas.graphic(spec["figure"], (left, top + 9, available * (544 / 884), bottom - top - 9))
        x = left + (588 / 884) * available
        width = right - x
        cell_h = (475 - top) / len(steps)
        for i, step in enumerate(steps, 1):
            y = top + 10 + (i - 1) * cell_h
            canvas.rule(x, y - 9, width)
            step_content(canvas, step, i, x, y, width, cell_h - 13, compact=True, body_size=17 if minimal else None)
    else:
        gap = 30
        width = (available - (len(steps) - 1) * gap) / len(steps)
        y = top + (43 if minimal else 73)
        canvas.rule(left, y + 43, available)
        for i, step in enumerate(steps, 1):
            x = left + (i - 1) * (width + gap)
            canvas.rule(x, y + 42, 27, 2, True)
            step_content(canvas, step, i, x, y - 3, width, 435 - y)
    canvas.text("方法说明", note, (left, 474, available, 24), 11, "muted")
    return "适中" if "figure" in spec or len(steps) >= 3 else "疏"


def result(canvas, spec, top):
    if ("evidence" in spec) == ("figure" in spec):
        raise ValueError("结果页需要从 evidence（数据对象）和 figure（原图）中选一种")
    callouts = spec.get("callouts", [])
    if not isinstance(callouts, list) or len(callouts) > 3:
        raise ValueError("结果页 callouts 最多 3 项")
    note, caption = get_text(spec, "note"), get_text(spec, "evidence_title")
    has_side = bool(callouts or note)
    chart_w = 600 if has_side else RIGHT - MARGIN
    canvas.text("证据标题", caption, (MARGIN, top, chart_w, 22), 13, "muted", True)
    plot_y = top + (32 if caption else 9)
    box = (MARGIN, plot_y, chart_w, 481 - plot_y)
    if "figure" in spec:
        canvas.graphic(spec["figure"], box)
    else:
        canvas.chart(spec["evidence"], box)
    if has_side:
        x, w = 671, RIGHT - 671
        canvas.rule(647, top + 1, 1, 478 - top)
        canvas.text("重点标签", "观察要点", (x, top + 3, w, 20), 13, "muted", True)
        y = top + 38
        spacing = 92 if len(callouts) < 3 else 76
        for item in callouts:
            require_map(item, "callouts 项", {"label", "value"})
            canvas.text("关键数值", get_text(item, "value", True), (x, y, w, 41), 28, "accent", True)
            canvas.text("数值小标题", get_text(item, "label", True), (x, y + 46, w, 22), 14, "ink")
            y += spacing
        canvas.text("解释正文", note, (x, y + 8, w, max(15, 481 - y - 8)), 16, "ink")
    return "适中" if has_side else "疏"


def comparison(canvas, spec, top, *, left=MARGIN, right=RIGHT, minimal=False):
    columns = spec.get("columns")
    if not isinstance(columns, list) or len(columns) != 2:
        raise ValueError("对照页 columns 需要左右两项")
    modes = []
    shared = get_text(spec, "shared_unit")
    for item in columns:
        require_map(item, "columns 项", {"title", "value", "body", "figure"})
        mode = "figure" if "figure" in item else "value" if "value" in item else "text"
        if "figure" in item and "value" in item:
            raise ValueError("对照列从 figure 和 value 中选一种")
        modes.append(mode)
    if modes[0] != modes[1]:
        raise ValueError("对照页左右两列使用同一种形式")
    col_gap = 62
    width = (right - left - col_gap) / 2
    canvas.rule(left + width + col_gap / 2, top + 1, 1, 450 - top)
    for i, item in enumerate(columns):
        x = left + i * (width + col_gap)
        y = top + 17
        canvas.rule(x, y, 28, 2, True)
        title = get_text(item, "title", True)
        canvas.text("对照小标题", title, (x, y + 13, width, 31), 20, bold=True)
        body = get_text(item, "body")
        if modes[0] == "figure":
            figure_y = y + 56
            canvas.graphic(item["figure"], (x, figure_y, width, 352 - figure_y))
            canvas.text("对照说明", body, (x, 367, width, 82), 17 if minimal else 16)
        elif modes[0] == "value":
            value = get_text(item, "value", True)
            canvas.text("对照数值", value, (x, y + 54, width, 53), 38, "accent", True)
            canvas.text("共同单位", shared, (x, y + 110, width, 25), 13, "muted")
            canvas.text("对照正文", body, (x, y + 154, width, max(20, 453 - y - 154)), 17)
        else:
            canvas.text("对照正文", body, (x, y + 58, width, 448 - y - 58), 17)
    canvas.text("对照口径", get_text(spec, "note"), (left, 471, right - left, 24), 11, "muted")
    return "适中" if modes[0] == "figure" else "疏"


def appendix(canvas, spec, top):
    evidence = spec.get("evidence")
    if not isinstance(evidence, dict) or evidence.get("type") != "table":
        raise ValueError("附录页 evidence 需要原生表格")
    canvas.chart(evidence, (MARGIN, top + 7, RIGHT - MARGIN, 485 - top))
    return "密"


def compose(slide, spec, dims, palette, blue, page_number, total):
    common = {"kind", "title", "subtitle", "footer"}
    variants = {
        "method": (method, {"steps", "figure", "note"}),
        "result": (result, {"evidence", "figure", "evidence_title", "callouts", "note"}),
        "comparison": (comparison, {"columns", "shared_unit", "note"}),
        "appendix": (appendix, {"evidence"}),
    }
    kind = spec.get("kind") if isinstance(spec, dict) else None
    if not isinstance(kind, str) or kind not in variants:
        raise ValueError("academic.kind 请选择 method、result、comparison 或 appendix")
    author, fields = variants[kind]
    require_map(spec, "academic", common | fields)
    canvas = Canvas(slide, dims, palette, blue)
    title, top, logo = header(canvas, spec, page_number, total)
    density = author(canvas, spec, top)
    return canvas, logo, {"kind": kind, "label": KINDS[kind], "density": density, "title": title}
