"""Editable page layouts over the approved Hohai presentation master."""

from lxml import etree as ET

from academic_layout import A, P, Canvas, get_text, require_map

BLUE = "005BBB"
INK = "20252B"
RED = "C00000"
PALE = "EAF2FA"
LATIN = "Times New Roman"
CHINESE = "宋体"
MAIN = "Franklin Gothic Medium"
SUB = "思源宋体 CN Heavy"
LEFT, WIDTH, TOP, BOTTOM = 45, 870, 106, 484
STYLE = {
    "font": LATIN, "reference": True, "academic": True,
    "series": [BLUE, "5886AE", "789CA8", "405B78"], "ink": INK,
    "gridline": "CEDCE9", "stripe": "FFFFFF",
}
FIELDS = {
    "columns": {"columns", "left_share"},
    "text_figure": {"heading", "body", "figure", "summary", "left_share"},
    "framework": {"overview", "modules", "stages"},
    "outcomes": {"outcomes", "bridge", "steps"},
    "schedule": {"table"},
    "team": {"groups", "table", "left_share"},
    "evidence": {"evidence", "figure", "note"},
    "text": {"groups"},
}


def fraction(spec, default):
    value = spec.get("left_share", default)
    if type(value) not in (float, int) or not 0.25 <= value <= 0.72:
        raise ValueError("left_share 需要在 0.25 至 0.72 之间")
    return value


def entries(spec, key, minimum, maximum=None):
    values = spec.get(key)
    if not isinstance(values, list) or len(values) < minimum or (maximum is not None and len(values) > maximum):
        expected = f"{minimum}–{maximum}" if maximum is not None else f"至少{minimum}"
        raise ValueError(f"{key} 需要 {expected} 项")
    return values


class ReferenceCanvas(Canvas):
    def __init__(self, slide, dims):
        # The underlying canvas creates a solid background. Use the actual reference layout instead.
        super().__init__(slide, dims, STYLE, True)
        content = slide.find(P + "cSld")
        content.remove(content.find(P + "bg"))
        slide.attrib.pop("showMasterSp", None)
        self.theme = {"ink": INK, "muted": "395571", "rule": "CEDCE9", "accent": BLUE}

    def text(self, name, text, box, size=14, color="ink", bold=False, align="l", check=True, *,
             role="body", border=False):
        shape = super().text(name, text, box, size, color, bold, align, check=False)
        if shape is None:
            return
        latin, east_asian = {"main": (MAIN, MAIN), "sub": (SUB, SUB), "body": (LATIN, CHINESE)}[role]
        for paragraph in shape.iter(A + "p"):
            props = paragraph.find(A + "pPr")
            props.find(f"{A}lnSpc/{A}spcPct").set("val", "150000" if role == "body" else "110000")
            for run in paragraph.iter(A + "rPr"):
                run.find(A + "latin").set("typeface", latin)
                run.find(A + "ea").set("typeface", east_asian)
            if border:
                ET.SubElement(props, A + "buClrTx")
                ET.SubElement(props, A + "buSzTx")
                ET.SubElement(props, A + "buFont", typeface="Wingdings", charset="0",
                              panose="05000000000000000000")
                ET.SubElement(props, A + "buChar", char="p")
                props.set("marL", "221000")
                props.set("indent", "-190000")
        if check:
            self.probes.extend({"shape": self.sid, "text": line} for line in text.splitlines() if line.strip())
            available = box[3]
            lines = self.line_count(text, box[2] - (18 if border else 0), size)
            leading = 1.50 if role == "body" else 1.10
            if size + (lines - 1) * leading * size + 3 > available:
                self.findings.append((self.sid, f"「{name}」文字超出预留区域，请加宽、拆页或核对换行。"))
        return shape

    def sub(self, text, box, color="ink", *, square=True):
        return self.text("小标题", text, box, 14, color, True, role="sub", border=square)

    def panel(self, box, title):
        x, y, w, height = box
        self.shape("浅蓝灰底板", (x, y, w, height), PALE)
        self.shape("蓝色标题条", (x, y, w, 29), BLUE)
        self.sub(title, (x + 12, y + 5, w - 24, 23), "FFFFFF")

    def arrow(self, x, y, w=12):
        node = self.shape("流程箭头", (x, y, w, 15), BLUE)
        node.find(f"{P}spPr/{A}prstGeom").set("prst", "chevron")


def paragraphs(value):
    if isinstance(value, str) and value.strip():
        return value
    if isinstance(value, list) and value and all(isinstance(entry, str) and entry.strip() for entry in value):
        return "\n".join(value)
    raise ValueError("正文需要非空文字或非空段落数组")


def groups(canvas, values, box):
    x, y, w, height = box
    block = []
    for group in values:
        require_map(group, "分组", {"title", "body"})
        title = get_text(group, "title", True)
        body = paragraphs(group.get("body"))
        body_h = 14 + (canvas.line_count(body, w, 14) - 1) * 21 + 6
        header_h = 17 + (canvas.line_count(title, w - 18, 14) - 1) * 16
        block.append((title, body, header_h, body_h))
    if sum(header_h + body_h + 16 for _, _, header_h, body_h in block) > height + 10:
        canvas.findings.append((canvas.sid, "分组正文超过页面预留空间，请保持原文并拆页。"))
        raise ValueError(canvas.findings[-1][1])
    for title, body, header_h, body_h in block:
        canvas.sub(title, (x, y, w, header_h))
        canvas.text("正文", body, (x, y + header_h + 6, w, body_h))
        y += header_h + body_h + 16


def columns(canvas, spec, top):
    parts = entries(spec, "columns", 2, 2)
    gap = 14
    left = round((WIDTH - gap) * fraction(spec, .60))
    for x, w, item in [(LEFT, left, parts[0]), (LEFT + left + gap, WIDTH - left - gap, parts[1])]:
        require_map(item, "栏目", {"title", "body"})
        canvas.panel((x, top, w, BOTTOM - top), get_text(item, "title", True))
        canvas.text("正文", paragraphs(item.get("body")), (x + 12, top + 43, w - 24, BOTTOM - top - 53))


def text_figure(canvas, spec, top):
    gap = 15
    left = round(WIDTH * fraction(spec, .28))
    summary = get_text(spec, "summary")
    bottom = BOTTOM - (41 if summary else 0)
    canvas.shape("研究目标底板", (LEFT, top, left, bottom - top), PALE)
    canvas.sub(get_text(spec, "heading", True), (LEFT + 12, top + 13, left - 24, 25))
    canvas.text("正文", paragraphs(spec.get("body")), (LEFT + 12, top + 47, left - 24, bottom - top - 55))
    canvas.graphic(spec.get("figure"), (LEFT + left + gap, top, WIDTH - left - gap, bottom - top))
    if summary:
        canvas.shape("总结条", (LEFT, BOTTOM - 31, WIDTH, 31), PALE)
        canvas.text("研究总结", summary, (LEFT + 12, BOTTOM - 26, WIDTH - 24, 24), 14, RED, True)


def pipeline(canvas, steps, y, h, descriptions=False):
    gap = 25
    width = (WIDTH - gap * (len(steps) - 1)) / len(steps)
    for i, step in enumerate(steps):
        x = LEFT + i * (width + gap)
        canvas.shape("阶段底板", (x, y, width, h), PALE)
        if descriptions:
            require_map(step, "转化步骤", {"title", "body"})
            canvas.shape("步骤编号底板", (x, y, 34, h), BLUE)
            canvas.text("步骤编号", f"{i + 1:02d}", (x, y + 9, 34, 21), 14, "FFFFFF", True, "ctr")
            canvas.sub(get_text(step, "title", True), (x + 43, y + 9, width - 53, 23))
            if "body" in step:
                canvas.text("步骤说明", paragraphs(step["body"]), (x + 43, y + 37, width - 53, h - 42))
        else:
            if not isinstance(step, str) or not step.strip():
                raise ValueError("stages 项需要非空文字")
            canvas.sub(step, (x + 10, y + 8, width - 20, 23), BLUE, square=False)
        if i + 1 < len(steps):
            canvas.arrow(x + width + 6, y + (h - 15) / 2)


def cards(canvas, values, y, h, *, outcomes=False):
    gap = 21
    w = (WIDTH - (len(values) - 1) * gap) / len(values)
    for i, item in enumerate(values):
        require_map(item, "卡片", {"title", "body", "tags" if outcomes else "deliverable"})
        x = LEFT + i * (w + gap)
        canvas.panel((x, y, w, h), f"{i + 1:02d}  {get_text(item, 'title', True)}")
        if outcomes:
            tags = item.get("tags", [])
            if not isinstance(tags, list) or not all(isinstance(tag, str) and tag.strip() for tag in tags):
                raise ValueError("tags 需要非空文字数组")
            footer = "  ·  ".join(tags)
        else:
            footer = get_text(item, "deliverable", True)
        footer_h = 33 if footer else 0
        canvas.text("卡片要点", paragraphs(item.get("body")), (x + 12, y + 41, w - 24, h - 50 - footer_h))
        if footer:
            canvas.shape("成果或标签底板", (x + 8, y + h - 38, w - 16, 30), "FFFFFF")
            canvas.text("成果或标签", footer, (x + 13, y + h - 33, w - 26, 24), 14, BLUE, True)
        if not outcomes and i + 1 < len(values):
            canvas.arrow(x + w + 4, y + h * .53)


def framework(canvas, spec, top):
    overview = get_text(spec, "overview", True)
    canvas.shape("研究对象底板", (LEFT, top, WIDTH, 62), PALE)
    canvas.text("研究对象概述", overview, (LEFT + 12, top + 7, WIDTH - 24, 48))
    y = top + 80
    cards(canvas, entries(spec, "modules", 2, 5), y, BOTTOM - y - 62)
    pipeline(canvas, entries(spec, "stages", 2, 6), BOTTOM - 38, 38)


def outcomes(canvas, spec, top):
    h = BOTTOM - top - 158
    cards(canvas, entries(spec, "outcomes", 2, 4), top, h, outcomes=True)
    bridge_y = top + h + 12
    canvas.shape("转化说明条", (LEFT, bridge_y, WIDTH, 37), PALE)
    canvas.text("转化说明", get_text(spec, "bridge", True), (LEFT + 12, bridge_y + 7, WIDTH - 24, 24), 14, RED, True)
    pipeline(canvas, entries(spec, "steps", 2, 5), BOTTOM - 91, 91, descriptions=True)


def put_table(canvas, table, box, *, schedule_page=False):
    if not isinstance(table, dict) or table.get("type") != "table":
        raise ValueError("此版式需要 type 为 table 的数据对象")
    if schedule_page and len(table.get("headers", [])) == 4 and "column_widths" not in table:
        table = {**table, "column_widths": [19, 14, 43, 24]}
    canvas.chart(table, box)


def schedule(canvas, spec, top):
    put_table(canvas, spec.get("table"), (LEFT, top, WIDTH, BOTTOM - top), schedule_page=True)


def team(canvas, spec, top):
    gap = 14
    left = round((WIDTH - gap) * fraction(spec, .45))
    canvas.shape("基础说明底板", (LEFT, top, left, BOTTOM - top), PALE)
    groups(canvas, entries(spec, "groups", 1), (LEFT + 12, top + 13, left - 24, BOTTOM - top - 20))
    put_table(canvas, spec.get("table"), (LEFT + left + gap, top, WIDTH - left - gap, BOTTOM - top))


def evidence(canvas, spec, top):
    if ("evidence" in spec) == ("figure" in spec):
        raise ValueError("证据页需要在 evidence 和 figure 中选一种")
    note = get_text(spec, "note")
    note_y = BOTTOM - 42
    box = (LEFT, top, WIDTH, (note_y - 9 if note else BOTTOM) - top)
    if "figure" in spec:
        canvas.graphic(spec["figure"], box)
    else:
        canvas.chart(spec["evidence"], box)
    if note:
        canvas.text("证据说明", note, (LEFT, note_y, WIDTH, 42))


def text(canvas, spec, top):
    groups(canvas, entries(spec, "groups", 1), (LEFT, top, WIDTH, BOTTOM - top))


def compose(slide, spec, dims):
    kind = spec.get("kind") if isinstance(spec, dict) else None
    if not isinstance(kind, str) or kind not in FIELDS:
        raise ValueError("standard.kind 请选择 " + "、".join(FIELDS))
    require_map(spec, "standard", {"kind", "title", "subtitle"} | FIELDS[kind])
    title = get_text(spec, "title", True)
    canvas = ReferenceCanvas(slide, dims)
    lines = max(1, canvas.line_count(title, 760, 26))
    title_height = 34 if lines == 1 else 63
    canvas.text("大标题", title, (45, 49, 760, title_height), 26, BLUE, True, role="main")
    top = TOP + title_height - 34
    subtitle = get_text(spec, "subtitle")
    if subtitle:
        canvas.text("副标题", subtitle, (LEFT, top - 5, WIDTH, 25))
        top += 29
    author = {"columns": columns, "text_figure": text_figure, "framework": framework, "outcomes": outcomes,
              "schedule": schedule, "team": team, "evidence": evidence, "text": text}[kind]
    author(canvas, spec, top)
    labels = {"columns": "双栏说明", "text_figure": "左文右图", "framework": "研究框架",
              "outcomes": "成果转化", "schedule": "计划安排", "team": "基础与团队",
              "evidence": "研究证据", "text": "分组说明"}
    return canvas, {"kind": kind, "label": labels[kind], "title": title,
                    "density": "密" if kind in {"schedule", "team"} else "适中"}
