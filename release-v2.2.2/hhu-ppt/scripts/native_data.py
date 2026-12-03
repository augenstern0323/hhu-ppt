"""Create editable PowerPoint data objects and expose their package parts."""

import csv
from io import BytesIO
import math

from lxml import etree as ET


P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
EMU_CM = 360000


def number(value, name, csv_value=False):
    if csv_value:
        try:
            value = float(value)
        except (ValueError, TypeError):
            value = None
    try:
        finite = type(value) in (int, float) and math.isfinite(value)
    except OverflowError:
        finite = False
    if not finite:
        raise ValueError(f"{name} 必须是有限数字")
    return value


def label(value, name, allow_blank=False):
    if not isinstance(value, str) or (not allow_blank and not value.strip()):
        raise ValueError(f"{name} 必须是{'文字' if allow_blank else '非空文字'}")
    return value


def validate_keys(item, name, keys):
    if not isinstance(item, dict) or (item.keys() - keys):
        raise ValueError(f"{name} 必须是 JSON 对象，可用字段：{'、'.join(sorted(keys))}")


def csv_rows(path, source_dir):
    name = label(path, "csv")
    try:
        with (source_dir / name).open(encoding="utf-8-sig", newline="") as stream:
            rows = list(csv.reader(stream, strict=True))
    except csv.Error as exc:
        raise ValueError(f"CSV 格式错误：{name}（{exc}）") from exc
    if len(rows) < 2 or not rows[0] or any(not key.strip() for key in rows[0]):
        raise ValueError(f"CSV 需要带列名的表头及至少一行数据：{name}")
    if len(set(rows[0])) != len(rows[0]) or any(len(row) != len(rows[0]) for row in rows[1:]):
        raise ValueError(f"CSV 列名重复或数据列数不一致：{name}")
    return rows


def chart_data(spec, source_dir):
    entries = spec.get("series")
    if not isinstance(entries, list) or not entries:
        raise ValueError("图表需要至少一条 series")
    using_csv = "csv" in spec
    if using_csv:
        if "categories" in spec:
            raise ValueError("csv 模式使用 category_column")
        header, *data = csv_rows(spec["csv"], source_dir)
        columns = dict(zip(header, zip(*data)))
        category = label(spec.get("category_column"), "category_column")
        if category not in columns:
            raise ValueError(f"CSV 没有类别列 {category!r}")
        categories = list(columns[category])
    else:
        if "category_column" in spec:
            raise ValueError("内联模式使用 categories")
        raw = spec.get("categories")
        if not isinstance(raw, list) or not raw:
            raise ValueError("图表需要非空 categories 数组")
        categories = [str(number(item, "类别")) if type(item) in (int, float) else label(item, "类别") for item in raw]
    if any(not text.strip() for text in categories):
        raise ValueError("图表类别不可留空")

    series = []
    for entry in entries:
        if using_csv:
            validate_keys(entry, "CSV series", {"name", "column", "error_column"})
            column = label(entry.get("column"), "column")
            error_column = entry.get("error_column")
            if error_column is not None:
                error_column = label(error_column, "error_column")
            if column not in columns or (error_column is not None and error_column not in columns):
                raise ValueError(f"CSV 找不到数据列或误差列：{column!r}、{error_column!r}")
            name = label(entry.get("name", column), "series.name")
            values = columns[column]
            errs = columns[error_column] if error_column is not None else None
        else:
            validate_keys(entry, "内联 series", {"name", "values", "error"})
            name = label(entry.get("name"), "series.name")
            values, errs = entry.get("values"), entry.get("error")
            if not isinstance(values, list) or (errs is not None and not isinstance(errs, list)):
                raise ValueError("series.values 和可选的 series.error 必须是数组")
        if len(values) != len(categories) or (errs is not None and len(errs) != len(categories)):
            raise ValueError(f"{name} 的数据与类别数量不一致")
        values = [number(value, name, using_csv) for value in values]
        if errs is not None:
            errs = [number(value, f"{name} 的误差", using_csv) for value in errs]
            if any(value < 0 for value in errs):
                raise ValueError(f"{name} 的误差量必须为非负数")
        series.append((name, values, errs))
    if len({series_name for series_name, _, _ in series}) != len(series):
        raise ValueError("图表系列名称不能重复")
    return categories, series


def table_data(spec, source_dir):
    if "csv" in spec:
        if "headers" in spec or "rows" in spec:
            raise ValueError("表格在 csv 和 headers/rows 中选一种")
        header, *rows = csv_rows(spec["csv"], source_dir)
    else:
        header, rows = spec.get("headers"), spec.get("rows")
        if not isinstance(header, list) or not header or not isinstance(rows, list) or not rows:
            raise ValueError("表格需要非空 headers 和 rows 数组")
        if any(not isinstance(row, list) or len(row) != len(header) for row in rows):
            raise ValueError("表格数据行的列数须与 headers 相同")
    header = [label(cell, "表头") for cell in header]
    body = [[label(cell, "表格值", allow_blank=True) if isinstance(cell, str) else str(number(cell, "表格值"))
             for cell in row] for row in rows]
    return [header, *body]


def rectangle(raw, dims):
    if not isinstance(raw, list) or len(raw) != 4:
        raise ValueError("box_cm 需要 [左, 上, 宽, 高]")
    x, y, w, h = [round(number(value, "box_cm") * EMU_CM) for value in raw]
    if min(x, y) < 0 or min(w, h) <= 0 or x + w > dims[0] or y + h > dims[1]:
        raise ValueError("box_cm 超出页面或宽高无效")
    return x, y, w, h


def note_for(spec):
    unit = label(spec["unit"], "unit") if "unit" in spec else ""
    source = label(spec["source"], "source") if "source" in spec else ""
    n = spec.get("n")
    if n is not None and (type(n) is not int or n <= 0):
        raise ValueError("n 必须是正整数")
    error_note = label(spec["error_note"], "error_note") if "error_note" in spec else ""
    return unit, "　".join(filter(None, [f"n = {n}" if n else "", error_note, f"来源：{source}" if source else ""]))


def set_typeface(properties, font, east_asian=None):
    for lang, typeface in (("latin", font), ("ea", east_asian or font)):
        face = properties.find(A + lang)
        if face is None:
            face = ET.SubElement(properties, A + lang)
        face.set("typeface", typeface)


def color_axis(axis, font, color, size=11):
    from pptx.dml.color import RGBColor
    from pptx.util import Pt

    tick_font = axis.tick_labels.font
    tick_font.name = font
    tick_font.size = Pt(size)
    tick_font.color.rgb = RGBColor.from_string(color)
    set_typeface(tick_font._element, font)


def add_error_bars(ser, values, formula):
    bars = ET.Element(C + "errBars")
    for name, val in (("errDir", "y"), ("errBarType", "both"), ("errValType", "cust")):
        ET.SubElement(bars, C + name, val=val)
    for sign in ("plus", "minus"):
        reference = ET.SubElement(ET.SubElement(bars, C + sign), C + "numRef")
        ET.SubElement(reference, C + "f").text = formula
        data = ET.SubElement(reference, C + "numCache")
        ET.SubElement(data, C + "formatCode").text = "General"
        ET.SubElement(data, C + "ptCount", val=str(len(values)))
        for index, value in enumerate(values):
            ET.SubElement(ET.SubElement(data, C + "pt", idx=str(index)), C + "v").text = str(value)
    ser.insert(ser.index(ser.find(C + "cat")), bars)


def chart_workbook(categories, entries):
    """Use the category ranges emitted by python-pptx and keep labels literal."""
    from xlsxwriter import Workbook
    from xlsxwriter.utility import xl_col_to_name

    output = BytesIO()
    formulas = {}
    with Workbook(output, {"in_memory": True}) as workbook:
        sheet = workbook.add_worksheet("Sheet1")
        sheet.write_string(0, 0, "Category")
        for row, text in enumerate(categories, 1):
            sheet.write_string(row, 0, text)
        for index, (name, values, errors) in enumerate(entries):
            column = index + 1
            sheet.write_string(0, column, name)
            sheet.write_column(1, column, values)
            if errors is not None:
                target = column + len(entries)
                sheet.write_string(0, target, name + " error")
                sheet.write_column(1, target, errors)
                letter = xl_col_to_name(target)
                formulas[index] = f"Sheet1!${letter}$2:${letter}${len(errors) + 1}"
    return output.getvalue(), formulas


def set_label_flags(node, show_value, show_series):
    for field, active in (("showLegendKey", False), ("showVal", show_value),
                          ("showCatName", False), ("showSerName", show_series),
                          ("showPercent", False), ("showBubbleSize", False)):
        ET.SubElement(node, C + field, val=str(int(active)))


def point_label(series, index, count, pos, series_name, font, separator):
    labels = ET.Element(C + "dLbls")
    for point in range(count):
        label = ET.SubElement(labels, C + "dLbl")
        ET.SubElement(label, C + "idx", val=str(point))
        if point != index:
            ET.SubElement(label, C + "delete", val="1")
            continue
        tx = ET.SubElement(label, C + "txPr")
        ET.SubElement(tx, A + "bodyPr")
        ET.SubElement(tx, A + "lstStyle")
        area = ET.SubElement(ET.SubElement(ET.SubElement(tx, A + "p"), A + "pPr"), A + "defRPr", sz="1150")
        set_typeface(area, font)
        ET.SubElement(label, C + "dLblPos", val=pos)
        set_label_flags(label, True, series_name)
        if series_name:
            ET.SubElement(label, C + "separator").text = separator
    set_label_flags(labels, False, False)
    next_child = next(child for child in series if child.tag in (C + "trendline", C + "errBars", C + "cat"))
    series.insert(series.index(next_child), labels)


def make_chart(slide, kind, box, unit, when, palette, highlight, direct_names):
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE
    from pptx.util import Pt

    categories, entries = when
    data = CategoryChartData()
    data.categories = categories
    for name, values, _ in entries:
        data.add_series(name, values)
    workbook, formulas = chart_workbook(categories, entries)
    chart_kind = XL_CHART_TYPE.LINE_MARKERS if kind == "line" else XL_CHART_TYPE.COLUMN_CLUSTERED
    frame = slide.shapes.add_chart(chart_kind, *box, data)
    chart = frame.chart
    font, colors = palette["font"], palette["series"]
    academic = palette.get("academic", False)
    separator = "：" if palette.get("minimal") else " "
    chart.has_legend = len(entries) > 1 and not (highlight is not None and direct_names)
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = font
        chart.legend.font.size = Pt(12 if academic else 10)
        set_typeface(chart.legend.font._element, font)
    color_axis(chart.category_axis, font, palette["ink"], 13 if academic else 11)
    color_axis(chart.value_axis, font, palette["ink"], 13 if academic else 11)
    if academic:
        line = chart.value_axis.major_gridlines.format.line
        line.color.rgb = RGBColor.from_string(palette["gridline"])
        line.width = Pt(0.55)
    if unit:
        axis_title = chart.value_axis.axis_title.text_frame
        axis_title.text = unit
        run_font = axis_title.paragraphs[0].runs[0].font
        run_font.name = font
        run_font.size = Pt(12 if academic else 11)
        set_typeface(run_font._element, font)
    series_xml = chart.part._element.xpath(".//c:ser")
    for i, (series, (_, _, errors)) in enumerate(zip(chart.series, entries)):
        rgb = RGBColor.from_string(colors[i % len(colors)])
        if kind == "line":
            series.format.line.color.rgb = rgb
            series.format.line.width = Pt(2.2)
            series.marker.style = [XL_MARKER_STYLE.CIRCLE, XL_MARKER_STYLE.SQUARE,
                                   XL_MARKER_STYLE.DIAMOND, XL_MARKER_STYLE.TRIANGLE][i % 4]
            series.marker.size = 6
            series.marker.format.fill.solid()
            series.marker.format.fill.fore_color.rgb = rgb
            series.marker.format.line.color.rgb = rgb
        else:
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = rgb
        if errors is not None:
            add_error_bars(series_xml[i], errors, formulas[i])
        if highlight is not None:
            pos = ("t" if i % 2 == 0 else "b") if kind == "line" else "outEnd"
            point_label(series_xml[i], highlight - 1, len(categories), pos, direct_names, font, separator)
    return frame, workbook


def set_table_row_rules(cell, color, above, below):
    properties = cell._tc.get_or_add_tcPr()
    for index, (name, visible) in enumerate((("lnL", False), ("lnR", False), ("lnT", above), ("lnB", below))):
        line = ET.Element(A + name, w="6350")
        properties.insert(index, line)
        if visible:
            fill = ET.SubElement(line, A + "solidFill")
            ET.SubElement(fill, A + "srgbClr", val=color)
        else:
            ET.SubElement(line, A + "noFill")


def make_table(slide, rows, box, palette):
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Pt

    frame = slide.shapes.add_table(len(rows), len(rows[0]), *box)
    header = RGBColor.from_string(palette["series"][0])
    ink = RGBColor.from_string(palette["ink"])
    stripe = RGBColor.from_string(palette["stripe"])
    white = RGBColor.from_string("FFFFFF")
    academic = palette.get("academic", False)
    minimal = palette.get("minimal", False)
    header_ink = RGBColor.from_string(palette["muted"]) if minimal else white
    header_size, body_size = (15, 16.5) if minimal else (14, 13) if academic else (12, 11)
    numeric = {j for j in range(1, len(rows[0])) if all(not row[j] or is_number_like(row[j]) for row in rows[1:])}
    if academic and len(rows[0]) > 1:
        # Leave room for longer row labels in the first column.
        first_share = min(0.53, max(1 / len(rows[0]), 0.26 if minimal else 0.34))
        first = round(box[2] * first_share)
        other, remainder = divmod(box[2] - first, len(rows[0]) - 1)
        frame.table.columns[0].width = first
        for j in range(1, len(rows[0])):
            frame.table.columns[j].width = other + (j <= remainder)
    # Explicit fills keep the data ink and header independent of installed table styles.
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            cell = frame.table.cell(i, j)
            cell.text = value
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if minimal:
                cell.fill.fore_color.rgb = white
                set_table_row_rules(cell, palette["gridline"], i > 0, i < len(rows) - 1)
            else:
                cell.fill.fore_color.rgb = header if i == 0 else stripe if i % 2 else white
            cell.text_frame.word_wrap = True
            for para in cell.text_frame.paragraphs:
                if academic and j in numeric:
                    para.alignment = PP_ALIGN.RIGHT
                for run in para.runs:
                    run.font.name = palette["font"]
                    run.font.size = Pt(header_size if i == 0 else body_size)
                    run.font.bold = i == 0
                    run.font.color.rgb = header_ink if i == 0 else ink
                    set_typeface(run.font._element, palette["font"])
    return frame


def is_number_like(value):
    try:
        float(value.replace(",", "").replace("%", ""))
        return True
    except ValueError:
        return False


def reference_table(slide, rows, box, spec, palette):
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Pt
    from academic_layout import glyph_width

    count = len(rows[0])
    weights = spec.get("column_widths", [1] * count)
    if (not isinstance(weights, list) or len(weights) != count
            or any(type(v) not in (int, float) or not math.isfinite(v) or v <= 0 for v in weights)):
        raise ValueError("column_widths 需要与表头同列数的正数比例")
    header_size = spec.get("header_size", 14)
    if type(header_size) not in (int, float) or not 12 <= header_size <= 16:
        raise ValueError("header_size 需要在 12 至 16 pt 之间")
    widths = [round(box[2] * v / sum(weights)) for v in weights]
    widths[-1] += box[2] - sum(widths)
    if min(widths) < Pt(28):
        raise ValueError("表列过窄，请调整列宽或拆表")
    heights = []
    for i, row in enumerate(rows):
        size = 14 if i else header_size
        lines = max(sum(max(1, math.ceil(glyph_width(line) * size / (w / Pt(1) - 12)))
                        for line in value.split("\n")) for value, w in zip(row, widths))
        heights.append(Pt(max(28, lines * size * 1.24 + 8)))
    if sum(heights) > box[3]:
        raise ValueError("表格须在 14 pt 下完整显示，请减少每页行数或增大表格区域")
    table_frame = slide.shapes.add_table(len(rows), count, *box)
    grid = table_frame.table
    for column, width in zip(grid.columns, widths):
        column.width = width
    spare, remainder = divmod(box[3] - sum(heights), len(rows) - 1)
    for i, (row, height) in enumerate(zip(rows, heights)):
        grid.rows[i].height = height + (spare + (i <= remainder) if i else 0)
        for j, text in enumerate(row):
            cell = grid.cell(i, j)
            cell.text = text
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_top = cell.margin_bottom = Pt(3)
            cell.margin_left = cell.margin_right = Pt(5)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string("FFFFFF" if i else palette["series"][0])
            set_table_row_rules(cell, palette["gridline"], i > 0, True)
            cell.text_frame.word_wrap = True
            for paragraph in cell.text_frame.paragraphs:
                paragraph.alignment = PP_ALIGN.LEFT
                paragraph.line_spacing = 1.15
                for run in paragraph.runs:
                    run.font.name = palette["font"]
                    run.font.size = Pt(14 if i else header_size)
                    run.font.bold = i == 0
                    run.font.color.rgb = RGBColor.from_string(palette["ink"] if i else "FFFFFF")
                    set_typeface(run.font._element, palette["font"], "宋体")
    return table_frame


def build_native(spec, palette, source_dir, dims):
    common = {"type", "box_cm", "unit", "n", "source"}
    if not isinstance(spec, dict):
        raise ValueError("data_objects 的每一项须为 JSON 对象")
    kind = spec.get("type")
    if kind not in ("line", "column", "table"):
        raise ValueError("data_objects.type 支持 line、column、table")
    meaningful = {"csv", "headers", "rows"} if kind == "table" else {
        "csv", "categories", "category_column", "series", "error_note", "highlight_category", "direct_series_names"
    }
    reference = palette.get("reference", False)
    if reference and kind == "table":
        meaningful |= {"column_widths", "header_size"}
    validate_keys(spec, f"{kind} 数据对象", common | meaningful)
    box = rectangle(spec.get("box_cm"), dims)
    unit, caption = note_for(spec)
    try:
        import pptx
        from pptx.dml.color import RGBColor
        from pptx.util import Pt
    except ImportError as exc:
        raise ValueError("可编辑图表和表格需要 python-pptx（含 XlsxWriter）") from exc
    work = pptx.Presentation()
    slide = work.slides.add_slide(work.slide_layouts[6])
    x, y, w, h = box
    if kind == "table" and unit:
        caption = f"单位：{unit}" + ("　" + caption if caption else "")
    note_height = round(0.75 * EMU_CM) if caption else 0
    if h <= note_height:
        raise ValueError("数据对象区域高度不足以容纳内容与图注")
    content_box = (x, y, w, h - note_height)
    if kind == "table":
        rows = table_data(spec, source_dir)
        if palette.get("academic") and not reference:
            h = min(h, note_height + round(1.22 * EMU_CM * len(rows)))
            content_box = (x, y, w, h - note_height)
        frame = (reference_table(slide, rows, content_box, spec, palette) if reference
                 else make_table(slide, rows, content_box, palette))
        chart = None
    else:
        data = chart_data(spec, source_dir)
        if any(errs is not None for _, _, errs in data[1]) and not spec.get("error_note"):
            raise ValueError("使用误差线时请填 error_note，注明 SD、SE 或置信区间")
        highlight = spec.get("highlight_category")
        direct = spec.get("direct_series_names", False)
        if highlight is not None and (type(highlight) is not int or not 1 <= highlight <= len(data[0])):
            raise ValueError("highlight_category 必须是类别列表中从 1 开始的序号")
        if type(direct) is not bool or (direct and highlight is None):
            raise ValueError("direct_series_names 为布尔值，开启时需要 highlight_category")
        frame, workbook = make_chart(slide, kind, content_box, unit, data, palette, highlight, direct)
        chart = frame.chart.part
        if reference:
            for face in chart._element.iter(A + "ea"):
                face.set("typeface", "宋体")
        rel, = chart.rels.values()
        chart = chart.blob, rel.rId, workbook
    objects = [ET.fromstring(frame._element.xml.encode())]
    if caption:
        note = slide.shapes.add_textbox(x, y + h - note_height, w, note_height)
        note.text_frame.word_wrap = True
        note.text_frame.text = caption
        note.text_frame.margin_top = 0
        note.text_frame.margin_bottom = 0
        for para in note.text_frame.paragraphs:
            for run in para.runs:
                run.font.name = palette["font"]
                run.font.size = Pt(10)
                run.font.color.rgb = RGBColor.from_string(palette["ink"])
                set_typeface(run.font._element, palette["font"], "宋体" if reference else None)
        objects.append(ET.fromstring(note._element.xml.encode()))
    return objects, chart, box
