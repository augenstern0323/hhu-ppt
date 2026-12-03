#!/usr/bin/env python3
"""Fill native Hohai University PowerPoint templates from a JSON specification."""

import argparse
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
from itertools import combinations
import json
import math
import os
from pathlib import Path
import posixpath
import re
import shutil
import sys
import tempfile
import unicodedata
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

try:
    from lxml import etree as ET
    from PIL import Image, ImageOps
except ImportError as exc:
    raise SystemExit("缺少构建依赖。请使用已带库的 Python，或安装 lxml 和 Pillow。") from exc

from semantic import expand_slide, parse_sections
from native_data import C, build_native
from review import SAMPLE, issue, review_deck
from minimal_layout import compose_minimal
from reference_layout import STYLE as REFERENCE_STYLE, compose as compose_reference, from_legacy


ROOT = Path(__file__).resolve().parents[1]
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R_URI = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
R = "{" + R_URI + "}"
PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
ASVG_URI = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
PRES = "ppt/presentation.xml"
TYPES = "[Content_Types].xml"
EMU_CM, EMU_PT = 360000, 12700
FOOTER_TYPES = {"dt", "ftr", "sldNum", "hdr"}
TEXT_TYPES = {"title", "ctrTitle", "subTitle", "body", "obj", "vertTitle", "vertBody"}
PROMPT = re.compile(
    r"^\s*(?:[\[【]\s*|\d{1,2}[、.]?\s*)?"
    r"(?:在此输入|输\s*入|这里说明图片|汇报人\s*[：:]|汇报日期\s*[：:]"
    r"|建议[：:]|关键词\s*$|分项标题\s*$|[xX]{2,}(?:\.[xX]+)*\s*$)"
)
XML_PARSER = ET.XMLParser(resolve_entities=False, no_network=True)


def read_json(path):
    with path.open(encoding="utf-8-sig") as stream:
        return json.load(stream)


def xml(blob):
    return ET.fromstring(blob, parser=XML_PARSER)


def xml_bytes(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def relation_file(owner):
    folder, name = posixpath.split(owner)
    return posixpath.join(folder, "_rels", name + ".rels")


def target_path(owner, target):
    if target.startswith("/"):
        return target[1:]
    return posixpath.normpath(posixpath.join(posixpath.dirname(owner), target))


def relation_set():
    return ET.Element(PKG + "Relationships", nsmap={None: PKG[1:-1]})


def add_relation(rels, owner, target, kind):
    ids = {item.get("Id") for item in rels}
    n = 1
    while f"rId{n}" in ids:
        n += 1
    rid = f"rId{n}"
    ET.SubElement(rels, PKG + "Relationship", Id=rid, Type=R_URI + "/" + kind,
                  Target=posixpath.relpath(target, posixpath.dirname(owner)))
    return rid


def set_content_type(types, member, content_type, kind="Override"):
    key = "PartName" if kind == "Override" else "Extension"
    value = "/" + member if kind == "Override" else member
    for node in types.findall(CT + kind):
        if node.get(key) == value:
            return
    ET.SubElement(types, CT + kind, {key: value, "ContentType": content_type})


def typed_map(value, where, allowed=None):
    if not isinstance(value, dict):
        raise ValueError(f"{where} 必须是 JSON 对象")
    if allowed is not None and (extra := sorted(set(value) - allowed)):
        raise ValueError(f"{where} 含未知字段：{', '.join(extra)}")
    return value


def decimal(value, name):
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        raise ValueError(f"{name} 必须是有限数字")
    return value


def numeric_key(key):
    if not re.fullmatch(r"0|[1-9][0-9]*", key):
        raise ValueError(f"编号必须是十进制整数字符串：{key!r}")
    return int(key)


def shape_id(shape):
    for child in shape:
        meta = child.find(P + "cNvPr")
        if meta is not None:
            return int(meta.get("id"))
    return None


def slide_tree(slide):
    return slide.find(f"{P}cSld/{P}spTree")


def slide_units(tree):
    return {sid: node for node in tree.iter() if (sid := shape_id(node)) is not None}


def append_unit(tree, unit):
    ext_list = tree.find(P + "extLst")
    tree.insert(tree.index(ext_list) if ext_list is not None else len(tree), unit)


def placeholder(shape):
    for child in shape:
        ph = child.find(f"{P}nvPr/{P}ph")
        if ph is not None:
            return int(ph.get("idx", 0)), ph.get("type", "obj")
    return None


def text_shapes(container):
    for child in container:
        if child.tag == P + "grpSp":
            yield from text_shapes(child)
        elif ET.QName(child).localname == "AlternateContent" and len(child):
            yield from text_shapes(child[0])
        elif child.find(P + "txBody") is not None:
            yield child


def paragraph_text(paragraph):
    return "".join("\v" if node.tag == A + "br" else node.text or ""
                   for node in paragraph.iter() if node.tag in (A + "br", A + "t"))


def par_replace(paragraph, text):
    """Preserve paragraph properties and use the first source run as the new style."""
    style = next((node.find(A + "rPr") for node in paragraph
                  if node.tag in (A + "r", A + "fld") and node.find(A + "rPr") is not None), None)
    end = paragraph.find(A + "endParaRPr")
    if style is None:
        style = end
    style = deepcopy(style)
    for node in list(paragraph):
        if node.tag in (A + "r", A + "br", A + "fld"):
            paragraph.remove(node)
    at = paragraph.index(end) if end is not None else len(paragraph)
    for i, line in enumerate(text.split("\v")):
        if i:
            paragraph.insert(at, ET.Element(A + "br"))
            at += 1
        if line:
            run = ET.Element(A + "r")
            if style is not None:
                props = deepcopy(style)
                props.tag = A + "rPr"
                # A sample's hyperlink spans should never propagate to new text.
                for hyperlink in list(props):
                    if hyperlink.tag in (A + "hlinkClick", A + "hlinkMouseOver"):
                        props.remove(hyperlink)
                run.append(props)
            ET.SubElement(run, A + "t").text = line
            paragraph.insert(at, run)
            at += 1


def normalize_text(value):
    return value.replace("\r\n", "\n").replace("\r", "\n")


def replace_fragments(paragraphs, replacements):
    replacements = typed_map(replacements, "replace")
    if not replacements or any(not key or not isinstance(value, str)
                               or any(c in key + value for c in "\r\n\v")
                               for key, value in replacements.items()):
        raise ValueError("replace 需要非空原文与字符串值，且每项须在同一行")
    pattern = re.compile("|".join(re.escape(key) for key in sorted(replacements, key=len, reverse=True)))
    found = set()
    for paragraph in paragraphs:
        spans, chunks = [], []
        offset = 0
        for node in paragraph.iter():
            if node.tag == A + "br":
                chunks.append("\v")
                offset += 1
            elif node.tag == A + "t" and node.text:
                chunks.append(node.text)
                stop = offset + len(node.text)
                spans.append((offset, stop, node))
                offset = stop
        for match in reversed(list(pattern.finditer("".join(chunks)))):
            found.add(match[0])
            start, end = match.span()
            touched = [(left, right, node) for left, right, node in spans if left < end and right > start]
            for index, (left, right, node) in enumerate(touched):
                text = node.text or ""
                prefix = text[:max(0, start - left)]
                suffix = text[min(right, end) - left:]
                node.text = prefix + (replacements[match[0]] if index == 0 else "") + suffix
    if missing := sorted(replacements.keys() - found):
        raise ValueError(f"replace 未找到原文字段 {missing}")


def update_text(body, value, keep_sample):
    orig = body.findall(A + "p")
    if not orig:
        orig = [ET.SubElement(body, A + "p")]
    if isinstance(value, dict):
        typed_map(value, "文本替换", {"replace"})
        replace_fragments(orig, value.get("replace"))
        return
    if value is None:
        values = [""]
    elif isinstance(value, str):
        text = normalize_text(value)
        values = [text.replace("\n", "\v")] if len(orig) == 1 else text.split("\n")
    elif isinstance(value, list) and all(v is None or isinstance(v, str) for v in value):
        values = [normalize_text(v).replace("\n", "\v") if v is not None else None for v in value]
    else:
        raise ValueError("文本值必须为字符串、null、段落数组或 replace 对象")
    original_styles = [deepcopy(p) for p in orig]
    for index in range(max(len(values), len(orig))):
        if index >= len(orig):
            para = deepcopy(original_styles[-1])
            body.append(para)
        else:
            para = orig[index]
        text = values[index] if index < len(values) else ""
        if text is None:
            if index >= len(orig) or (not keep_sample and PROMPT.search(paragraph_text(para))):
                par_replace(para, "")
        else:
            par_replace(para, text)


def estimate_width(line):
    width = 0.0
    for char in line:
        if unicodedata.combining(char):
            continue
        if char == "\t":
            width += 2.0
        elif char.isspace():
            width += 0.32
        elif unicodedata.east_asian_width(char) in ("F", "W"):
            width += 1.0
        elif char in "WMB@%":
            width += 0.88
        elif char in "ilI.,'!:;|":
            width += 0.30
        else:
            width += 0.58
    return width


def fit_text(body, dimensions, minimum_scale):
    """Enable wrapping plus DrawingML autofit. Return a warning if the estimate is tight."""
    if not any(paragraph_text(p).strip() for p in body.findall(A + "p")):
        return False
    props = body.find(A + "bodyPr")
    if props is None:
        props = ET.Element(A + "bodyPr")
        body.insert(0, props)
    props.set("wrap", "square")
    for child in list(props):
        if child.tag in (A + "spAutoFit", A + "noAutofit", A + "normAutofit"):
            props.remove(child)
    auto = ET.Element(A + "normAutofit")
    warp = props.find(A + "prstTxWarp")
    props.insert(props.index(warp) + 1 if warp is not None else 0, auto)
    if not dimensions or props.get("vert", "horz") != "horz":
        return False
    w, h = dimensions
    w = (w - int(props.get("lIns", "91440")) - int(props.get("rIns", "91440"))) / EMU_PT
    h = (h - int(props.get("tIns", "45720")) - int(props.get("bIns", "45720"))) / EMU_PT
    if w <= 0 or h <= 0:
        return True
    paragraphs = []
    for p in body.findall(A + "p"):
        line = paragraph_text(p)
        if not line.strip():
            continue
        sizes = [int(k.get("sz")) / 100 for k in p.iter()
                 if k.get("sz") and k.tag in (A + "rPr", A + "defRPr", A + "endParaRPr")]
        if not sizes:
            # The effective size is inherited from a native layout/master.
            return False
        ppr = p.find(A + "pPr")
        inset = 0 if ppr is None else max(0, int(ppr.get("marL", 0))) / EMU_PT
        paragraphs.append((line, max(sizes), max(1, w - inset)))
    def used_height(scale):
        return sum(size * scale * 1.12 * sum(max(1, math.ceil(estimate_width(line) * size * scale / width))
                                              for line in text.split("\v"))
                   for text, size, width in paragraphs)
    scale = 1.0
    while scale > minimum_scale and used_height(scale) > h:
        scale = max(minimum_scale, round(scale - 0.05, 3))
    if scale < 1:
        auto.set("fontScale", str(round(scale * 100000)))
    return used_height(scale) > h


def blank_slide(layout, fields):
    """Create a slide bound to a native layout with only the requested placeholders."""
    slide = ET.Element(P + "sld", nsmap={"p": P[1:-1], "a": A[1:-1], "r": R_URI})
    data = ET.SubElement(slide, P + "cSld")
    tree = ET.SubElement(data, P + "spTree")
    layout_tree = layout.find(f"{P}cSld/{P}spTree")
    for base in (P + "nvGrpSpPr", P + "grpSpPr"):
        tree.append(deepcopy(layout_tree.find(base)))
    for shape in text_shapes(layout_tree):
        ph = placeholder(shape)
        if not ph or str(ph[0]) not in fields or ph[1] in FOOTER_TYPES or ph[1] not in TEXT_TYPES:
            continue
        clone = deepcopy(shape)
        body = clone.find(P + "txBody")
        for node in list(body):
            if node.tag == A + "p":
                body.remove(node)
        ET.SubElement(body, A + "p")
        tree.append(clone)
    color = ET.SubElement(slide, P + "clrMapOvr")
    ET.SubElement(color, A + "masterClrMapping")
    return slide


def shape_dimensions(shape, catalog_row):
    bbox = catalog_row.get("bbox_cm")
    if bbox and catalog_row.get("group_path"):
        # A group's coordinate space can be orders of magnitude smaller than its slide footprint.
        return [n * EMU_CM for n in bbox[2:]]
    pr = shape.find(f"{P}spPr/{A}xfrm/{A}ext")
    if pr is not None:
        return int(pr.get("cx")), int(pr.get("cy"))
    return [n * EMU_CM for n in bbox[2:]] if bbox else None


def fill_slide(slide, record, options, minimum_scale, label, audit=None):
    keep = options.get("keep_sample_text", False)
    by_id = {numeric_key(k): v for k, v in typed_map(options.get("shapes", {}), label + ".shapes").items()}
    by_idx = {numeric_key(k): v for k, v in typed_map(options.get("placeholders", {}), label + ".placeholders").items()}
    rows = {row["shape_id"]: row for row in record["shapes"]}
    hit_id, hit_idx = set(), set()
    notes = []
    for shape in text_shapes(slide.find(f"{P}cSld/{P}spTree")):
        sid = shape_id(shape)
        ph = placeholder(shape)
        idx = ph[0] if ph else None
        body = shape.find(P + "txBody")
        if sid in by_id and idx in by_idx:
            raise ValueError(f"{label} 同一形状同时由 shapes 和 placeholders 指定：{sid}")
        if sid in by_id:
            value = by_id[sid]
            hit_id.add(sid)
        elif idx in by_idx and ph[1] in TEXT_TYPES:
            value = by_idx[idx]
            hit_idx.add(idx)
        else:
            if not keep:
                for p in body.findall(A + "p"):
                    if PROMPT.search(paragraph_text(p)):
                        par_replace(p, "")
            continue
        update_text(body, value, keep)
        if fit_text(body, shape_dimensions(shape, rows.get(sid, {})), minimum_scale):
            notes.append(f"{label} 的文字框 {sid} 可能超出可用高度，请打开成稿核对")
            if audit is not None:
                issue(audit, "overflow", "文字可能超出可用高度。可缩短文案、拆页或扩大文字框。", sid)
        if audit is not None:
            for p in body.findall(A + "p"):
                text = paragraph_text(p).strip()
                if text:
                    audit["probes"].append({"shape": sid, "text": text})
    if extra := sorted(by_id.keys() - hit_id):
        raise ValueError(f"{label} 找不到可编辑文字形状 {extra}")
    if extra := sorted(by_idx.keys() - hit_idx):
        raise ValueError(f"{label} 找不到对应的文字占位符 {extra}，请核对版式")
    return notes


def picture_box(icon, natural, slide_dims):
    x = decimal(icon.get("x_cm"), "x_cm") * EMU_CM
    y = decimal(icon.get("y_cm"), "y_cm") * EMU_CM
    width = decimal(icon["width_cm"], "width_cm") * EMU_CM if "width_cm" in icon else None
    height = decimal(icon["height_cm"], "height_cm") * EMU_CM if "height_cm" in icon else None
    fit = icon.get("fit", "contain")
    if fit not in ("contain", "stretch"):
        raise ValueError("fit 必须为 contain 或 stretch")
    if width is None and height is None:
        raise ValueError("图标至少需要 width_cm 或 height_cm")
    if (width is not None and width <= 0) or (height is not None and height <= 0):
        raise ValueError("图标宽高必须大于零")
    ratio = natural[0] / natural[1]
    if width is None:
        width = height * ratio
    elif height is None:
        height = width / ratio
    elif fit == "contain":
        actual_width = min(width, height * ratio)
        actual_height = actual_width / ratio
        x += (width - actual_width) / 2
        y += (height - actual_height) / 2
        width, height = actual_width, actual_height
    x, y, width, height = [round(n) for n in (x, y, width, height)]
    if x < 0 or y < 0 or width <= 0 or height <= 0 or x + width > slide_dims[0] or y + height > slide_dims[1]:
        raise ValueError("图标实际外框超出页面或小于 1 EMU")
    return x, y, width, height


def embed_picture(tree, sid, description, box, raster_rid, svg_rid):
    pic = ET.Element(P + "pic")
    append_unit(tree, pic)
    nv = ET.SubElement(pic, P + "nvPicPr")
    ET.SubElement(nv, P + "cNvPr", id=str(sid), name=f"HHU 图标 {sid}", descr=description)
    cnv = ET.SubElement(nv, P + "cNvPicPr")
    ET.SubElement(cnv, A + "picLocks", noChangeAspect="1")
    ET.SubElement(nv, P + "nvPr")
    fill = ET.SubElement(pic, P + "blipFill")
    blip = ET.SubElement(fill, A + "blip", {R + "embed": raster_rid})
    if svg_rid:
        extensions = ET.SubElement(blip, A + "extLst")
        ext = ET.SubElement(extensions, A + "ext", uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
        ET.SubElement(ext, "{" + ASVG_URI + "}svgBlip", {R + "embed": svg_rid}, nsmap={"asvg": ASVG_URI})
    ET.SubElement(ET.SubElement(fill, A + "stretch"), A + "fillRect")
    pr = ET.SubElement(pic, P + "spPr")
    xfrm = ET.SubElement(pr, A + "xfrm")
    x, y, width, height = map(str, box)
    ET.SubElement(xfrm, A + "off", x=x, y=y)
    ET.SubElement(xfrm, A + "ext", cx=width, cy=height)
    ET.SubElement(ET.SubElement(pr, A + "prstGeom", prst="rect"), A + "avLst")


def add_icons(slide, spec, rels, part, added, types, icons, dims):
    if not isinstance(spec, list):
        raise ValueError("icons 必须是数组")
    tree = slide_tree(slide)
    sid = max(int(x.get("id")) for x in tree.iter(P + "cNvPr"))
    objects = []
    for entry in spec:
        icon = typed_map(entry, "图标", {"id", "x_cm", "y_cm", "width_cm", "height_cm", "fit"})
        key = icon.get("id")
        if not isinstance(key, str) or key not in icons:
            raise ValueError(f"图标 ID 未收录：{key!r}")
        files = icons[key]["files"]
        raster_ext = next((ext for ext in ("png", "jpeg", "jpg") if ext in files), None)
        if raster_ext is None:
            raise ValueError(f"图标 {key} 缺少 PNG/JPEG 兼容图")

        def media(ext):
            path = ROOT / "assets" / "icons" / files[ext]
            blob = path.read_bytes()
            digest = sha256(blob).hexdigest()
            dest = f"ppt/media/hhu-{digest}.{ext}"
            added.setdefault(dest, blob)
            mime = "image/svg+xml" if ext == "svg" else "image/png" if ext == "png" else "image/jpeg"
            set_content_type(types, ext, mime, "Default")
            return add_relation(rels, part, dest, "image"), blob

        raster_id, raster = media(raster_ext)
        with Image.open(BytesIO(raster)) as im:
            natural = im.size
        box = picture_box(icon, natural, dims)
        svg_id = media("svg")[0] if "svg" in files else None
        sid += 1
        embed_picture(tree, sid, icons[key].get("label", key), box, raster_id, svg_id)
        objects.append((sid, box, key))
    return objects


def load_picture(path):
    blob = path.read_bytes()
    with Image.open(BytesIO(blob)) as image:
        ext = {"PNG": "png", "JPEG": "jpeg"}.get(image.format)
        natural = ImageOps.exif_transpose(image)
        if not ext or image.size != natural.size or image.getexif().get(274, 1) != 1:
            output = BytesIO()
            natural.convert("RGBA").save(output, format="PNG")
            blob, ext = output.getvalue(), "png"
        return blob, ext, natural.size


def set_insets(node, horizontal, vertical):
    h, v = round(horizontal * 50000), round(vertical * 50000)
    node.attrib.clear()
    for key, value in (("l", h), ("r", h), ("t", v), ("b", v)):
        if value:
            node.set(key, str(value))


def pad_picture(blob, natural, box_ratio, geometry):
    ow, oh = natural
    w, h = max(ow, round(oh * box_ratio)), max(oh, round(ow / box_ratio))
    if geometry == "ellipse":
        w, h = w * math.sqrt(2), h * math.sqrt(2)
    elif geometry.startswith("round"):
        # A rounded frame can clip the corners of a figure even when the aspect ratios match.
        margin = 0.15 * min(w, h)
        padding = max(ow / (w - 2 * margin), oh / (h - 2 * margin), 1)
        w, h = w * padding, h * padding
    if (w, h) == natural:
        return None
    scale = min(1, 5000 / max(w, h))
    canvas_size = max(1, round(w * scale)), max(1, round(h * scale))
    with Image.open(BytesIO(blob)) as original:
        image = original.convert("RGBA")
        if scale < 1:
            image = image.resize((max(1, round(ow * scale)), max(1, round(oh * scale))), Image.Resampling.LANCZOS)
        canvas = Image.new("RGBA", canvas_size)
        canvas.paste(image, tuple((total - content) // 2 for total, content in zip(canvas.size, image.size)))
        buffer = BytesIO()
        canvas.save(buffer, format="PNG")
    return buffer.getvalue()


def replace_pictures(spec, shapes, sid_to_row, source_dir, rels, part, added, types):
    for key, entry in typed_map(spec, "pictures").items():
        sid = numeric_key(key)
        shape = shapes.get(sid)
        if shape is None or shape.tag not in (P + "pic", P + "sp"):
            raise ValueError(f"未找到可替换图片形状 {sid}")
        props = shape.find(P + "spPr")
        fill = shape.find(P + "blipFill") if shape.tag == P + "pic" else props.find(A + "blipFill")
        if fill is None or fill.find(A + "blip") is None:
            raise ValueError(f"形状 {sid} 没有原生图片填充")
        if entry is None:
            shape.getparent().remove(shape)
            continue
        if isinstance(entry, str):
            entry = {"path": entry}
        options = typed_map(entry, f"pictures.{sid}", {"path", "fit", "alt"})
        path, fit, alt = options.get("path"), options.get("fit", "contain"), options.get("alt")
        if not isinstance(path, str) or not path.strip() or fit not in ("contain", "cover") or (
            alt is not None and not isinstance(alt, str)
        ):
            raise ValueError(f"pictures.{sid} 需要路径和 contain/cover，可选 alt 文本")
        width, height = shape_dimensions(shape, sid_to_row.get(sid, {})) or (0, 0)
        if width <= 0 or height <= 0:
            raise ValueError(f"图片形状 {sid} 缺少有效大小")

        blob, ext, natural = load_picture(source_dir / path)
        box_ratio, image_ratio = width / height, natural[0] / natural[1]
        if fit == "contain":
            # LibreOffice ignores DrawingML fillRect insets on picture shapes.
            # Transparent padding keeps the full image and original mask in both renderers.
            geometry = sid_to_row.get(sid, {}).get("geometry") or "rect"
            padded = pad_picture(blob, natural, box_ratio, geometry)
            if padded is not None:
                blob, ext = padded, "png"
        member = f"ppt/media/hhu-{sha256(blob).hexdigest()}.{ext}"
        added.setdefault(member, blob)
        set_content_type(types, ext, "image/jpeg" if ext == "jpeg" else "image/png", "Default")
        blip = fill.find(A + "blip")
        blip.attrib.pop(R + "link", None)
        blip.set(R + "embed", add_relation(rels, part, member, "image"))
        for extension in blip.findall(f"{A}extLst/{A}ext"):
            if extension.find(f"{{{ASVG_URI}}}svgBlip") is not None:
                extension.getparent().remove(extension)
        original_crop = fill.find(A + "srcRect")
        if original_crop is not None:
            fill.remove(original_crop)
        for old in list(fill):
            if old.tag in (A + "tile", A + "stretch"):
                fill.remove(old)
        if fit == "cover":
            crop = ET.SubElement(fill, A + "srcRect")
            set_insets(crop, max(0, 1 - box_ratio / image_ratio), max(0, 1 - image_ratio / box_ratio))
        ET.SubElement(ET.SubElement(fill, A + "stretch"), A + "fillRect")
        if alt is not None:
            meta = shape.find(f"{P}nvPicPr/{P}cNvPr") if shape.tag == P + "pic" else shape.find(f"{P}nvSpPr/{P}cNvPr")
            meta.set("descr", alt)


def prune_replaced_media(slide, rels):
    used = {value for node in slide.iter() for key, value in node.attrib.items() if key.startswith(R)}
    for entry in list(rels):
        if entry.get("Type").endswith("/image") and entry.get("Id") not in used:
            rels.remove(entry)


def add_data_objects(slide, entries, rels, slide_part, altered, types, palette, source_dir, dims, page_number):
    if not isinstance(entries, list):
        raise ValueError("data_objects 必须是数组")
    tree = slide_tree(slide)
    sid = max(int(x.get("id")) for x in tree.iter(P + "cNvPr"))
    boxes = []
    for i, spec in enumerate(entries, 1):
        elements, chart, box = build_native(spec, palette, source_dir, dims)
        if chart is not None:
            chart_blob, chart_rid, xlsx = chart
            basename = f"hhuData{page_number}_{i}"
            chart_part = f"ppt/charts/{basename}.xml"
            workbook = f"ppt/embeddings/{basename}.xlsx"
            elements[0].find(f"{A}graphic/{A}graphicData/{C}chart").set(
                R + "id", add_relation(rels, slide_part, chart_part, "chart"))
            chart_rels = relation_set()
            add_relation(chart_rels, chart_part, workbook, "package")
            chart_rels[0].set("Id", chart_rid)
            altered[chart_part] = chart_blob
            altered[workbook] = xlsx
            altered[relation_file(chart_part)] = xml_bytes(chart_rels)
            set_content_type(types, chart_part, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml")
            set_content_type(types, workbook, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        for element in elements:
            sid += 1
            meta = element.find(f"{P}nvGraphicFramePr/{P}cNvPr")
            if meta is None:
                meta = element.find(f"{P}nvSpPr/{P}cNvPr")
                caption = element.find(P + "txBody")
                if caption is not None:
                    values = [paragraph_text(p) for p in caption.findall(A + "p")]
                    meta.set("descr", " ".join(values))
            meta.set("id", str(sid))
            meta.set("name", f"HHU {spec['type']} {sid}")
            append_unit(tree, element)
        boxes.append((sid - len(elements) + 1, box, None))
    return boxes


def protected_logo_media(icons, template):
    return {media for entry in icons.values() if entry.get("visual_group") == "校徽与校名组合"
            for source in entry["sources"] if source["template"] == template
            for media in source["media"].values()}


def overlaps(box, other):
    x, y, w, h = box
    ox, oy, ow, oh = other
    return max(0, min(x + w, ox + ow) - max(x, ox)) * max(0, min(y + h, oy + oh) - max(y, oy))


def audit_slide(audit, slide, rows, logo_ids, objects, icons, palette, dims, options):
    existing_text = {}
    existing_shapes = slide_units(slide_tree(slide))
    for shape in text_shapes(slide_tree(slide)):
        sid = shape_id(shape)
        text = [paragraph_text(p).strip() for p in shape.find(P + "txBody").findall(A + "p")]
        filled = [s for s in text if s]
        if sid in rows and filled and rows[sid].get("bbox_cm"):
            existing_text[sid] = rows[sid]["bbox_cm"]
        if not options.get("keep_sample_text") and any(SAMPLE.search(s) for s in filled):
            issue(audit, "sample_text", "检测到样例提示，请检查这一文字框。", sid)
    if audit["probes"]:
        largest = next((p["text"] for p in audit["probes"] if not p["text"].isdigit()), "")
        if largest and not audit.get("design"):
            audit["title"] = largest[:42]
    for sid in logo_ids - existing_shapes.keys():
        issue(audit, "brand_logo", "未在页面中找到样板中的校徽校名形状。", sid)
    audit["logo_shapes"] = sorted(logo_ids & existing_shapes.keys())
    replaced = {int(key) for key in options.get("pictures", {})}
    for sid in sorted(replaced & logo_ids):
        issue(audit, "brand_logo", "这里替换了模板的校徽校名素材或含校徽的原始图，请确认。", sid)
    for sid, native, icon in objects:
        actual = [value / EMU_CM for value in native]
        asset = icons[icon] if icon else {}
        if asset.get("category") == "palette" and asset.get("color") not in palette["icons"]:
            issue(audit, "brand_palette", f"图标 {icon} 的颜色超出该套样板建议的图标配色，请确认与页面搭配。", sid)
        for logo in audit["logo_shapes"]:
            # Composite full-page assets retain the original bytes, but their visible logo bounds are unknown.
            box = rows[logo].get("bbox_cm")
            if box and box[2] * box[3] < dims[0] * dims[1] / EMU_CM ** 2 / 3 and overlaps(actual, box) > 0.08:
                issue(audit, "brand_overlap", f"新对象可能遮挡校徽校名（样板形状 {logo}）。", sid)
        for resident, box in existing_text.items():
            if overlaps(actual, box) > 0.2 * box[2] * box[3] and box[2] * box[3] > 0.5:
                issue(audit, "overlap", f"新对象可能遮挡样板文字（形状 {resident}）。", sid)
    for sid in sorted({edit["shape"] for edit in audit["probes"]}):
        rect = rows.get(sid, {}).get("bbox_cm")
        if rect:
            x, y, w, h = rect
            if min(x, y) < -0.2 or x + w > dims[0] / EMU_CM + 0.2 or y + h > dims[1] / EMU_CM + 0.2:
                issue(audit, "bounds", "填入的文字位于延伸到画布外的样板框，请确认实际可读范围。", sid)


def add_academic_media(slide, canvas, rels, part, altered, types, source_dir):
    tree = slide_tree(slide)
    sid = max(int(node.get("id")) for node in tree.iter(P + "cNvPr"))
    objects = []
    for path, box, alt in canvas.media:
        blob, ext, natural = load_picture(source_dir / path)
        member = f"ppt/media/hhu-{sha256(blob).hexdigest()}.{ext}"
        altered.setdefault(member, blob)
        set_content_type(types, ext, "image/jpeg" if ext == "jpeg" else "image/png", "Default")
        icon = dict(zip(("x_cm", "y_cm", "width_cm", "height_cm"), [n / EMU_CM for n in box]))
        placed = picture_box(icon, natural, canvas.dims)
        sid += 1
        embed_picture(tree, sid, alt, placed, add_relation(rels, part, member, "image"), None)
        tree.findall(P + "pic")[-1].find(f"{P}nvPicPr/{P}cNvPr").set("name", f"科研图 {sid}")
        objects.append((sid, placed, None))
    return objects


def academic_slide(raw, template, config, palette, icons, layout_by_id, z, part, altered, types,
                   source_dir, index, total, audit_pages, style, brand):
    if style == "template":
        raise ValueError("原模板风格使用 page、role 或 layout")
    if template == "icons":
        raise ValueError("学术版式适用于 t1–t6")
    blue = template in {"t1", "t2", "t3", "t4"}
    base = layout_by_id["M1L07" if blue else "M1L04"]
    slide = blank_slide(xml(z.read(base["part"])), {})
    rels = relation_set()
    add_relation(rels, part, base["part"], "slideLayout")
    dims = config["slide_size_emu"]
    if style == "minimal":
        typed_map(raw, f"第 {index} 页", {"academic"})
        if "academic" not in raw:
            raise ValueError("河海极简使用 academic 页")
        canvas, logo, design = compose_minimal(slide, raw["academic"], dims, palette, blue, index, total)
        graphite = {**palette, "academic": True, "ink": canvas.theme["ink"], "gridline": canvas.theme["rule"],
                    "minimal": True, "muted": canvas.theme["muted"],
                    "series": [canvas.theme["accent"], "677484", *palette["series"][2:]]}
    else:
        typed_map(raw, f"第 {index} 页", {"standard", "academic", "notes"})
        if ("standard" in raw) == ("academic" in raw):
            raise ValueError("学术正文请选择 standard 或旧版 academic")
        page = raw["standard"] if "standard" in raw else from_legacy(raw["academic"])
        canvas, design = compose_reference(slide, page, dims, brand=brand)
        logo_x, logo_y = canvas.centimeters((812, 39))
        logo = {"id": brand["logo"], "x_cm": logo_x, "y_cm": logo_y,
                "width_cm": canvas.centimeters((103, 0))[0]}
        graphite = {**REFERENCE_STYLE, "gridline": brand["rule"],
                    "series": [brand["accent"], *palette["series"][1:]]}
        if "notes" in raw:
            from reference_deck import add_notes
            add_notes(sys.modules[__name__], raw["notes"], index, part, rels, altered, types)
    (logo_id, logo_box, _), = add_icons(slide, [logo], rels, part, altered, types, icons, dims)
    objects = add_academic_media(slide, canvas, rels, part, altered, types, source_dir)
    objects.extend(add_data_objects(slide, canvas.data, rels, part, altered, types, graphite, source_dir, dims, index))
    alerts = [f"第 {index} 页 {message}" for _, message in canvas.findings]
    if audit_pages is not None:
        rows = dict(canvas.text_rows)
        rows[logo_id] = {"shape_id": logo_id, "bbox_cm": [n / EMU_CM for n in logo_box]}
        audit = {"page": index, "template": template, "role": design["kind"], "source": base["layout_id"],
                 "title": design["title"], "issues": [], "probes": canvas.probes, "design": design}
        for sid, message in canvas.findings:
            issue(audit, "design_text_capacity", message, sid)
        for ((sid, first), (other, second)) in combinations(canvas.text_rows.items(), 2):
            if overlaps(first["bbox_cm"], second["bbox_cm"]) > 0.10:
                issue(audit, "design_overlap", f"两个正文文字框相交，请核对形状 {other} 的阅读空间。", sid)
        audit_slide(audit, slide, rows, {logo_id}, objects, icons, palette, dims, {})
        audit_pages.append(audit)
    return slide, rels, alerts


def drop_notes(relations):
    for relation in list(relations):
        if relation.get("Type").endswith("/notesSlide"):
            relations.remove(relation)


def clean_presentation(pres, rels):
    slide_ids = pres.find(P + "sldIdLst")
    for child in list(slide_ids):
        slide_ids.remove(child)
    for r in list(rels):
        if r.get("Type").endswith("/slide"):
            rels.remove(r)
    for item in list(pres.iter()):
        if ET.QName(item).localname in ("sectionLst", "custShowLst"):
            parent = item.getparent()
            parent.remove(item)
            if parent.tag.endswith("}ext") and len(parent) == 0:
                parent.getparent().remove(parent)
    return slide_ids


def write_package(z, altered, output):
    """Copy only parts reachable through OPC relationships, retaining unedited bytes."""
    kept = set()
    pending = [""]  # the package relationships are owned by the package root
    names = set(z.namelist()) | altered.keys()
    while pending:
        part = pending.pop()
        if part and part in kept:
            continue
        if part:
            if part not in names:
                raise ValueError(f"模板包中缺少关系目标：{part}")
            kept.add(part)
        link_file = relation_file(part)
        if link_file in names:
            kept.add(link_file)
            rels = xml(altered[link_file] if link_file in altered else z.read(link_file))
            pending.extend(target_path(part, link.get("Target")) for link in rels
                           if link.get("TargetMode") != "External")
    types = xml(altered[TYPES])
    for override in types.findall(CT + "Override"):
        if override.get("PartName").lstrip("/") not in kept:
            types.remove(override)
    altered[TYPES] = xml_bytes(types)
    kept.add(TYPES)
    with ZipFile(output, "w", compression=ZIP_DEFLATED, compresslevel=2, allowZip64=True) as out:
        for part in sorted(kept):
            if part in altered:
                out.writestr(part, altered[part])
            else:
                with z.open(part) as src, out.open(part, "w", force_zip64=z.getinfo(part).file_size >= 2**31) as dst:
                    shutil.copyfileobj(src, dst, length=1024 * 1024)


def build(spec, output, source_dir=None, audit_pages=None):
    typed_map(spec, "输入", {"template", "slides", "min_scale", "sections", "style"})
    style = spec.get("style", "academic")
    if style not in ("academic", "minimal", "template"):
        raise ValueError("style 请选择 academic、minimal 或 template")
    if (spec.get("template") == "reference"
            or (spec.get("template") is None and style != "minimal")):
        from reference_deck import build as build_reference

        if output.is_relative_to((ROOT / "assets").resolve()):
            raise ValueError("输出必须放在 Skill 的 assets 目录之外")
        return build_reference(sys.modules[__name__], spec, output, source_dir or Path.cwd(), audit_pages, style)
    catalog = read_json(ROOT / "references" / "template_inventory.json")
    slots = read_json(ROOT / "references" / "semantic_slots.json")
    rules = read_json(ROOT / "references" / "brand_rules.json")
    icons = read_json(ROOT / "assets" / "icons" / "index.json")
    template = spec.get("template")
    if not isinstance(template, str) or template not in catalog:
        raise ValueError("template 必须为 t1–t6 或 icons")
    config = catalog[template]
    palette = next(rule for rule in (rules["blue"], rules["red"]) if template in rule["templates"])
    logo_media = protected_logo_media(icons, template)
    source_dir = source_dir or Path.cwd()
    sections = parse_sections(spec.get("sections", []))
    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        raise ValueError("slides 必须是至少包含一页的数组")
    min_scale = decimal(spec.get("min_scale", 0.72), "min_scale")
    if not 0.5 <= min_scale <= 1:
        raise ValueError("min_scale 取值范围为 0.5 到 1")
    layout_by_id = {layout["layout_id"]: layout for layout in config["layouts"]}
    source = ROOT / "assets" / "templates" / config["asset"]
    if output.is_relative_to((ROOT / "assets").resolve()):
        raise ValueError("输出必须放在 Skill 的 assets 目录之外")
    alerts = []
    with ZipFile(source) as z:
        altered = {}
        pres, rels, types = (xml(z.read(n)) for n in (PRES, relation_file(PRES), TYPES))
        page_ids = clean_presentation(pres, rels)
        for i, raw in enumerate(slides, 1):
            label = f"第 {i} 页"
            try:
                part = f"ppt/slides/hhuSlide{i}.xml"
                if isinstance(raw, dict) and {"academic", "standard"} & raw.keys():
                    slide, sr, notes = academic_slide(raw, template, config, palette, icons, layout_by_id, z, part,
                                                      altered, types, source_dir, i, len(slides), audit_pages, style,
                                                      rules["academic"].get(template))
                    alerts.extend(notes)
                else:
                    typed_map(raw, label, {"page", "layout", "shapes", "placeholders", "icons",
                                           "keep_sample_text", "pictures", "data_objects", "role", "fields",
                                           "section", "section_start"})
                    options, removed, role = expand_slide(raw, template, len(config["slides"]), sections, slots.get(template, {}))
                    if ("page" in options) == ("layout" in options):
                        raise ValueError("必须从 page 和 layout 中选一个")
                    if not isinstance(options.get("keep_sample_text", False), bool):
                        raise ValueError("keep_sample_text 必须是布尔值")
                    if "page" in options:
                        page = options["page"]
                        if type(page) is not int or not 1 <= page <= len(config["slides"]):
                            raise ValueError(f"page 必须为 1–{len(config['slides'])} 的整数")
                        record = config["slides"][page - 1]
                        slide = xml(z.read(record["part"]))
                        sr = xml(z.read(relation_file(record["part"])))
                        # The new and old slides share the same directory, so relative targets still apply.
                        drop_notes(sr)
                    else:
                        layout_id = options["layout"]
                        if not isinstance(layout_id, str) or layout_id not in layout_by_id:
                            raise ValueError(f"版式 ID 未收录：{layout_id!r}")
                        if options.get("shapes"):
                            raise ValueError("layout 模式使用 placeholders，shapes 仅用于复制样板页")
                        record = layout_by_id[layout_id]
                        fields = typed_map(options.get("placeholders", {}), "placeholders")
                        slide = blank_slide(xml(z.read(record["part"])), fields)
                        sr = relation_set()
                        add_relation(sr, part, record["part"], "slideLayout")
                    nodes = slide_units(slide_tree(slide))
                    rows = {row["shape_id"]: row for row in record["shapes"]}
                    logo_ids = {sid for sid, row in rows.items()
                                if logo_media.intersection(ref["media"] for ref in row.get("image_refs", []))}
                    logo_ids.update(rules["embedded_logo_protection"].get(template, {}).get(str(record.get("page")), []))
                    for sid in sorted(removed):
                        node = nodes[sid]
                        node.getparent().remove(node)
                        del nodes[sid]
                    if options.get("pictures") or "pictures" in options:
                        if "layout" in options and options["pictures"]:
                            raise ValueError("pictures 用于已有图片的样板页")
                        replace_pictures(options["pictures"], nodes, rows, source_dir, sr, part, altered, types)
                    if removed or options.get("pictures"):
                        prune_replaced_media(slide, sr)
                    audit = {"page": i, "template": template, "role": role, "source": record.get("page", options.get("layout")),
                             "title": f"样板 {record['page']}" if "page" in record else options["layout"],
                             "issues": [], "probes": []}
                    alerts.extend(fill_slide(slide, record, options, min_scale, label, audit if audit_pages is not None else None))
                    dims = config["slide_size_emu"]
                    objects = add_icons(slide, options.get("icons", []), sr, part, altered, types, icons, dims)
                    objects.extend(add_data_objects(slide, options.get("data_objects", []), sr, part, altered, types,
                                                    palette, source_dir, dims, i))
                    if audit_pages is not None:
                        audit_slide(audit, slide, rows, logo_ids, objects, icons, palette, dims, options)
                        audit_pages.append(audit)
                altered[part] = xml_bytes(slide)
                altered[relation_file(part)] = xml_bytes(sr)
                set_content_type(types, part, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")
                r_id = add_relation(rels, PRES, part, "slide")
                ET.SubElement(page_ids, P + "sldId", {"id": str(255 + i), R + "id": r_id})
            except (ValueError, UnicodeError) as exc:
                raise ValueError(f"{label}：{exc}") from exc
        altered[PRES] = xml_bytes(pres)
        altered[relation_file(PRES)] = xml_bytes(rels)
        altered[TYPES] = xml_bytes(types)
        output.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=output.parent, suffix=".pptx", delete=False) as temp:
            temporary = Path(temp.name)
        try:
            write_package(z, altered, temporary)
            os.replace(temporary, output)
        finally:
            temporary.unlink(missing_ok=True)
    return alerts


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True, type=Path, help="UTF-8 JSON document")
    parser.add_argument("--output", required=True, type=Path, help="destination .pptx")
    parser.add_argument("--qa-dir", type=Path, help="directory for the offline review")
    parser.add_argument("--fontconfig", type=Path, help="optional Fontconfig file for the preview renderer")
    args = parser.parse_args()
    if args.output.suffix.lower() != ".pptx":
        parser.error("--output 必须以 .pptx 结尾")
    if args.fontconfig and not args.qa_dir:
        parser.error("--fontconfig 需要 --qa-dir")
    audit = [] if args.qa_dir else None
    try:
        for note in build(read_json(args.input), args.output.resolve(), args.input.resolve().parent, audit):
            print(f"提示：{note}", file=sys.stderr)
    except (ValueError, OSError, ET.Error, BadZipFile) as exc:
        parser.exit(2, f"构建失败：{exc}\n")
    print(args.output.resolve())
    if args.qa_dir:
        try:
            report = review_deck(args.output.resolve(), args.qa_dir.resolve(), audit, args.fontconfig)
        except (ValueError, OSError) as exc:
            parser.exit(3, f"PPTX 已生成，质检报告未完成：{exc}\n")
        print(args.qa_dir.resolve() / "index.html")
        if not report["rendered"]:
            parser.exit(3, report["render_error"] + "\n")


if __name__ == "__main__":
    main()
