"""Build presentation pages bound to the native master from the format checklist."""

from itertools import combinations
from pathlib import Path
import tempfile
from zipfile import ZipFile

from lxml import etree as ET

import reference_layout as layout

SHELLS = {
    "cover": (1, {"title": 8, "subtitle": 13, "info": 9, "presenter": 11}),
    "closing": (11, {"title": 1049208, "presenter": 1048644}),
}


def build(h, spec, output, source_dir, audit_pages, style):
    if style == "minimal":
        raise ValueError("河海极简使用 t1–t6")
    pages = spec.get("slides")
    if not isinstance(pages, list) or not pages:
        raise ValueError("slides 必须是至少包含一页的数组")
    if spec.get("sections"):
        raise ValueError("汇报母版可用 standard.text 添加目录，章节文字作为普通正文输入")
    min_scale = h.decimal(spec.get("min_scale", 0.72), "min_scale")
    if not 0.5 <= min_scale <= 1:
        raise ValueError("min_scale 取值范围为 0.5 到 1")
    alerts = []
    source = h.ROOT / "assets" / "templates" / "reference.pptx"
    with ZipFile(source) as z:
        changed = {}
        pres, rels, types = (h.xml(z.read(n)) for n in (h.PRES, h.relation_file(h.PRES), h.TYPES))
        page_ids = h.clean_presentation(pres, rels)
        size = pres.find(h.P + "sldSz")
        dims = int(size.get("cx")), int(size.get("cy"))
        for index, page in enumerate(pages, 1):
            try:
                part = f"ppt/slides/hhuSlide{index}.xml"
                allowed = {"role", "fields", "standard", "notes"}
                if style == "academic":
                    allowed.add("academic")
                h.typed_map(page, f"第 {index} 页", allowed)
                if {"standard", "academic"} & page.keys():
                    if {"role", "fields"} & page.keys():
                        raise ValueError("正文 standard 与封面或结束页 role 分别填写")
                    if "standard" in page and "academic" in page:
                        raise ValueError("学术正文请选择 standard 或旧版 academic")
                    slide, sr = shell(h, z, 2)
                    body = page["standard"] if "standard" in page else layout.from_legacy(page["academic"])
                    canvas, design = layout.compose(slide, body, dims)
                    design["style"] = style
                    audit = {"page": index, "template": "reference", "role": design["kind"],
                             "source": "slideLayout24", "title": design["title"], "design": design,
                             "probes": canvas.probes, "issues": []}
                    objects = h.add_academic_media(slide, canvas, sr, part, changed, types, source_dir)
                    objects.extend(h.add_data_objects(slide, canvas.data, sr, part, changed, types,
                                                      layout.STYLE, source_dir, dims, index))
                    for sid, message in canvas.findings:
                        alerts.append(f"第 {index} 页 {message}")
                        h.issue(audit, "design_text_capacity", message, sid)
                    if audit_pages is not None:
                        for (sid, first), (other, second) in combinations(canvas.text_rows.items(), 2):
                            if h.overlaps(first["bbox_cm"], second["bbox_cm"]) > 0.10:
                                h.issue(audit, "design_overlap", f"文字框可能与形状 {other} 相交。", sid)
                        h.audit_slide(audit, slide, canvas.text_rows, set(), objects, {}, layout.STYLE, dims, {})
                else:
                    role = page.get("role")
                    if not isinstance(role, str) or role not in SHELLS:
                        raise ValueError("页对象填写 standard，或使用 role: cover / closing")
                    number, mapping = SHELLS[role]
                    fields = h.typed_map(page.get("fields", {}), "fields", mapping.keys())
                    title = layout.get_text(fields, "title", role == "cover") or "感谢聆听"
                    slide, sr = shell(h, z, number)
                    seed = h.slide_units(h.slide_tree(slide))
                    audit = {"page": index, "template": "reference", "role": role,
                             "source": f"slideLayout{27 if role == 'cover' else 28}",
                             "title": title, "probes": [], "issues": []}
                    for name, sid in mapping.items():
                        value = title if name == "title" else layout.get_text(fields, name)
                        if role == "closing" and name == "presenter" and not value:
                            seed[sid].getparent().remove(seed[sid])
                            continue
                        body = seed[sid].find(h.P + "txBody")
                        h.update_text(body, value, False)
                        for line in value.splitlines():
                            audit["probes"].append({"shape": sid, "text": line})
                        dims_shape = h.shape_dimensions(seed[sid], {})
                        if h.fit_text(body, dims_shape, min_scale):
                            message = f"「{name}」文字偏长，请检查封面或结束页版式。"
                            alerts.append(f"第 {index} 页 {message}")
                            h.issue(audit, "design_text_capacity", message, sid)
                if "notes" in page:
                    add_notes(h, page["notes"], index, part, sr, changed, types)
                changed[part] = h.xml_bytes(slide)
                changed[h.relation_file(part)] = h.xml_bytes(sr)
                h.set_content_type(types, part, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")
                rid = h.add_relation(rels, h.PRES, part, "slide")
                ET.SubElement(page_ids, h.P + "sldId", {"id": str(255 + index), h.R + "id": rid})
                if audit_pages is not None:
                    audit_pages.append(audit)
            except (ValueError, UnicodeError) as exc:
                raise ValueError(f"第 {index} 页：{exc}") from exc
        changed[h.PRES] = h.xml_bytes(pres)
        changed[h.relation_file(h.PRES)] = h.xml_bytes(rels)
        changed[h.TYPES] = h.xml_bytes(types)
        output.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=output.parent, suffix=".pptx", delete=False) as f:
            tmp = Path(f.name)
        try:
            h.write_package(z, changed, tmp)
            tmp.replace(output)
        finally:
            tmp.unlink(missing_ok=True)
    return alerts


def shell(h, package, number):
    part = f"ppt/slides/slide{number}.xml"
    return h.xml(package.read(part)), h.xml(package.read(h.relation_file(part)))


def add_notes(h, notes, index, slide_part, slide_rels, changed, types):
    text = layout.paragraphs(notes)
    p_ns, a_ns = h.P[1:-1], h.A[1:-1]
    note = ET.Element(h.P + "notes", nsmap={"p": p_ns, "a": a_ns})
    drawing = ET.SubElement(ET.SubElement(note, h.P + "cSld"), h.P + "spTree")
    nv_group = ET.SubElement(drawing, h.P + "nvGrpSpPr")
    ET.SubElement(nv_group, h.P + "cNvPr", id="1", name="")
    ET.SubElement(nv_group, h.P + "cNvGrpSpPr")
    ET.SubElement(nv_group, h.P + "nvPr")
    ET.SubElement(drawing, h.P + "grpSpPr")
    shape = ET.SubElement(drawing, h.P + "sp")
    nv_shape = ET.SubElement(shape, h.P + "nvSpPr")
    ET.SubElement(nv_shape, h.P + "cNvPr", id="2", name="备注")
    ET.SubElement(nv_shape, h.P + "cNvSpPr")
    ET.SubElement(ET.SubElement(nv_shape, h.P + "nvPr"), h.P + "ph", type="body", idx="1")
    ET.SubElement(shape, h.P + "spPr")
    body = ET.SubElement(shape, h.P + "txBody")
    ET.SubElement(body, h.A + "bodyPr")
    ET.SubElement(body, h.A + "lstStyle")
    for line in text.split("\n"):
        run = ET.SubElement(ET.SubElement(body, h.A + "p"), h.A + "r")
        ET.SubElement(run, h.A + "t").text = line
    note_part = f"ppt/notesSlides/hhuNotes{index}.xml"
    note_rels = h.relation_set()
    h.add_relation(note_rels, note_part, slide_part, "slide")
    h.add_relation(note_rels, note_part, "ppt/notesMasters/notesMaster1.xml", "notesMaster")
    h.add_relation(slide_rels, slide_part, note_part, "notesSlide")
    h.set_content_type(types, note_part, "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml")
    changed[note_part] = h.xml_bytes(note)
    changed[h.relation_file(note_part)] = h.xml_bytes(note_rels)
