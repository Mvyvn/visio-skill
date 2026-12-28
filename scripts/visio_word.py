"""Insert an editable Visio package or its static PNG into a transitional DOCX."""

import struct
import zlib
from io import BytesIO
from zipfile import BadZipFile, ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.oxml.shape import CT_Inline
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph
from lxml import etree as ET
from PIL import Image
from visio_package import CT, MAIN, MIB, REL, TYPES, R, pack, relationships, unpack, xml

LINKS = "word/_rels/document.xml.rels"
V = "{urn:schemas-microsoft-com:vml}"
O = "{urn:schemas-microsoft-com:office:office}"
VISIO = "application/vnd.ms-visio.drawing"


def verify_embedding(docx: bytes, vsdx: bytes) -> int:
    """Count objects with a matching source package and an internal PNG preview."""
    parts, _ = unpack(docx, MAIN)
    if LINKS not in parts:
        raise ValueError("No Word document relationships")
    links = relationships(xml(parts[LINKS]), LINKS, parts)
    types = {e.get("PartName"): e.get("ContentType") for e in xml(parts[TYPES])}

    def get_part(element, kind):
        link = links.get(element.get(qn("r:id"))) if element is not None else None
        if link is None or link.get("Type") != R + "/" + kind or link.get("TargetMode") == "External":
            return None
        target = link.get("Target")
        return target.lstrip("/") if target.startswith("/") else "word/" + target

    count = 0
    for obj in xml(parts[MAIN]).iter(qn("w:object")):
        ole, shape = obj.find(O + "OLEObject"), obj.find(V + "shape")
        if ole is None or shape is None or ole.get("ProgID") != "Visio.Drawing.15":
            continue
        src = get_part(ole, "package")
        img = get_part(shape.find(V + "imagedata"), "image")
        if (
            src
            and img
            and ole.get("Type") == "Embed"
            and ole.get("DrawAspect") == "Content"
            and shape.get("id")
            and ole.get("ShapeID") == shape.get("id")
            and types.get("/" + src) == VISIO
            and parts.get(src) == vsdx
            and parts.get(img, b"").startswith(b"\x89PNG\r\n\x1a\n")
        ):
            count += 1
    if not count:
        raise ValueError("No editable Visio object with this exact VSDX and PNG preview")
    return count


def _blank():
    doc = Document()
    # The stock python-docx template omits this required attribute.
    zoom = doc.settings.element.find(qn("w:zoom"))
    if zoom is not None:
        zoom.set(qn("w:percent"), "100")
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(2.5)
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    out = BytesIO()
    doc.save(out)
    return out.getvalue()


def _position(body, marker):
    if marker is None:
        p = OxmlElement("w:p")
        section = body.find(qn("w:sectPr"))
        body.insert(len(body) if section is None else body.index(section), p)
        return p
    if not isinstance(marker, str) or not marker.strip():
        raise ValueError("marker must be nonempty")
    matches = []
    for p in body.iter(qn("w:p")):
        if p.getparent().tag not in (qn("w:body"), qn("w:tc")):
            continue
        if any(
            a.tag not in (qn("w:tbl"), qn("w:tr"), qn("w:tc"), qn("w:body"), qn("w:document"))
            for a in p.iterancestors()
        ):
            continue
        text = "".join(t.text or "" for t in p.iter(qn("w:t")))
        if marker in text:
            matches.append((p, text))
    if len(matches) != 1 or matches[0][1] != marker:
        raise ValueError("Expected one standalone marker in the document body or a table cell")
    p = matches[0][0]
    # Only plain runs may be discarded. Keep paragraph properties and identifiers.
    if (
        any(c.tag not in (qn("w:pPr"), qn("w:r")) for c in p)
        or any(c.tag not in (qn("w:rPr"), qn("w:t")) for r in p.findall(qn("w:r")) for c in r)
        or p.xpath(".//w:sectPr|.//w:rPrChange|.//w:pPrChange|.//w:del|.//w:ins")
    ):
        raise ValueError("Marker must contain only plain text and formatting")
    p.clear_content()
    return p


def _paragraph(p, keep=False):
    para = Paragraph(p, None)
    fmt = para.paragraph_format
    fmt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt.line_spacing = 1.0  # fixed template line heights can crop inline objects
    fmt.keep_with_next = keep
    return para


def _label(p, text, title):
    label = OxmlElement("w:p")
    (p.addprevious if title else p.addnext)(label)
    run = _paragraph(label, title).add_run(text)
    run.font.name = "Times New Roman"
    run._r.rPr.rFonts.set(qn("w:eastAsia"), "黑体" if title else "宋体")
    run.font.size = Pt(16 if title else 10.5)
    run.bold = title


def _ole(number, type_id, image_id, package_id, width, height, alt):
    # Word uses a VML picture frame for the preview; its ShapeID binds the OLE object.
    obj = OxmlElement("w:object")
    obj.set(qn("w:dxaOrig"), str(width.twips))
    obj.set(qn("w:dyaOrig"), str(height.twips))
    shape_id = f"_x0000_i{number}"
    sub = ET.SubElement
    st = sub(
        obj,
        V + "shapetype",
        {
            "id": type_id,
            "coordsize": "21600,21600",
            O + "spt": "75",
            O + "preferrelative": "t",
            "path": "m@4@5l@4@11@9@11@9@5xe",
            "filled": "f",
            "stroked": "f",
        },
        nsmap={"v": V[1:-1], "o": O[1:-1]},
    )
    sub(st, V + "stroke", joinstyle="miter")
    formulas = sub(st, V + "formulas")
    for eqn in (
        "if lineDrawn pixelLineWidth 0",
        "sum @0 1 0",
        "sum 0 0 @1",
        "prod @2 1 2",
        "prod @3 21600 pixelWidth",
        "prod @3 21600 pixelHeight",
        "sum @0 0 1",
        "prod @6 1 2",
        "prod @7 21600 pixelWidth",
        "sum @8 21600 0",
        "prod @7 21600 pixelHeight",
        "sum @10 21600 0",
    ):
        sub(formulas, V + "f", eqn=eqn)
    sub(st, V + "path", {O + "extrusionok": "f", "gradientshapeok": "t", O + "connecttype": "rect"})
    sub(st, O + "lock", {V + "ext": "edit", "aspectratio": "t"})
    frame = sub(
        obj,
        V + "shape",
        {
            "id": shape_id,
            "type": "#" + type_id,
            "alt": alt,
            "style": f"width:{width.pt:g}pt;height:{height.pt:g}pt",
            O + "ole": "t",
        },
    )
    sub(frame, V + "imagedata", {qn("r:id"): image_id, O + "title": alt})
    sub(
        obj,
        O + "OLEObject",
        {
            "Type": "Embed",
            "ProgID": "Visio.Drawing.15",
            "ShapeID": shape_id,
            "DrawAspect": "Content",
            "ObjectID": f"_{1692830520 + number}",
            qn("r:id"): package_id,
        },
    )
    return obj


def _insert(parts, used, vsdx, png, marker, mode, width, height, title, caption):
    # unpack already checked for DTDs. Use python-docx classes for paragraph edits.
    doc, types = parse_xml(parts[MAIN]), xml(parts[TYPES])
    body = doc.find(qn("w:body"))
    if doc.tag != qn("w:document") or body is None:
        raise ValueError("Expected a transitional Word document")
    links = xml(parts[LINKS]) if LINKS in parts else ET.Element(REL + "Relationships")
    ids = {r.get("Id") for r in links}
    if set(doc.xpath("//@r:id | //@r:embed | //@r:link")) - ids:
        raise ValueError("Template references a missing document relationship")
    names = {name.casefold() for name in parts}
    names.update(n.get("PartName", "").lstrip("/").casefold() for n in types)
    if not any(n.get("Extension", "").casefold() == "png" for n in types):
        types.insert(0, ET.Element(CT + "Default", Extension="png", ContentType="image/png"))
    number = 1025
    while {str(number), f"_x0000_i{number}", f"_x0000_t75_{number}", f"_{1692830520 + number}"} & used:
        number += 1
    added = {}

    def attach(kind, stem, ext, mime, data):
        n = 1
        while f"word/{stem}{n}.{ext}".casefold() in names:
            n += 1
        target = f"{stem}{n}.{ext}"
        i = 1
        while f"rId{i}" in ids:
            i += 1
        rid = f"rId{i}"
        ids.add(rid)
        ET.SubElement(links, REL + "Relationship", Id=rid, Type=f"{R}/{kind}", Target=target)
        ET.SubElement(types, CT + "Override", PartName="/word/" + target, ContentType=mime)
        parts["word/" + target] = data
        added[rid] = (kind, data)
        return rid

    p = _position(body, marker)
    if title:
        _label(p, title, True)
    if caption:
        _label(p, caption, False)
    run = _paragraph(p, bool(caption)).add_run()
    img = attach("image", "media/VisioPreview", "png", "image/png", png)
    alt = caption or title or "Visio"
    if mode == "picture":
        inline = CT_Inline.new_pic_inline(number, img, "Visio.png", width, height)
        inline.docPr.set("descr", alt)
        run._r.add_drawing(inline)
    else:
        pkg = attach("package", "embeddings/VisioDrawing", "vsdx", VISIO, vsdx)
        type_id = "_x0000_t75" if "_x0000_t75" not in used else f"_x0000_t75_{number}"
        run._r.append(_ole(number, type_id, img, pkg, width, height, alt))
    for name, root in ((MAIN, doc), (LINKS, links), (TYPES, types)):
        parts[name] = ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
    result = pack(parts)
    with ZipFile(BytesIO(result)) as archive:
        rels = relationships(xml(archive.read(LINKS)), LINKS, parts)
        refs = xml(archive.read(MAIN)).xpath("//@r:id | //@r:embed", namespaces={"r": R})
        for rid, (kind, data) in added.items():
            rel = rels[rid]
            if (
                refs.count(rid) != 1
                or rel.get("Type") != f"{R}/{kind}"
                or archive.read("word/" + rel.get("Target")) != data
            ):
                raise RuntimeError(f"Failed DOCX verification for {rid}")
    return result


def create_docx(
    vsdx: bytes,
    png: bytes,
    *,
    template: bytes | None = None,
    marker: str | None = None,
    mode: str = "embed",
    width_cm: float = 14.0,
    title: str | None = None,
    caption: str | None = None,
) -> bytes:
    """Append to a trusted DOCX or replace one plain marker paragraph, without opening Visio.

    Supply a preflighted VSDX and its PNG rendering. Picture mode never embeds the VSDX.
    Existing template assets and external hyperlinks are preserved, not sanitized.
    """
    if mode not in ("embed", "picture") or (marker is not None and template is None):
        raise ValueError("Expected embed or picture; a marker requires a template")
    if any(text is not None and not isinstance(text, str) for text in (title, caption)):
        raise ValueError("title and caption must be strings")
    if not isinstance(width_cm, (float, int)) or isinstance(width_cm, bool) or not 0 < width_cm <= 55:
        raise ValueError("width_cm must be positive and at most 55 cm")
    if not isinstance(png, bytes) or len(png) > 64 * MIB:
        raise ValueError("Expected PNG bytes (max 64 MiB)")
    try:
        with Image.open(BytesIO(png), formats=["PNG"]) as image:
            w, h = image.size
            if w * h > 40_000_000:
                raise ValueError("PNG exceeds 40 megapixels")
            image.verify()
        with Image.open(BytesIO(png), formats=["PNG"]) as image:
            image.load()
        width, height = Cm(width_cm), Cm(width_cm * h / w)
        if min(width.twips, height.twips) < 1 or height > Cm(55):
            raise ValueError("Invalid diagram dimensions; adjust width_cm")
        if mode == "embed":
            unpack(vsdx, "visio/document.xml")
        parts, used = unpack(_blank() if template is None else template, MAIN)
        return _insert(parts, used, vsdx, png, marker, mode, width, height, title, caption)
    except (
        BadZipFile,
        ET.XMLSyntaxError,
        OSError,
        SyntaxError,
        Image.DecompressionBombError,
        EOFError,
        struct.error,
        zlib.error,
        NotImplementedError,
    ) as exc:
        raise ValueError(f"Invalid Office package or PNG: {exc}") from exc
