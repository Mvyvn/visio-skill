"""Bounded in-memory OPC access for Visio and Word files. No extraction."""

import posixpath
import struct
import zlib
from io import BytesIO
from urllib.parse import unquote
from zipfile import ZIP_DEFLATED, ZIP_STORED, BadZipFile, ZipFile

from lxml import etree as ET

MAIN = "word/document.xml"
TYPES = "[Content_Types].xml"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
DRAWING = "visio/document.xml"
VSDX = "application/vnd.ms-visio.drawing.main+xml"
VR = "http://schemas.microsoft.com/visio/2010/relationships/"
V = "{http://schemas.microsoft.com/office/visio/2012/main}"
MIB = 1024 * 1024


def xml(data):
    root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise ValueError("DTD is not allowed in Office XML")
    return root


def relationships(root, name, parts):
    if root.tag != REL + "Relationships":
        raise ValueError(f"Invalid relationship part: {name}")
    folder = posixpath.dirname(posixpath.dirname(name))
    result = {}
    for rel in root.findall(REL + "Relationship"):
        rid, target = rel.get("Id"), rel.get("Target")
        if not rid or rid in result or not target or not rel.get("Type"):
            raise ValueError(f"Invalid or duplicate relationship in {name}")
        result[rid] = rel
        if rel.get("TargetMode") == "External":  # Preserve template hyperlinks; never fetch.
            continue
        if rel.get("TargetMode", "Internal") != "Internal":
            raise ValueError(f"Invalid relationship target mode in {name}")
        path = target.split("#", 1)[0]
        dest = posixpath.normpath(posixpath.join(folder, path)).lstrip("/")
        if dest not in parts and unquote(dest) not in parts:
            raise ValueError(f"Missing relationship target in {name}: {target}")
    return result


def _unpack(data, main):
    # Read only bounded, unambiguous packages in memory. Never extract to disk.
    if not isinstance(data, bytes) or len(data) > 128 * MIB:
        raise ValueError("Expected Office package bytes (max 128 MiB)")
    with ZipFile(BytesIO(data)) as archive:
        entries = archive.infolist()
        if len(entries) > 4096 or sum(i.file_size for i in entries) > 256 * MIB:
            raise ValueError("Office package exceeds expansion limits")
        parts, seen = {}, set()
        for i in entries:
            name = i.filename
            if (
                name.casefold() in seen
                or "\\" in name
                or ":" in name
                or "\0" in i.orig_filename
                or any(p in ("", ".", "..") for p in name.removesuffix("/").split("/"))
                or i.compress_type not in (ZIP_STORED, ZIP_DEFLATED)
                or i.flag_bits & 1
                or i.file_size > 64 * MIB
                or i.file_size > 500 * max(i.compress_size, 1)
            ):
                raise ValueError(f"Unsafe or duplicate Office part: {name}")
            seen.add(name.casefold())
            parts[name] = archive.read(i)
    if not {TYPES, "_rels/.rels", main} <= parts.keys() or xml(parts[TYPES]).tag != CT + "Types":
        raise ValueError(f"Invalid Office package; expected {main}")
    kind, mime = (R + "/officeDocument", DOCX) if main == MAIN else (VR + "document", VSDX)
    targets = [
        e.get("Target", "").lstrip("/")
        for e in xml(parts["_rels/.rels"])
        if e.get("Type") == kind and e.get("TargetMode") != "External"
    ]
    mimes = [
        e.get("ContentType")
        for e in xml(parts[TYPES]).findall(CT + "Override")
        if e.get("PartName") == "/" + main
    ]
    if targets != [main] or mimes != [mime]:
        raise ValueError("Expected a standard, macro-free DOCX or VSDX package")
    if any("vbaproject" in n.casefold() or n.casefold().startswith("_xmlsignatures/") for n in parts):
        raise ValueError("Signed or VBA-enabled packages are not supported")
    used = set()
    for name, content in parts.items():
        if name.lower().endswith(".rels"):
            links = relationships(xml(content), name, parts)
            if main == DRAWING and any(r.get("TargetMode") == "External" for r in links.values()):
                raise ValueError("External VSDX relationships are not supported")
        elif name.lower().endswith(".xml"):
            root = xml(content)
            if name.startswith("word/"):
                used.update(root.xpath("//@id | //@ObjectID", smart_strings=False))
            if name == DRAWING and root.tag != V + "VisioDocument":
                raise ValueError("Expected a VSDX drawing")
    return parts, used


def unpack(data, main):
    try:
        return _unpack(data, main)
    except (
        BadZipFile,
        ET.XMLSyntaxError,
        EOFError,
        struct.error,
        zlib.error,
        NotImplementedError,
    ) as exc:
        raise ValueError(f"Invalid Office package: {exc}") from exc


def inspect_vsdx(data):
    """Check the supported OPC structure and count live shapes/glue per page."""
    parts, _ = unpack(data, DRAWING)
    index = "visio/pages/pages.xml"
    rel = "visio/pages/_rels/pages.xml.rels"
    doc_rels = "visio/_rels/document.xml.rels"
    if not {index, rel, doc_rels} <= parts.keys() or not any(
        link.get("Type") == VR + "pages" and link.get("Target") in ("pages/pages.xml", "/" + index)
        for link in xml(parts[doc_rels])
    ):
        raise ValueError("Missing Visio page index or relationship")
    links = relationships(xml(parts[rel]), rel, parts)
    pages = []
    for page in xml(parts[index]).findall(V + "Page"):
        ref = page.find(V + "Rel")
        link = links.get(ref.get("{" + R + "}id")) if ref is not None else None
        if link is None or link.get("Type") != VR + "page":
            raise ValueError("Missing or invalid page relationship")
        path = posixpath.normpath(posixpath.join("visio/pages", link.get("Target"))).lstrip("/")
        root = xml(parts[path]) if path in parts else None
        if root is None or root.tag != V + "PageContents":
            raise ValueError(f"Invalid page part: {path}")
        shapes = [s.get("ID") for s in root.iter(V + "Shape")]
        ids = set(shapes)
        glue = list(root.iter(V + "Connect"))
        if (
            None in ids
            or len(ids) != len(shapes)
            or any(c.get("FromSheet") not in ids or c.get("ToSheet") not in ids for c in glue)
        ):
            raise ValueError(f"Duplicate or missing shape ID in {path}")
        pages.append({"name": page.get("Name"), "shapes": len(shapes), "glued_ends": len(glue)})
    if not pages:
        raise ValueError("No Visio pages")
    return pages


def preview_source(data, page):
    """Give Draw one page without touching the actual source or embedded object.

    Draw 24.2 expands every page to the largest sheet in a mixed-size document.
    Narrowing only the page index in a disposable copy avoids scaling and cropping.
    """
    parts, _ = unpack(data, DRAWING)
    index = "visio/pages/pages.xml"
    if index not in parts:
        raise ValueError("Missing Visio page index")
    root = xml(parts[index])
    pages = root.findall(V + "Page")
    if not 1 <= page <= len(pages):
        raise ValueError(f"Page {page} not found")
    selected = pages[page - 1]
    if selected.get("BackPage") is not None or selected.get("Background") in ("1", "true"):
        raise ValueError("Background pages need a matching preview supplied with word --png")
    if len(pages) == 1:
        return data
    for entry in pages:
        if entry is not selected:
            root.remove(entry)
    parts[index] = ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
    return pack(parts)


def pack(parts):
    output = BytesIO()
    with ZipFile(output, "w", ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    return output.getvalue()
