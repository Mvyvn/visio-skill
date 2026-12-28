"""Build an editable VSDX from the installed vsdx wheel's connector template.

Use the template's default namespaces throughout. A generic ElementTree
round-trip using ns0 prefixes can turn a valid drawing blank in libvisio.
"""

import itertools
import unicodedata
from collections import Counter
from copy import deepcopy
from importlib.resources import files
from io import BytesIO
from zipfile import ZipFile

from lxml import etree as ET
from visio_layout import prepare
from visio_package import V, pack

RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
FONT = "Microsoft YaHei"


def _val(v):
    return f"{v:.13g}" if isinstance(v, float) else str(v)


def _add(parent, tag, **attrs):
    return ET.SubElement(parent, V + tag, {k: _val(v) for k, v in attrs.items()})


def _cell(parent, name, value, formula=None, unit=None):
    cell = _add(parent, "Cell", N=name, V=value)
    if formula:
        cell.set("F", formula)
    if unit:
        cell.set("U", unit)


def _props(parent, **attrs):
    for k, v in attrs.items():
        _cell(parent, k, v)


def _format(s, data, size):
    align = {"top": 0, "center": 1, "middle": 1, "bottom": 2}
    vertical = data.get("textVerticalAlign", "center")
    if vertical not in align:
        raise ValueError("textVerticalAlign must be top, center or bottom")
    font = data.get("fontName") or FONT
    _props(
        s,
        VerticalAlign=align[vertical],
        LeftMargin=0.018,
        RightMargin=0.018,
        TopMargin=0.1 if vertical == "top" else 0.01,
        BottomMargin=0.1 if vertical == "bottom" else 0.01,
    )
    ch = _add(_add(s, "Section", N="Character"), "Row", IX=0)
    _props(
        ch, Font=font, AsianFont=font, Color=data.get("textColor", "#15324B"), Style=0, LangID="zh-CN"
    )
    _cell(ch, "Size", data.get("fontSize", size) / 72, unit="PT")
    para = _add(_add(s, "Section", N="Paragraph"), "Row", IX=0)
    _props(para, HorzAlign=1, SpLine=-1.1, SpBefore=0, SpAfter=0)


def _geometry(s, fill=False, outline=True):
    g = _add(s, "Section", N="Geometry", IX=0)
    _props(g, NoFill=int(not fill), NoLine=int(not outline), NoShow=0, NoSnap=0, NoQuickDrag=0)
    return g


def _node(shapes, i, n, label=False):
    s = _add(shapes, "Shape", ID=i, Type="Shape", LineStyle=0, FillStyle=0, TextStyle=0)
    if not label:
        s.set("NameU", n["id"])
        s.set("Name", n["id"])
    w, h = n["w"], n["h"]
    kind = "rectangle" if label else n.get("shape", "roundrect")
    _props(s, PinX=n["x"] + w / 2, PinY=n["y"] + h / 2, Width=w, Height=h)
    _cell(s, "LocPinX", w / 2, "Width*0.5")
    _cell(s, "LocPinY", h / 2, "Height*0.5")
    fill = n.get("fill", "#EFF6FF")
    _props(
        s,
        Angle=0,
        FlipX=0,
        FlipY=0,
        ResizeMode=0,
        ObjType=1,
        LineWeight=n.get("lineWeight", 1.35) / 72,
        LineColor=n.get("line", "#3B82F6"),
        LinePattern=n.get("dash", 1),
        Rounding=min(0.15, w / 2, h / 2) if kind == "roundrect" else 0,
        FillForegnd=fill,
        FillBkgnd=fill,
        FillForegndTrans=1 - n.get("fillOpacity", 1),
        FillPattern=1,
        ShdwPattern=0,
    )
    _format(s, n, 10 if label else 11)
    g = _geometry(s, not label or "fill" in n, not label or "line" in n)
    if kind == "ellipse":
        row = _add(g, "Row", IX=1, T="Ellipse")
        for k, dim, m in [
            ("X", "Width", 0.5),
            ("Y", "Height", 0.5),
            ("A", "Width", 1),
            ("B", "Height", 0.5),
            ("C", "Width", 0.5),
            ("D", "Height", 1),
        ]:
            _cell(row, k, (w if dim == "Width" else h) * m, f"{dim}*{m}")
    else:
        corners = (
            [(0, 0.5), (0.5, 1), (1, 0.5), (0.5, 0)]
            if kind == "diamond"
            else [(0, 0), (1, 0), (1, 1), (0, 1)]
        )
        for j, (x, y) in enumerate(corners + corners[:1], 1):
            _props(_add(g, "Row", IX=j, T="RelMoveTo" if j == 1 else "RelLineTo"), X=x, Y=y)
    if n.get("text"):
        _add(s, "Text").text = n["text"] + "\n"


def _route(a, b, lane):
    """Orthogonal cached geometry for viewers without a Visio routing engine."""
    x, y = a["x"] + a["w"] / 2, a["y"] + a["h"] / 2
    u, v = b["x"] + b["w"] / 2, b["y"] + b["h"] / 2
    sx, sy = (1 if u > x else -1), (1 if v > y else -1)
    gapx = abs(u - x) - (a["w"] + b["w"]) / 2
    gapy = abs(v - y) - (a["h"] + b["h"]) / 2
    left, right = x + sx * a["w"] / 2, u - sx * b["w"] / 2
    start, end = y + sy * a["h"] / 2, v - sy * b["h"] / 2
    if gapx <= 0 and gapy <= 0:
        raise ValueError(f"Leave space for a connector between {a['id']} and {b['id']}")
    if not lane and gapy > 0:
        if a.get("shape") == "diamond" and abs(x - u) > a["w"] / 2 + 0.1:
            return [(left, y), (u, y), (u, end)]
        if abs(x - u) > b["w"] / 2 + 0.1:
            return [(x, start), (x, v), (right, v)]
    if gapx > gapy:
        delta = min(a["h"], b["h"]) * lane
        a_y, b_y = y + delta, v + delta
        if abs(a_y - b_y) < 1e-6:
            return [(left, a_y), (right, b_y)]
        middle = (left + right) / 2 + lane * gapx
        return [(left, a_y), (middle, a_y), (middle, b_y), (right, b_y)]
    delta = min(a["w"], b["w"]) * lane
    a_x, b_x = x + delta, u + delta
    if abs(a_x - b_x) < 1e-6:
        return [(a_x, start), (b_x, end)]
    middle = (start + end) / 2 + lane * gapy
    return [(a_x, start), (a_x, middle), (b_x, middle), (b_x, end)]


def _edge_label(s, e, path, free):
    # Put the label on a horizontal segment when possible, not across a bend.
    x, y = path[0]
    horiz = [(a, b) for a, b in itertools.pairwise(path) if abs(a[0] - b[0]) > 1e-6]
    a, b = max(horiz, key=lambda pair: abs(pair[1][0] - pair[0][0])) if horiz else (path[0], path[-1])
    pt = e.get("fontSize", 9 if free else 10)
    lines = e["text"].split("\n")
    units = max(
        sum(1 if unicodedata.east_asian_width(c) in "WF" else 0.63 for c in line) for line in lines
    )
    w, h = max(0.38, 0.12 + pt * units / 72), max(0.29, 0.08 + pt * len(lines) / 55)
    side = 0 if horiz else w / 2 + 0.035
    if free and abs(b[1] - a[1]) > 1e-6 and horiz:
        side = (-1 if (b[1] - a[1]) * (b[0] - a[0]) > 0 else 1) * (w / 2 + 0.04)
    tx = a[0] - x + (b[0] - a[0]) * e.get("textPinX", 0.5) + e.get("textOffsetX", side)
    ty = (a[1] + b[1]) / 2 - y + e.get("textOffsetY", max(0.15, pt / 65) if horiz else 0)
    _props(
        s,
        TxtPinX=tx,
        TxtPinY=ty,
        TxtWidth=w,
        TxtHeight=h,
        TxtLocPinX=w / 2,
        TxtLocPinY=h / 2,
        TxtAngle=0,
    )
    _format(s, e, pt)


def _line(shapes, i, e, path, connects=None, endpoints=None):
    free = endpoints is None
    (x, y), (u, v) = path[0], path[-1]
    w, h = u - x, v - y
    s = _add(shapes, "Shape", ID=i, Type="Shape", Master=2)
    for key, value in [
        ("PinX", x + w / 2),
        ("PinY", y + h / 2),
        ("Width", w),
        ("Height", h),
        ("LocPinX", w / 2),
        ("LocPinY", h / 2),
    ]:
        _cell(s, key, value, "Inh")
    if free:
        _props(s, BeginX=x, BeginY=y, EndX=u, EndY=v)
    else:
        # Keep actual endpoint glue in addition to the cached line geometry.
        for prefix, other, node, part, point in [
            ("Begin", "BegTrigger,EndTrigger", endpoints[0], 9, path[0]),
            ("End", "EndTrigger,BegTrigger", endpoints[1], 12, path[-1]),
        ]:
            for axis, coord in zip("XY", point):
                _cell(s, prefix + axis, coord, f"_WALKGLUE({other},WalkPreference)")
            _cell(s, prefix[:3] + "Trigger", 2, f"_XFTRIGGER(Sheet.{node}!EventXFMod)")
            _add(
                connects,
                "Connect",
                FromSheet=i,
                FromCell=prefix + "X",
                FromPart=part,
                ToSheet=node,
                ToCell="PinX",
                ToPart=3,
            )
    _props(
        s,
        LayerMember=0,
        ShapeRouteStyle=16 if free else 1,
        ConFixedCode=6,
        ConLineRouteExt=1,
        LineColor=e.get("line", "#475569"),
        LinePattern=e.get("dash", 1),
        LineWeight=e.get("lineWeight", 1.05) / 72,
        EndArrow=e.get("endArrow", 0 if free else 4),
        EndArrowSize=2,
        BeginArrow=e.get("beginArrow", 0),
        Rounding=0.045,
        FillPattern=0,
    )
    if e.get("text"):
        _edge_label(s, e, path, free)
    g = _geometry(s)
    for k, (px, py) in enumerate(path, 1):
        r = _add(g, "Row", T="MoveTo" if k == 1 else "LineTo", IX=k)
        for field, delta, size, dim in [("X", px - x, w, "Width"), ("Y", py - y, h, "Height")]:
            fraction = delta / size if abs(size) > 1e-9 else int(k == len(path))
            _cell(r, field, delta, f"{dim}*{_val(fraction)}")
    if len(path) == 2:  # suppress the inherited bend of the connector master
        _add(g, "Row", T="LineTo", IX=3, Del=1)
    if e.get("text"):
        _add(s, "Text").text = e["text"] + "\n"


def _page(template, p):
    root = ET.fromstring(template)
    shapes, connects = root.find(V + "Shapes"), root.find(V + "Connects")
    shapes.clear()
    connects.clear()
    lookup = {}
    for i, n in enumerate(
        sorted(p["nodes"], key=lambda n: 0 if n.get("sendToBack") else n.get("zOrder", 5)), 1
    ):
        _node(shapes, i, n)
        lookup[n["id"]] = (i, n)
    # Offset parallel edges, including opposing connections between the same pair.
    pairs = [tuple(sorted((e["from"], e["to"]))) for e in p["connections"]]
    total, used = Counter(pairs), Counter()
    for e, pair in zip(p["connections"], pairs):
        a, n = lookup[e["from"]]
        b, m = lookup[e["to"]]
        lane = (used[pair] + 0.5) / total[pair] - 0.5
        used[pair] += 1
        _line(shapes, len(shapes) + 1, e, _route(n, m, lane), connects, (a, b))
    for line in p["lines"]:
        path = [(line["x1"], line["y1"]), (line["x2"], line["y2"])]
        _line(shapes, len(shapes) + 1, line, path)
    for label in p["labels"]:
        _node(shapes, len(shapes) + 1, label, True)
    if not len(connects):
        root.remove(connects)
    return _xml(root)


def _xml(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def _view(view, p):
    view.set("ViewScale", "0.9")
    view.set("ViewCenterX", _val(p["pageWidth"] / 2))
    view.set("ViewCenterY", _val(p["pageHeight"] / 2))


def _metadata(parts, pages, title):
    cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
    dc = "http://purl.org/dc/elements/1.1/"
    core = ET.Element("{" + cp + "}coreProperties", nsmap={"cp": cp, "dc": dc})
    ET.SubElement(core, "{" + dc + "}title").text = title
    parts["docProps/core.xml"] = _xml(core)
    app = ET.fromstring(parts["docProps/app.xml"])
    app.find("{*}Application").text = "Visio Portable"
    app.find("{*}HeadingPairs/{*}vector/{*}variant/{*}i4").text = str(len(pages))
    titles = app.find("{*}TitlesOfParts/{*}vector")
    titles.remove(titles[0])
    for i, p in enumerate(pages):
        item = ET.Element(titles[0].tag)
        item.text = p["name"]
        titles.insert(i, item)
    titles.set("size", str(len(titles)))
    parts["docProps/app.xml"] = _xml(app)
    win = ET.fromstring(parts["visio/windows.xml"])
    _view(win[0], pages[0])
    win[0].find(V + "ShowGrid").text = "0"
    parts["visio/windows.xml"] = _xml(win)
    doc = ET.fromstring(parts["visio/document.xml"])
    face = doc.find(V + "FaceNames")
    fonts = {
        obj.get("fontName") or FONT
        for p in pages
        for group in ("nodes", "lines", "labels", "connections")
        for obj in p[group]
    }
    for font in sorted(fonts - {f.get("NameU") for f in face}):
        _add(face, "FaceName", NameU=font)
    doc.find(".//" + V + 'Cell[@N="DocLangID"]').set("V", "zh-CN")
    parts["visio/document.xml"] = _xml(doc)


def build_vsdx(spec, *, no_layout=False, strict=False) -> bytes:
    pages = prepare(spec, no_layout=no_layout, strict=strict)
    # Do not ship a binary stencil or a copy of the upstream repository.
    asset = files("vsdx").joinpath("media", "media.vsdx")
    skip = {"docProps/thumbnail.emf", "docProps/custom.xml"}
    with ZipFile(BytesIO(asset.read_bytes())) as archive:
        parts = {name: archive.read(name) for name in archive.namelist() if name not in skip}
    for path in ("_rels/.rels", "[Content_Types].xml"):
        root = ET.fromstring(parts[path])
        for e in list(root):
            if (
                e.get("Extension") == "emf"
                or e.get("Target") in skip
                or e.get("PartName", "").lstrip("/") in skip
            ):
                root.remove(e)
        parts[path] = _xml(root)
    _metadata(parts, pages, str(spec.get("title", "")))
    ct = ET.fromstring(parts["[Content_Types].xml"])
    page_type = ct.find('{*}Override[@PartName="/visio/pages/page1.xml"]')
    index = ET.fromstring(parts["visio/pages/pages.xml"])
    rels = ET.fromstring(parts["visio/pages/_rels/pages.xml.rels"])
    seed, rel = deepcopy(index[0]), deepcopy(rels[0])
    index.remove(index[0])
    rels.remove(rels[0])
    content = parts["visio/pages/page1.xml"]
    for num, p in enumerate(pages, 1):
        entry, link = deepcopy(seed), deepcopy(rel)
        entry.attrib.update({"ID": str(num - 1), "Name": p["name"], "NameU": f"Page-{num}"})
        _view(entry, p)
        for k, v in [("PageWidth", p["pageWidth"]), ("PageHeight", p["pageHeight"])]:
            entry.find(f'.//{V}Cell[@N="{k}"]').set("V", _val(v))
        rid = f"rId{num}"
        entry.find(V + "Rel").set(RID, rid)
        link.attrib.update({"Id": rid, "Target": f"page{num}.xml"})
        index.append(entry)
        rels.append(link)
        part = f"visio/pages/page{num}.xml"
        if num > 1:
            override = deepcopy(page_type)
            override.set("PartName", "/" + part)
            ct.append(override)
            parts[f"visio/pages/_rels/page{num}.xml.rels"] = parts["visio/pages/_rels/page1.xml.rels"]
        parts[part] = _page(content, p)
    parts["visio/pages/pages.xml"] = _xml(index)
    parts["visio/pages/_rels/pages.xml.rels"] = _xml(rels)
    parts["[Content_Types].xml"] = _xml(ct)
    return pack(parts)
