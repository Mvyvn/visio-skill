"""Offline structural tests; no Word, Visio, renderer or filesystem fixtures needed."""

import sys
import unittest
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from lxml import etree as ET
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from visio_word import create_docx

MAIN = "word/document.xml"
LINKS = "word/_rels/document.xml.rels"
TYPES = "[Content_Types].xml"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
O = "{urn:schemas-microsoft-com:office:office}"
V = "{urn:schemas-microsoft-com:vml}"


def save(doc):
    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


def pack(parts):
    buf = BytesIO()
    with ZipFile(buf, "w", ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return buf.getvalue()


def unpack(data):
    with ZipFile(BytesIO(data)) as z:
        return {name: z.read(name) for name in z.namelist()}


class VisioWordTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        # Only the envelope matters here; the caller preflights Visio page content.
        cls.source = pack(
            {
                TYPES: '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/></Types>',
                "_rels/.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/2010/relationships/document" '
                'Target="visio/document.xml"/></Relationships>',
                "visio/document.xml": '<VisioDocument xmlns="http://schemas.microsoft.com/office/visio/2012/main"/>',
            }
        )
        buf = BytesIO()
        Image.new("RGB", (100, 50), "white").save(buf, "PNG")
        cls.png = buf.getvalue()

    def make(self, **kwargs):
        return create_docx(self.source, self.png, **kwargs)

    def test_embed(self):
        result = self.make()
        doc = Document(BytesIO(result))
        self.assertEqual([p.text for p in doc.paragraphs], [""])
        self.assertEqual(doc.paragraphs[0].alignment, 1)
        self.assertAlmostEqual(doc.sections[0].page_width.cm, 21, places=2)
        self.assertAlmostEqual(doc.sections[0].page_height.cm, 29.7, places=2)
        parts = unpack(result)
        self.assertEqual(
            ET.fromstring(parts["word/settings.xml"]).find(qn("w:zoom")).get(qn("w:percent")), "100"
        )
        self.assertTrue(
            any(
                c.get("Extension") == "png" and c.get("ContentType") == "image/png"
                for c in ET.fromstring(parts[TYPES])
            )
        )
        obj = ET.fromstring(parts[MAIN]).find(".//" + qn("w:object"))
        self.assertEqual(obj.get(qn("w:dxaOrig")), str(Cm(14).twips))
        self.assertEqual(obj.get(qn("w:dyaOrig")), str(Cm(7).twips))
        shape, ole = obj.find(V + "shape"), obj.find(O + "OLEObject")
        self.assertEqual(ole.get("ProgID"), "Visio.Drawing.15")
        self.assertEqual(ole.get("Type"), "Embed")
        self.assertEqual(ole.get("ShapeID"), shape.get("id"))
        self.assertEqual(shape.get("type"), "#" + obj.find(V + "shapetype").get("id"))
        rels = {r.get("Id"): r for r in ET.fromstring(parts[LINKS])}
        types = {t.get("PartName"): t.get("ContentType") for t in ET.fromstring(parts[TYPES])}
        for element, kind, mime, data in (
            (ole, "package", "application/vnd.ms-visio.drawing", self.source),
            (shape.find(V + "imagedata"), "image", "image/png", self.png),
        ):
            rel = rels[element.get(qn("r:id"))]
            self.assertEqual(rel.get("Type"), R + "/" + kind)
            self.assertNotEqual(rel.get("TargetMode"), "External")
            path = "word/" + rel.get("Target")
            self.assertEqual(types["/" + path], mime)
            self.assertEqual(parts[path], data)

    def test_picture_and_labels(self):
        result = self.make(mode="picture", width_cm=8, title="A & B", caption="图 <1>")
        doc = Document(BytesIO(result))
        self.assertEqual([p.text for p in doc.paragraphs], ["A & B", "", "图 <1>"])
        self.assertEqual(doc.inline_shapes[0].width, Cm(8))
        self.assertEqual(doc.inline_shapes[0].height, Cm(4))
        parts = unpack(result)
        self.assertFalse(any(n.startswith("word/embeddings/") for n in parts))
        self.assertNotIn(b"OLEObject", parts[MAIN])
        self.assertNotIn(b'/package"', parts[LINKS])
        self.assertIn(self.png, parts.values())

    def test_table_marker_then_append_preserves_other_parts(self):
        doc = Document()
        doc.add_paragraph("原文")
        doc.sections[0].header.paragraphs[0].text = "页眉"
        doc.add_section()
        p = doc.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
        p.style = "Caption"
        p.add_run("{{图").bold = True
        p.add_run("}}")
        original = unpack(save(doc))
        original["word/media/VisioPreview1.png"] = self.png
        original["customXml/untouched.xml"] = b"<keep/>"
        first = self.make(template=pack(original), marker="{{图}}", title="标题", caption="图注")
        second = self.make(template=first)
        third = self.make(template=second, mode="picture")
        result = self.make(template=third, mode="picture")
        parts = unpack(result)
        for name in original.keys() - {MAIN, LINKS, TYPES}:
            self.assertEqual(parts[name], original[name], name)
        doc = Document(BytesIO(result))
        self.assertEqual(len(doc.sections), 2)
        self.assertEqual(doc.paragraphs[0].text, "原文")
        cell = doc.tables[0].cell(0, 0)
        self.assertEqual(cell.text, "标题\n\n图注")
        self.assertEqual(cell.paragraphs[1].style.name, "Caption")
        root = ET.fromstring(parts[MAIN])
        self.assertEqual(root.find(qn("w:body"))[-1].tag, qn("w:sectPr"))
        for tag, attr in (
            (O + "OLEObject", "ObjectID"),
            (V + "shape", "id"),
            (V + "shapetype", "id"),
            (qn("wp:docPr"), "id"),
        ):
            self.assertEqual(len({e.get(attr) for e in root.iter(tag)}), 2)
        links = ET.fromstring(parts[LINKS])
        self.assertEqual(len({e.get("Id") for e in links}), len(links))
        self.assertEqual(sum(n.startswith("word/embeddings/") for n in parts), 2)
        self.assertEqual(sum(n.startswith("word/media/") for n in parts), 5)

    def test_unsafe_marker(self):
        for case in ("missing", "duplicate", "partial", "bookmark", "break", "field", "section", "tab"):
            with self.subTest(case=case), self.assertRaises(ValueError):
                doc = Document()
                p = doc.add_paragraph("marker")
                if case == "duplicate":
                    doc.add_table(rows=1, cols=1).cell(0, 0).text = "marker"
                elif case == "partial":
                    p.add_run(" after")
                elif case == "bookmark":
                    p._p.append(OxmlElement("w:bookmarkStart"))
                elif case == "break":
                    p.add_run().add_break()
                elif case == "field":
                    p.add_run()._r.append(OxmlElement("w:fldChar"))
                elif case == "section":
                    p._p.get_or_add_pPr().append(OxmlElement("w:sectPr"))
                elif case == "tab":
                    p.add_run().add_tab()
                self.make(template=save(doc), marker="other" if case == "missing" else "marker")

    def test_body_marker_ignores_header_and_reserves_its_ids(self):
        doc = Document()
        doc.add_paragraph("before")
        doc.add_paragraph("marker")
        doc.add_paragraph("after")
        header = doc.sections[0].header.paragraphs[0]
        header.add_run("marker").add_picture(BytesIO(self.png))
        header._p.find(".//" + qn("wp:docPr")).set("id", "1025")
        data = self.make(template=save(doc), marker="marker", mode="picture")
        result = Document(BytesIO(data))
        self.assertEqual([p.text for p in result.paragraphs], ["before", "", "after"])
        self.assertEqual(result.sections[0].header.paragraphs[0].text, "marker")
        self.assertNotEqual(result.inline_shapes[0]._inline.docPr.id, 1025)

    def test_bad_package(self):
        parts = unpack(save(Document()))
        for name, bad in (
            ("..//bad", b""),
            ("word/DOCUMENT.xml", b""),
            ("large.bin", bytes(2_000_000)),
            (MAIN, b"<bad"),
            ("_rels/.rels", parts["_rels/.rels"].replace(b'/officeDocument"', b'/unknown"')),
            (TYPES, parts[TYPES].replace(b"document.main+xml", b"document.macroEnabled.main+xml")),
            (MAIN, b"<!DOCTYPE document>" + parts[MAIN].split(b"?>", 1)[1]),
            (LINKS, parts[LINKS].replace(b"styles.xml", b"absent.xml")),
        ):
            with self.subTest(name=name), self.assertRaises(ValueError):
                self.make(template=pack({**parts, name: bad}))

    def test_bad_inputs(self):
        for options in (
            {"mode": "invalid"},
            {"width_cm": float("nan")},
            {"width_cm": 0},
            {"marker": "absent"},
            {"template": b"invalid"},
        ):
            with self.subTest(options=options), self.assertRaises(ValueError):
                self.make(**options)
        for source, preview in ((b"bad", self.png), (self.source, self.png[:50])):
            with self.assertRaises(ValueError):
                create_docx(source, preview)


if __name__ == "__main__":
    unittest.main()
