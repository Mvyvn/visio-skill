"""Portable integration tests; set VISIO_RENDER_TESTS=1 to exercise real renderers."""

import io
import json
import os
import sys
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from copy import deepcopy
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

import vsdx
from docx import Document
from lxml import etree as ET
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from visio_layout import prepare
from visio_package import DRAWING, TYPES, V, inspect_vsdx, pack, unpack
from visio_portable import main
from visio_preview import render_png
from visio_vsdx import build_vsdx
from visio_word import verify_embedding


def example(name="flow"):
    return json.loads((ROOT / "examples" / f"portable-{name}.json").read_bytes())


def simple():
    return {
        "nodes": [
            {"id": 1, "text": "中文 & <A>", "x": 1, "y": 1},
            {"id": 2, "text": "B", "x": 1, "y": 4},
        ],
        "connections": [{"from": 1, "to": "2", "text": "↑"}],
    }


def two_pages():
    return {
        "pages": [
            simple(),
            {
                "name": "第二页",
                "pageWidth": 4,
                "pageHeight": 2,
                "lines": [{"x1": 0.3, "y1": 0.4, "x2": 3.7, "y2": 0.4, "endArrow": 4}],
                "labels": [{"text": "文字", "x": 1, "y": 1, "w": 2}],
            },
        ]
    }


class DrawingTests(unittest.TestCase):
    def test_real_shapes_text_and_glue(self):
        spec = example()
        original = deepcopy(spec)
        data = build_vsdx(spec, strict=True)
        self.assertEqual(spec, original)
        self.assertEqual(inspect_vsdx(data), [{"name": "文档插图", "shapes": 14, "glued_ends": 14}])
        with ZipFile(io.BytesIO(data)) as z:
            self.assertIsNone(z.testzip())
            self.assertFalse(
                any(n.startswith(("visio/media/", "docProps/thumbnail")) for n in z.namelist())
            )
            root = ET.fromstring(z.read("visio/pages/page1.xml"))
            self.assertIsNone(root.prefix)
            nodes = spec["pages"][0]["nodes"]
            shapes = list(root.iter(V + "Shape"))
            self.assertEqual(
                [s.findtext(V + "Text").rstrip() for s in shapes[:7]], [n["text"] for n in nodes]
            )
            for i, s in enumerate(shapes[7:], 8):
                ends = root.findall(f'.//{V}Connect[@FromSheet="{i}"]')
                self.assertEqual({r.get("FromCell") for r in ends}, {"BeginX", "EndX"})
                self.assertEqual(s.get("Master"), "2")
                self.assertIn("_WALKGLUE", s.find(f'{V}Cell[@N="BeginX"]').get("F"))

    def test_multipage_independent_reader(self):
        data = build_vsdx(two_pages())
        info = inspect_vsdx(data)
        self.assertEqual([p["shapes"] for p in info], [3, 2])
        with tempfile.TemporaryDirectory() as tmp:
            f = Path(tmp) / "test.vsdx"
            f.write_bytes(data)
            with vsdx.VisioFile(str(f)) as doc:
                self.assertEqual([p.name for p in doc.pages], ["Page-1", "第二页"])
                self.assertEqual(len(doc.pages[0].connects), 2)
                self.assertIsNotNone(doc.pages[0].find_shape_by_text("中文 & <A>"))
                self.assertIsNotNone(doc.pages[1].find_shape_by_text("文字"))

    def test_sequence_and_return(self):
        spec = example("sequence")
        p = prepare(spec)[0]
        self.assertEqual(len(p["lines"]), 7)
        self.assertEqual([line["dash"] for line in p["lines"][-4:]], [1, 1, 2, 2])
        self.assertEqual(inspect_vsdx(build_vsdx(spec))[0]["shapes"], 10)
        spec["messages"][0]["to"] = "missing"
        with self.assertRaises(ValueError):
            build_vsdx(spec)

    def test_bidirectional_arrows_are_not_coincident(self):
        spec = simple()
        spec["connections"].append({"from": 2, "to": 1})
        parts, _ = unpack(build_vsdx(spec), DRAWING)
        root = ET.fromstring(parts["visio/pages/page1.xml"])
        lines = root.findall(f'.//{V}Shape[@Master="2"]')

        def cell(line, key):
            return float(line.find(f'{V}Cell[@N="{key}"]').get("V"))

        self.assertNotEqual(cell(lines[0], "BeginX"), cell(lines[1], "BeginX"))
        self.assertGreater(cell(lines[0], "Height"), 0)
        self.assertLess(cell(lines[1], "Height"), 0)

    def test_grid_layers_and_no_layout(self):
        grid = {
            "layout": {"engine": "grid"},
            "nodes": [{"id": "a", "grid": [0, 0]}, {"id": "b", "grid": [0, 1]}],
        }
        a, b = prepare(grid)[0]["nodes"]
        self.assertLess(a["x"], b["x"])
        with self.assertRaises(ValueError):
            prepare(grid, no_layout=True)
        grid["nodes"][1]["grid"] = [0, 0]
        with self.assertRaisesRegex(ValueError, "Duplicate grid"):
            prepare(grid)
        for direction, axis, delta in [("LR", "x", 1), ("RL", "x", -1), ("TB", "y", -1), ("BT", "y", 1)]:
            a, b = prepare(
                {
                    "layout": {"engine": "hierarchical", "direction": direction},
                    "nodes": [{"id": "a", "layer": 0}, {"id": "b", "layer": 1}],
                }
            )[0]["nodes"]
            self.assertGreater((b[axis] - a[axis]) * delta, 0)

    def test_invalid_specs(self):
        base = simple()
        n = {"id": "a", "x": 1, "y": 1}
        for spec in (
            {},
            {"pages": []},
            {"pages": [base, base, {"name": "Page-1", "nodes": [n]}]},
            {"nodes": [n, n]},
            {"nodes": [n, {**n, "id": "b"}]},
            {"nodes": [{**n, "w": 0}]},
            {"nodes": [{**n, "line": "red"}]},
            {"nodes": [{**n, "x": float("nan")}]},
            {"nodes": [{**n, "shape": "bitmap"}]},
            {"nodes": [{**n, "master": "unknown"}]},
            {"nodes": [n], "connections": [{"from": "a", "to": "missing"}]},
            {"nodes": [n], "connections": [{"from": "a", "to": "a"}]},
            {**base, "stencils": [{"file": "a.vssx"}]},
            {**base, "pageWidth": 0.5},
            {**base, "pageHeight": float("inf")},
            {"nodes": [{"id": 1}]},
        ):
            with self.subTest(spec=spec), self.assertRaises(ValueError):
                build_vsdx(spec, strict=True)

    def test_malformed_or_external_package(self):
        parts, _ = unpack(build_vsdx(simple()), DRAWING)
        f = "visio/pages/page1.xml"
        rel = "visio/pages/_rels/pages.xml.rels"
        for path, bad in [
            ("visio/vbaProject.bin", b"fake"),
            ("VISIO/pages/Page1.xml", parts[f]),
            (rel, parts[rel].replace(b" Target=", b' TargetMode="External" Target=')),
            (f, parts[f].replace(b'ToSheet="1"', b'ToSheet="99"')),
            (TYPES, parts[TYPES].replace(b"drawing.main", b"drawing.macroEnabled.main")),
        ]:
            with self.subTest(path=path), self.assertRaises(ValueError):
                inspect_vsdx(pack({**parts, path: bad}))


class CliTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name) / "含 空格"
        self.root.mkdir()
        self.spec = self.root / "图.json"
        self.spec.write_text(json.dumps(simple()), encoding="utf-8-sig")
        self.v, self.png, self.w = (self.spec.with_suffix(s) for s in (".vsdx", ".png", ".docx"))
        buf = io.BytesIO()
        preview = Image.new("RGB", (20, 10), "white")
        preview.putpixel((1, 1), (0, 0, 0))
        preview.save(buf, "PNG")
        self.preview = buf.getvalue()

    def cli(self, *args):
        out = io.StringIO()
        with redirect_stdout(out), redirect_stderr(io.StringIO()):
            main(list(map(str, args)))
        return out.getvalue()

    def test_generate_embed_check_and_picture(self):
        with patch("visio_preview.render_png", return_value=self.preview) as render:
            self.cli("draw", self.spec, self.v, "--preview", self.png, "--word", self.w, "--strict")
            render.assert_called_once()
        self.assertEqual(self.png.read_bytes(), self.preview)
        self.assertEqual(json.loads(self.cli("check", self.v, "--word", self.w))["matching_embeds"], 1)
        with self.assertRaises(ValueError):
            verify_embedding(self.w.read_bytes(), b"wrong")
        static = self.root / "picture.docx"
        with patch("visio_preview.render_png", side_effect=AssertionError):
            self.cli("word", self.v, static, "--png", self.png, "--mode", "picture")
        self.assertEqual(len(Document(static).inline_shapes), 1)
        with self.assertRaises(SystemExit):
            self.cli("check", self.v, "--word", static)

    def test_failure_never_overwrites_source_or_existing_outputs(self):
        self.w.write_bytes(b"keep")
        with self.assertRaises(SystemExit):
            self.cli("draw", self.spec, self.v, "--word", self.w)
        self.assertFalse(self.v.exists())
        with (
            patch("visio_preview.render_png", side_effect=RuntimeError("no preview")),
            self.assertRaises(SystemExit),
        ):
            self.cli("draw", self.spec, self.v, "--preview", self.png)
        self.assertFalse(self.v.exists())
        self.cli("draw", self.spec, self.v)
        original = self.v.read_bytes()
        with self.assertRaises(SystemExit):
            self.cli("draw", self.spec, self.v)
        with self.assertRaises(SystemExit):
            self.cli("word", self.v, self.w, "--template", self.w)
        self.assertEqual(self.w.read_bytes(), b"keep")
        self.assertEqual(self.v.read_bytes(), original)

    def test_ambiguous_json_and_bad_options(self):
        self.spec.write_text(
            '{"title":"X","title":"Y","nodes":[{"id":1,"x":1,"y":1}]}', encoding="utf-8"
        )
        with self.assertRaises(SystemExit):
            self.cli("draw", self.spec, self.v)
        self.assertFalse(self.v.exists())
        self.spec.write_text(json.dumps(simple()), encoding="utf-8")
        for flags in [
            ("--mode", "picture"),
            ("--page", 2),
            ("--template", self.w),
            ("--word", self.w, "--marker", "x"),
        ]:
            with self.subTest(flags=flags), self.assertRaises(SystemExit):
                self.cli("draw", self.spec, self.v, *flags)
        self.assertFalse(self.v.exists())

    @unittest.skipUnless(
        os.environ.get("VISIO_RENDER_TESTS") == "1", "requires LibreOffice + PDF renderer"
    )
    def test_real_page_selection(self):
        data = build_vsdx(two_pages())
        with Image.open(io.BytesIO(render_png(data, page=2, dpi=120))) as image:
            self.assertLessEqual(abs(image.width - 480), 1)
            self.assertLessEqual(abs(image.height - 240), 1)
        self.cli("draw", self.spec, self.v, "--word", self.w, "--preview", self.png, "--dpi", 120)
        self.assertEqual(verify_embedding(self.w.read_bytes(), self.v.read_bytes()), 1)


if __name__ == "__main__":
    unittest.main()
