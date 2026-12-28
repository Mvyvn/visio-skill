"""Offline preview tests. No installed office suite or PDF tools required."""

import io
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import visio_preview as preview


class DiscoveryTests(unittest.TestCase):
    @patch.object(sys, "platform", "win32")
    @patch("shutil.which", return_value=None)
    def test_windows_install_folders(self, which):
        with (
            tempfile.TemporaryDirectory() as tmp,
            patch.dict(os.environ, {"ProgramFiles": tmp}, clear=True),
        ):
            office = Path(tmp, "LibreOffice/program/soffice.com")
            poppler = Path(tmp, "poppler/Library/bin/pdftoppm.exe")
            for path in (office, poppler):
                path.parent.mkdir(parents=True)
                path.touch()
            self.assertEqual(preview.preview_tools(), {"soffice": str(office), "pdftoppm": str(poppler)})

    @patch.object(sys, "platform", "linux")
    @patch("shutil.which", return_value=None)
    def test_missing_tools(self, which):
        self.assertEqual(preview.preview_tools(), {"soffice": None, "pdftoppm": None})
        with self.assertRaisesRegex(RuntimeError, "LibreOffice"):
            preview.render_png(b"diagram")
        which.side_effect = {"libreoffice": "draw", "pdftoppm": "poppler"}.get
        self.assertEqual(preview.preview_tools(), {"soffice": "draw", "pdftoppm": "poppler"})


class RenderTests(unittest.TestCase):
    def setUp(self):
        self.tools = {"soffice": "office path", "pdftoppm": "poppler"}
        self.image = Image.new("RGB", (20, 30), "white")
        self.image.putpixel((10, 10), (0, 0, 0))
        tools = patch.object(preview, "preview_tools", return_value=self.tools)
        tools.start()
        self.addCleanup(tools.stop)
        select = patch("visio_package.preview_source", return_value=b"diagram")
        self.selection = select.start()
        self.addCleanup(select.stop)
        runner = patch("subprocess.run", side_effect=self.fake_run)
        self.run_mock = runner.start()
        self.addCleanup(runner.stop)

    def fake_run(self, args, **kwargs):
        self.assertFalse(kwargs.get("shell"))
        if args[0] == "office path":
            source = Path(args[-1])
            self.assertEqual(source.read_bytes(), b"diagram")
            self.assertIn(f"-env:UserInstallation={(source.parent / 'profile').as_uri()}", args)
            source.with_suffix(".pdf").write_bytes(b"%PDF")
        else:
            png = Path(args[-3]) if "--pdfium" in args else Path(args[-1] + ".png")
            self.image.save(png)
        return subprocess.CompletedProcess(args, 0, b"", b"")

    def test_page_dpi_deadline_and_cleanup(self):
        with patch.object(preview.time, "monotonic", side_effect=[1, 2, 3]):
            png = preview.render_png(b"diagram", page=2, dpi=180, timeout=10)
        self.assertEqual(Image.open(io.BytesIO(png)).size, (20, 30))
        office, poppler = self.run_mock.call_args_list
        self.assertEqual([office.kwargs["timeout"], poppler.kwargs["timeout"]], [9, 8])
        self.assertFalse(Path(office.args[0][-1]).parent.exists())
        args = poppler.args[0]
        self.selection.assert_called_once_with(b"diagram", 2)
        for key, value in (("-f", "1"), ("-l", "1"), ("-r", "180"), ("-W", "6401"), ("-H", "6401")):
            self.assertEqual(args[args.index(key) + 1], value)

    def test_optional_backend(self):
        self.tools["pdftoppm"] = None
        preview.render_png(b"diagram")
        args = self.run_mock.call_args.args[0]
        self.assertIn("--pdfium", args)
        self.assertEqual(args[-2:], ["1", "300"])
        with patch.dict(sys.modules, {"pypdfium2": None}), self.assertRaisesRegex(SystemExit, "Poppler"):
            preview._pdfium(Path("unused"), Path("unused"), 1, 300)

    def test_invalid_parameters(self):
        for options in (
            {"page": 0},
            {"page": True},
            {"dpi": 601},
            {"dpi": 0},
            {"timeout": float("nan")},
            {"timeout": -1},
        ):
            with self.subTest(options=options), self.assertRaises(ValueError):
                preview.render_png(b"diagram", **options)
        self.run_mock.assert_not_called()

    def test_command_failures(self):
        for result, message in (
            (subprocess.TimeoutExpired("office", 1), "timed out"),
            (FileNotFoundError(), "Cannot run"),
            (subprocess.CompletedProcess([], 1, b"", b"bad file"), "bad file"),
            (subprocess.CompletedProcess([], 0, b"", b""), "missing/empty"),
        ):
            self.run_mock.side_effect = [result]
            with self.subTest(message=message), self.assertRaisesRegex(RuntimeError, message):
                preview.render_png(b"diagram")

    def test_nonzero_even_with_png(self):
        def fail(args, **kwargs):
            result = self.fake_run(args, **kwargs)
            if args[0] == "poppler":
                result.returncode = 2
            return result

        self.run_mock.side_effect = fail
        with self.assertRaisesRegex(RuntimeError, "pdftoppm failed.*exit 2"):
            preview.render_png(b"diagram")

    def test_no_blank_or_cropped_preview(self):
        for size, message in (((10, 10), "Blank"), ((6401, 1), "lower the DPI")):
            self.image = Image.new("RGB", size, "white")
            with self.subTest(size=size), self.assertRaisesRegex(RuntimeError, message):
                preview.render_png(b"diagram")


if __name__ == "__main__":
    unittest.main()
