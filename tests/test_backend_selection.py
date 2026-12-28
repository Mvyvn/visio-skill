"""Offline entry-point tests. Never launch Visio, even on Windows."""

import importlib.util
import io
import sys
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from types import ModuleType
from unittest.mock import MagicMock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
loader = importlib.util.spec_from_file_location("entry", ROOT / "scripts/New-VisioDiagram.py")
entry = importlib.util.module_from_spec(loader)
loader.loader.exec_module(entry)


class BackendTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.output = Path(tmp.name) / "out.vsdx"
        self.spec = ROOT / "examples/workflow-spec.json"

    def run_cli(self, platform, *flags):
        args = ["entry", str(self.spec), str(self.output), *flags]
        with (
            patch.object(sys, "platform", platform),
            patch.object(sys, "argv", args),
            redirect_stdout(io.StringIO()),
        ):
            entry.main()

    def test_non_windows_automatic_and_windows_opt_in(self):
        portable = MagicMock()
        with patch.dict(sys.modules, {"visio_portable": portable, "win32com": None}):
            for platform, flags in [("linux", ()), ("win32", ("--backend", "portable"))]:
                self.run_cli(platform, *flags, "--strict", "--no-layout", "--diagnostics")
                portable.main.assert_called_once_with(
                    [
                        "draw",
                        "--no-layout",
                        "--strict",
                        "--diagnostics",
                        "--",
                        str(self.spec),
                        str(self.output),
                    ]
                )
                portable.reset_mock()

    def test_windows_default_preserves_com_without_portable_dependencies(self):
        com = ModuleType("win32com")
        com.client = MagicMock()
        app = com.client.gencache.EnsureDispatch.return_value
        # Only an in-memory COM test double is used; no user instance or real file.
        with patch.dict(
            sys.modules, {"win32com": com, "win32com.client": com.client, "visio_portable": None}
        ):
            self.run_cli("win32", "--no-layout")
        com.client.gencache.EnsureDispatch.assert_called_once_with("Visio.Application")
        doc = app.Documents.Add.return_value
        doc.SaveAs.assert_called_once_with(str(self.output.absolute()))
        doc.Close.assert_called_once()
        app.Quit.assert_called_once()

    def test_no_silent_switch_or_ignored_visible(self):
        for platform, args, message in [
            ("linux", ("--backend", "com"), "requires Windows"),
            ("linux", ("--visible",), "--visible requires"),
            ("win32", (), "pywin32"),
        ]:
            stderr = io.StringIO()
            with (
                self.subTest(platform=platform, args=args),
                patch.dict(sys.modules, {"win32com": None}),
                self.assertRaises(SystemExit),
                redirect_stderr(stderr),
            ):
                self.run_cli(platform, *args)
            self.assertIn(message, stderr.getvalue())
            self.assertFalse(self.output.exists())

    def test_existing_examples_and_stencils(self):
        from visio_package import inspect_vsdx

        for name, shape_count, glue_count in [
            ("workflow-spec", 18, 18),
            ("logic-diagram-style", 12, 14),
            ("example-sequence", 14, 0),
            ("image-reconstruction-overlay", 18, 0),
        ]:
            self.spec = ROOT / "examples" / (name + ".json")
            self.output = self.output.with_name(name + ".vsdx")
            self.run_cli(sys.platform, "--backend", "portable", "--strict")
            page = inspect_vsdx(self.output.read_bytes())[0]
            self.assertEqual((page["shapes"], page["glued_ends"]), (shape_count, glue_count))
        self.spec = ROOT / "examples/simple-stencil-test.json"
        self.output = self.output.with_name("stencil.vsdx")
        stderr = io.StringIO()
        with self.assertRaises(SystemExit), redirect_stderr(stderr):
            self.run_cli(sys.platform, "--backend", "portable")
        self.assertIn("stencil", stderr.getvalue().lower())
        self.assertFalse(self.output.exists())


if __name__ == "__main__":
    unittest.main()
