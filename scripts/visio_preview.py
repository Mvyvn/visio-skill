"""Render one page of a trusted, preflighted VSDX without modifying the source."""

import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from PIL import Image

_MAX_SIDE = 6400
_TOO_LARGE = f"Preview exceeds {_MAX_SIDE} pixels on one side; lower the DPI."


def preview_tools() -> dict[str, str | None]:
    """Locate native tools without starting them; PDFium is a separate Python extra."""
    if sys.platform != "win32":
        return {
            "soffice": shutil.which("soffice") or shutil.which("libreoffice"),
            "pdftoppm": shutil.which("pdftoppm"),
        }

    office = shutil.which("soffice.com") or shutil.which("soffice.exe")
    poppler = shutil.which("pdftoppm.exe")
    for key in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"):
        root = os.environ.get(key)
        if not root:
            continue
        for name in ("soffice.com", "soffice.exe"):
            candidate = Path(root, "LibreOffice", "program", name)
            if not office and candidate.is_file():
                office = str(candidate)
        for folder in ("Library/bin", "bin"):
            candidate = Path(root, "poppler", folder, "pdftoppm.exe")
            if not poppler and candidate.is_file():
                poppler = str(candidate)
    return {"soffice": office, "pdftoppm": poppler}


def _run(label: str, args: list[str], output: Path, deadline: float) -> None:
    remaining = deadline - time.monotonic()
    if remaining <= 0:
        raise RuntimeError(f"Preview timed out before starting {label}")
    try:
        result = subprocess.run(args, check=False, capture_output=True, timeout=remaining)
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError(f"{label} timed out rendering the preview") from exc
    except OSError as exc:
        raise RuntimeError(f"Cannot run {label}: {exc}") from exc
    if result.returncode or not output.is_file() or not output.stat().st_size:
        detail = (result.stderr or result.stdout)[-600:].decode(errors="replace").strip()
        reason = f"exit {result.returncode}" if result.returncode else f"missing/empty {output.name}"
        raise RuntimeError(f"{label} failed ({reason}): {detail}")


def _pdfium(pdf: Path, png: Path, page: int, dpi: int) -> None:
    # Run out of process so the same deadline also applies to native PDFium code.
    try:
        import pypdfium2
    except ImportError:
        sys.exit("Install Poppler (pdftoppm) or pip install pypdfium2, or supply a PNG.")
    with pypdfium2.PdfDocument(pdf) as doc:
        if not 1 <= page <= len(doc):
            sys.exit(f"Page {page} not found ({len(doc)} pages)")
        selected = doc[page - 1]
        scale = dpi / 72
        if max(selected.get_size()) * scale > _MAX_SIDE:
            sys.exit(_TOO_LARGE)
        selected.render(scale=scale).to_pil().save(png, dpi=(dpi, dpi))


def _check_png(png: Path) -> None:
    try:
        with Image.open(png, formats=["PNG"]) as image:
            if max(image.size) > _MAX_SIDE:
                raise RuntimeError(_TOO_LARGE)
            # Both renderers produce opaque RGB on a white background.
            if image.mode != "RGB":
                raise RuntimeError(f"Unexpected preview PNG mode: {image.mode}")
            if all(low == high for low, high in image.getextrema()):
                raise RuntimeError("Blank preview; check page number or supply a PNG.")
    except (OSError, Image.DecompressionBombError) as exc:
        raise RuntimeError(f"Invalid preview PNG: {exc}") from exc


def render_png(vsdx: bytes, *, page: int = 1, dpi: int = 300, timeout: float = 90.0) -> bytes:
    """Return a PNG of a one-based page. Both commands share a timeout in seconds."""
    if not isinstance(vsdx, bytes) or not vsdx:
        raise ValueError("Expected non-empty VSDX bytes")
    if type(page) is not int or not 1 <= page <= 2**31 - 1:
        raise ValueError("page must be a positive 1-based integer within the 32-bit range")
    if type(dpi) is not int or not 1 <= dpi <= 600:
        raise ValueError("dpi must be an integer from 1 to 600")
    if type(timeout) not in (int, float) or not 0 < timeout <= 86400:
        raise ValueError("timeout must be positive and at most 86400 seconds")

    tools = preview_tools()
    office, poppler = tools["soffice"], tools["pdftoppm"]
    if not office:
        raise RuntimeError("Install LibreOffice Draw (soffice) on PATH or supply a PNG.")
    from visio_package import preview_source

    selected = preview_source(vsdx, page)
    deadline = time.monotonic() + timeout
    try:
        with tempfile.TemporaryDirectory(prefix="visio-") as tmp:
            root = Path(tmp).resolve()
            source = root / "diagram.vsdx"
            pdf, png = source.with_suffix(".pdf"), source.with_suffix(".png")
            source.write_bytes(selected)
            _run(
                "LibreOffice Draw",
                [
                    office,
                    f"-env:UserInstallation={(root / 'profile').as_uri()}",
                    "--headless",
                    "--convert-to",
                    "pdf:draw_pdf_Export",
                    "--outdir",
                    str(root),
                    str(source),
                ],
                pdf,
                deadline,
            )
            if poppler:
                # Limit allocation before decoding. Reject the extra sentinel pixel
                # rather than returning a silently cropped diagram.
                limit = str(_MAX_SIDE + 1)
                _run(
                    "pdftoppm",
                    [
                        poppler,
                        "-f",
                        "1",
                        "-l",
                        "1",
                        "-singlefile",
                        "-png",
                        "-r",
                        str(dpi),
                        "-W",
                        limit,
                        "-H",
                        limit,
                        str(pdf),
                        str(png.with_suffix("")),
                    ],
                    png,
                    deadline,
                )
            else:
                _run(
                    "pypdfium2",
                    [
                        sys.executable,
                        str(Path(__file__).resolve()),
                        "--pdfium",
                        str(pdf),
                        str(png),
                        "1",
                        str(dpi),
                    ],
                    png,
                    deadline,
                )
            _check_png(png)
            return png.read_bytes()
    except OSError as exc:
        raise RuntimeError(f"Preview file error: {exc}") from exc


if __name__ == "__main__" and len(sys.argv) == 6 and sys.argv[1] == "--pdfium":
    _pdfium(Path(sys.argv[2]), Path(sys.argv[3]), int(sys.argv[4]), int(sys.argv[5]))
