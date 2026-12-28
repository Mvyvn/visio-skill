"""Generate, render, embed or check an editable Visio drawing without COM."""

import argparse
import json
import sys
from importlib import metadata, resources, util
from pathlib import Path


def _doctor():
    print("Python", sys.version.split()[0], sys.platform, sys.executable)
    required = ("vsdx", "lxml", "Pillow", "python-docx")
    missing = []
    for name in (*required, "pypdfium2"):
        try:
            version = metadata.version(name)
        except metadata.PackageNotFoundError:
            version = "not installed"
            if name in required:
                missing.append(name)
        print(f"{name}: {version}")
    if "vsdx" not in missing and not resources.files("vsdx").joinpath("media", "media.vsdx").is_file():
        missing.append("vsdx==0.6.1 (template)")
    if "Pillow" not in missing:
        from visio_preview import preview_tools

        tools = preview_tools()
        print("LibreOffice:", tools["soffice"] or "not found")
        print("Poppler:", tools["pdftoppm"] or "not found")
        if not (tools["soffice"] and (tools["pdftoppm"] or util.find_spec("pypdfium2"))):
            print("Automatic PNG rendering unavailable. Use word --png with a matching PNG.")
    if missing:
        raise ValueError("Install requirements-portable.txt; missing: " + ", ".join(missing))


def _path(path, suffix, *, output=False):
    if path.suffix.casefold() != suffix:
        raise ValueError(f"Expected a {suffix} path: {path}")
    if output and (path.exists() or path.is_symlink()):
        raise ValueError(f"Refusing to overwrite {path}; choose a new output name")
    return path


def _read(path, suffix, limit=128):
    _path(path, suffix)
    if not path.is_file() or path.stat().st_size > limit * 1024 * 1024:
        raise ValueError(f"Expected a regular file up to {limit} MiB: {path}")
    return path.read_bytes()


def _unique(items):
    obj = {}
    for key, value in items:
        if key in obj:
            raise ValueError(f"Duplicate JSON key: {key}")
        obj[key] = value
    return obj


def _preview_options(parser):
    parser.add_argument(
        "--page", type=int, default=1, help="Preview page, starting at 1; embeds the complete file"
    )
    parser.add_argument(
        "--dpi", type=int, default=300, help="Resolution for automatic rendering (default 300)"
    )


def _word_options(parser):
    parser.add_argument(
        "--mode", choices=("embed", "picture"), help="Editable object (default) or PNG only"
    )
    parser.add_argument("--template", type=Path, help="Append to a copy of this trusted DOCX")
    parser.add_argument("--marker", help="Replace one plain dedicated paragraph in the template instead")
    parser.add_argument("--width-cm", type=float, help="Figure width in cm (default 14)")
    parser.add_argument("--title", help="Optional heading above the diagram")
    parser.add_argument("--caption", help="Optional caption below the diagram")


def _parser():
    parser = argparse.ArgumentParser(description=__doc__)
    subs = parser.add_subparsers(dest="action", required=True)
    subs.add_parser("doctor", help="List portable dependencies and optional rendering tools")
    draw = subs.add_parser("draw", help="JSON to VSDX, optionally also PNG and DOCX")
    draw.add_argument("source", type=Path)
    draw.add_argument("output", type=Path)
    draw.add_argument("--strict", action="store_true", help="Reject overlapping node rectangles")
    draw.add_argument("--no-layout", action="store_true", help="Require explicit x/y for standard nodes")
    draw.add_argument("--diagnostics", action="store_true", help="Show page and glue counts")
    draw.add_argument("--preview", type=Path, help="Also write the rendered PNG")
    draw.add_argument("--word", type=Path, help="Also write a DOCX")
    _preview_options(draw)
    _word_options(draw)
    render = subs.add_parser("render", help="Render a trusted VSDX to PNG")
    render.add_argument("source", type=Path)
    render.add_argument("preview", type=Path)
    _preview_options(render)
    word = subs.add_parser("word", help="Insert a trusted VSDX into a new or existing Word document")
    word.add_argument("source", type=Path)
    word.add_argument("word", type=Path)
    word.add_argument(
        "--png", type=Path, help="Use a provided PNG instead of rendering; verify the match yourself"
    )
    _preview_options(word)
    _word_options(word)
    check = subs.add_parser(
        "check", help="Check Visio package; optionally verify an embedded copy byte-for-byte"
    )
    check.add_argument("source", type=Path)
    check.add_argument("--word", dest="check_word", type=Path)
    return parser


def _run(args):
    if args.action == "doctor":
        return _doctor()
    from visio_package import inspect_vsdx

    draw = args.action == "draw"
    word = getattr(args, "word", None)
    preview = getattr(args, "preview", None)
    if draw:
        _path(args.output, ".vsdx", output=True)
        if not word and any(
            v is not None
            for v in (args.template, args.marker, args.mode, args.title, args.caption, args.width_cm)
        ):
            raise ValueError("Word options require --word FILE.docx")
        if not (word or preview) and (args.page != 1 or args.dpi != 300):
            raise ValueError("Page and DPI options require --preview or --word")
    if word:
        _path(word, ".docx", output=True)
        if args.marker is not None and not args.template:
            raise ValueError("--marker requires --template")
    if preview:
        _path(preview, ".png", output=True)
    outputs = {}
    if draw:
        from visio_vsdx import build_vsdx

        spec = json.loads(_read(args.source, ".json", 8).decode("utf-8-sig"), object_pairs_hook=_unique)
        source = build_vsdx(spec, strict=args.strict, no_layout=args.no_layout)
        outputs[args.output] = source
    else:
        source = _read(args.source, ".vsdx", 64)
    pages = inspect_vsdx(source)
    if args.action == "check" or getattr(args, "diagnostics", False):
        info = {"pages": pages}
        if getattr(args, "check_word", None):
            from visio_word import verify_embedding

            info["matching_embeds"] = verify_embedding(_read(args.check_word, ".docx"), source)
        print(json.dumps(info, ensure_ascii=False))
    if preview or word:
        if not 1 <= args.page <= len(pages):
            raise ValueError(f"Choose a preview page between 1 and {len(pages)}")
        if getattr(args, "png", None):
            if args.page != 1 or args.dpi != 300:
                raise ValueError("--png provides the exact preview; do not combine with --page or --dpi")
            png = _read(args.png, ".png", 64)
        else:
            from visio_preview import render_png

            png = render_png(source, page=args.page, dpi=args.dpi)
        if preview:
            outputs[preview] = png
        if word:
            from visio_word import create_docx, verify_embedding

            doc = create_docx(
                source,
                png,
                template=_read(args.template, ".docx") if args.template else None,
                marker=args.marker,
                mode=args.mode or "embed",
                title=args.title,
                caption=args.caption,
                width_cm=14 if args.width_cm is None else args.width_cm,
            )
            if args.mode != "picture":
                verify_embedding(doc, source)
            outputs[word] = doc
    # No output is opened until all requested conversions and checks succeeded.
    for path, data in outputs.items():
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("xb") as f:
            f.write(data)
        print(path.absolute())


def main(argv=None):
    parser = _parser()
    try:
        _run(parser.parse_args(argv))
    except ImportError as exc:
        parser.error(f"{exc}. Install with python -m pip install -r requirements-portable.txt")
    except (TypeError, ValueError, RuntimeError, OSError) as exc:
        parser.error(str(exc))


if __name__ == "__main__":
    main()
