# Portable VSDX and Word / 跨平台绘图与插图

This backend creates native shapes, editable text and glued connectors. It does not launch Visio or Word. All file processing is local. Use trusted, macro-free inputs only. No existing output is overwritten. The portable CLI has the same syntax on Linux and Windows.

## 1. 环境 / Setup

Use Python 3.10+ in an isolated environment. Run from the skill root; `python` below means that environment's interpreter. Do not put a virtual environment into a release archive or commit it.

```sh
python -m pip install -r requirements-portable.txt
python scripts/visio_portable.py doctor
```

| Task | Requirements |
|---|---|
| Generate `.vsdx` | `lxml`, `vsdx==0.6.1` (uses its installed template, not its XML reserializer). No desktop applications. |
| Render a PNG | LibreOffice Draw with VSDX import, Pillow and Poppler `pdftoppm` or `pypdfium2`. Use a current, patched LibreOffice release. |
| Insert into Word | `python-docx`, `lxml`, Pillow and either automatic rendering or a supplied PNG. No Word/Visio required for creation. |
| Double-click to edit | Desktop Word on Windows with a registered Visio application and OLE allowed. Other clients may show a static preview. |

Debian/Ubuntu system packages for automatic rendering: `libreoffice-draw poppler-utils fonts-noto-cjk`; install `libreoffice-writer` for separate DOCX visual QA. For Windows install LibreOffice including Draw or supply a PNG. `soffice.com` / `soffice.exe` in the default Program Files locations are recognized. PDFium is installed on Windows by the requirements file. `doctor` locates tools; a real `render` is the check for working import filters and fonts. Install a Chinese font or expect substitution.

## 2. 命令 / Commands

```sh
# Just VSDX. No LibreOffice or COM needed.
python scripts/visio_portable.py draw examples/portable-flow.json out/flow.vsdx --strict --diagnostics
python scripts/visio_portable.py render out/flow.vsdx out/flow.png --page 1 --dpi 300

# New A4 document. A supplied matching PNG bypasses all external renderers.
python scripts/visio_portable.py word out/flow.vsdx out/embed.docx --png out/flow.png --width-cm 14 --caption "图 1  源图交付流程"
python scripts/visio_portable.py check out/flow.vsdx --word out/embed.docx
python scripts/visio_portable.py word out/flow.vsdx out/static.docx --png out/flow.png --mode picture

# One pass, rendering only once. Omit --preview to avoid writing a standalone PNG.
python scripts/visio_portable.py draw examples/portable-sequence.json out/sequence.vsdx --preview out/sequence.png --word out/sequence.docx --title "文档生成时序"

# Insert in a COPY of an existing document. Omit --marker to append before final section properties.
python scripts/visio_portable.py word out/flow.vsdx out/report.docx --template draft.docx --marker "{{VISIO}}" --width-cm 13
```

- `--mode embed` (default) writes an internal PNG preview and the **unaltered complete** drawing, not a path or hyperlink. It is a snapshot: changing the original file later does not change the Word object. `--mode picture` inserts only the preview, without removing objects already present in a template.
- `--page` is one-based and selects the preview only. `--dpi` defaults to 300; reduce it for large pages (maximum side 6400 px; Word input up to 40 MP). For mixed page sizes the renderer isolates the requested page in a disposable index. For background pages use `word --png` with a manually checked PNG. Do not mix manual PNG input with automatic rendering flags. The tool cannot prove that an externally supplied image represents the selected drawing.
- `--marker` requires exactly one dedicated plain paragraph in the main body or a table cell. Text may span formatting runs. Surrounding prose, duplicates, fields, bookmarks and section breaks are not replaced. Headers and footers are not insertion locations. Only the main document, its relationships, and content types are rewritten; other existing parts are retained. `--width-cm` defaults to 14, preserving aspect ratio. **Check table width and page height**; no auto-fit. Optional `--title` and `--caption` add plain paragraphs, not auto-numbered fields.
- 仅使用可信的标准非宏 VSDX 和过渡格式 DOCX，拒绝外部 VSDX 关系、签名包、重复路径及过大的压缩包。模板中的外部超链接会保留；这些检查不是安全沙箱。JSON 上限 8 MiB，源 VSDX/PNG 各 64 MiB，DOCX 128 MiB，单个包成员 64 MiB，解压合计 256 MiB。新建 Word 文件为 A4；原模板版式以模板为准。

## 3. 规格 / Supported JSON

UTF-8, optional BOM. Coordinates and dimensions are **inches**, origin at the lower-left, `x,y` are the shape's lower-left, not the center. `fontSize` and `lineWeight` are points. Example:

```json
{
  "pageWidth": 6.6, "pageHeight": 2,
  "nodes": [
    {"id":"in", "shape":"ellipse", "text":"采集", "x":0.3, "y":0.6, "w":2, "h":0.8},
    {"id":"out", "text":"存储", "x":4.3, "y":0.6, "w":2, "h":0.8, "fill":"#DEF6EF", "line":"#087765"}
  ],
  "connections": [{"from":"in", "to":"out", "text":"有效数据", "endArrow":4}]
}
```

- `type: standard` is the default. Use a single page at the top level **or** `pages:[{name,nodes,connections,lines,labels,...}]`. Up to 100 pages. Page dimensions override root dimensions; omitted dimensions grow to fit node/label boxes and free-line endpoints. Explicitly small canvases fail. No text-fitting guarantee.
- **Nodes:** unique `id`, `text`, `shape` (`roundrect`, `rectangle`, `ellipse`, `diamond`), `w`/`h` (defaults 2/0.8), `x`/`y`; `fontName`, `fontSize`, `textColor`, `line`, `lineWeight`, `fill`, `fillOpacity` (0–1), `textVerticalAlign`, `zOrder`, `sendToBack`. Colors are `#RRGGBB`. List a background rectangle before its contents, or set `sendToBack:true`.
- **Connections:** `from`, `to` glue to node IDs on the same page. Optional `text`, `line`, `lineWeight`, `beginArrow`, `endArrow` (4 default, 0 none), `dash` (2 dashed), `fontName`, `fontSize`, `textColor`. Label offsets `textOffsetX/Y` are inches; `textPinX` is a fraction along the selected horizontal segment. Routing is simple orthogonal geometry, not a general obstacle solver. Parallel edges get distinct lanes. Review crossings, arrowheads, edge labels and text overflow in the preview; adjust spacing or positions as necessary. Visio can reroute after editing.
- **Free lines** take `x1,y1,x2,y2` and line styling; **labels** take `text,x,y,w,h` and text styling. These are editable but not glued. Use `connections` for semantic links.
- Root `layout.engine`: `manual` (default), `grid` with `grid:[row,column]` starting at bottom left, `hierarchical` with integer `layer` and `direction: LR|RL|TB|BT`, or `auto` selecting the above from supplied fields. Optional `layout.spacing.horizontal/vertical`, `layerSpacing`. `--no-layout` requires explicit coordinates. `--strict` or `layout.checkCollisions:true` rejects intersecting node rectangles, excluding backgrounds, not line/text overlap. Layout is independent of the COM layout engine, so exact positions can differ.
- **Basic sequence**: `type: sequence`, `actors:[{id,name,type}]` (`actor`, `system`, `database`, `external`), `messages:[{from,to,text,type}]` (`sync`, `async`, `return`). Root `layout` accepts `actorSpacing`, `messageSpacing`, `startY`, `lifelineHeight`. Messages and lifelines are editable free lines. See `examples/portable-sequence.json`.
- **Limits**: no stencils, nested container layout, self-loops, activation bars, VBA, COM UI, or editing an existing drawing in place. The listed subset is not full Visio/ShapeSheet compatibility. Avoid extra fields; unrecognized styling may have no effect. Use desktop Visio for application-specific behavior.

## 4. 验证 / Verification

```sh
python -m unittest discover -s tests -v
# With real rendering: first set VISIO_RENDER_TESTS=1 in the process environment.
# POSIX: export VISIO_RENDER_TESTS=1     PowerShell: $env:VISIO_RENDER_TESTS='1'
python -m unittest discover -s tests -v
```

`check` validates common package relationships and reports page shape and glue counts. `check --word` checks a matching `Visio.Drawing.15` embedded object, its internal preview relationship and byte-identical VSDX payload; it is **not** an activation test and intentionally fails for a picture-only document. After editing the embedded copy in Visio, comparison to the original should fail. On Windows, open a trusted local copy, double-click in Word, edit a node, move it to check glue, save and reopen. Do not weaken Office security controls. See [dependency notices](portable-notices.md).
