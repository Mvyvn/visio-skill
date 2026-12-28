# Visio Skill (English)

## Overview

The **Visio Skill** generates editable Microsoft Visio `.vsdx` diagrams. `--backend auto` keeps local Visio COM on Windows and selects the portable Python backend elsewhere. Choose `--backend portable` explicitly on Windows without Visio. COM failures never silently switch backends.

```sh
python -m pip install -r requirements-portable.txt
python scripts/New-VisioDiagram.py examples/portable-flow.json out/flow.vsdx --backend portable --strict
python scripts/visio_portable.py word out/flow.vsdx out/flow.docx
python scripts/visio_portable.py check out/flow.vsdx --word out/flow.docx
```

Drawing does not require Office. For automatic previews use LibreOffice Draw and Poppler or PDFium; alternatively, pass a matching `--png preview.png` to `word`. Word output defaults to a complete embedded drawing with a PNG preview. Use `--mode picture` for a static image. See [portable setup, limits and tests](references/portable.md).

Version 4.0 also reconstructs editable Visio diagrams from static PNG/JPG images, screenshots, and scans. The local OpenCV parser extracts shapes, lines, table grids, and Gantt bars. For complex images, the agent can add a small annotation overlay instead of redrawing the entire page.

---

## Installation

1. Clone or download the repository into your AI Agent's skills directory (e.g., `~/.cursor/skills/visio-skill` or `~/.gemini/antigravity/skills/visio-skill`).
2. Keep the directory structure intact – the skill entry point is `SKILL.md`, and supporting scripts reside in `scripts/`.

---

## How to Use

From any AI‑enabled tool that supports skills (Cursor, Antigravity, etc.), simply mention the skill and describe the diagram you need. Example prompts:

- `@visio-skill Please draw an e‑commerce architecture diagram with Web Frontend, API Gateway, Order Service, Inventory Service, and Database.`
- `Create a user‑login flowchart in Visio, arranged horizontally.`
- `Draw a sequence diagram for user authentication with User, Web App, Auth Service, and Database.`
- `Reconstruct this non-editable flowchart image as an editable Visio diagram.`
- `Convert this project Gantt chart screenshot into an editable Visio file.`

The agent will automatically: 
1. Parse the request.
2. Generate a structured JSON spec.
3. Execute `scripts/New-VisioDiagram.py` to render the `.vsdx` file.

---

## Workflow (for the Agent)

1. **Understanding & Planning** – Analyze the user request and decide on a layout.
2. **JSON Generation** – Produce a JSON file (e.g., `diagram.json`) that describes pages, nodes, and connections.
3. **Script Execution** – Run the Python script:
```bash
python "<skill_dir>/scripts/New-VisioDiagram.py" "diagram.json" "diagram.vsdx"
```
4. **Result Delivery** – Return the generated `.vsdx` (or a PNG/PDF preview) to the user.

### Reconstructing Visio from an Image

For a static image, screenshot, or scanned diagram, use:

```bash
python "<skill_dir>/scripts/image_to_visio.py" "input.png" "output.vsdx" \
  --mode auto \
  --json "output.json" \
  --preview "preview.png"
```

The parser detects rectangles, ellipses, diamonds, free lines, table grids, and Gantt bars. For text-heavy or visually complex diagrams, the agent can provide a small annotation overlay:

```bash
python "<skill_dir>/scripts/image_to_visio.py" "input.png" "output.vsdx" \
  --annotations "overlay.json" \
  --preview "preview.png"
```

---

## JSON Examples

### Standard Flowchart

```json
{
  "title": "Example Flowchart",
  "pages": [
    {
      "name": "Page-1",
      "nodes": [
        { "id": "start", "text": "Start", "x": 1, "y": 6, "w": 2, "h": 0.8 },
        { "id": "process", "text": "Process", "x": 4, "y": 6, "w": 2, "h": 0.8 }
      ],
      "connections": [
        { "from": "start", "to": "process", "text": "flow" }
      ]
    }
  ]
}
```

### Sequence Diagram

```json
{
  "type": "sequence",
  "title": "User Authentication Flow",
  "actors": [
    { "id": "user", "name": "User", "type": "actor" },
    { "id": "web", "name": "Web App", "type": "system" },
    { "id": "api", "name": "Auth Service", "type": "system" },
    { "id": "db", "name": "Database", "type": "database" }
  ],
  "messages": [
    { "from": "user", "to": "web", "text": "Enter credentials", "type": "sync" },
    { "from": "web", "to": "api", "text": "POST /login", "type": "sync" },
    { "from": "api", "to": "db", "text": "Query user", "type": "sync" },
    { "from": "db", "to": "api", "text": "User record", "type": "return" },
    { "from": "api", "to": "web", "text": "JWT token", "type": "return" },
    { "from": "web", "to": "user", "text": "Redirect to dashboard", "type": "return" }
  ]
}
```

---

## Validation

After execution, verify that the `.vsdx` file exists and is non‑empty. If needed, the skill can open the file via COM and export a PNG or PDF for quick visual QA.

---

## Compatibility Note

The COM backend requires Windows, desktop Visio, Python 3.10+ and `pywin32` (`pip install pywin32`). Image reconstruction additionally requires `opencv-python` and `numpy` (`pip install opencv-python numpy`). OCR is optional: install `pytesseract` and a local Tesseract runtime when automatic text extraction is needed. Without OCR, the agent-assisted overlay mode can still reconstruct labels.

The portable backend supports basic shapes, glued connectors, lines, labels, multiple pages and basic sequences. Stencil masters and `--visible` still require COM. Existing image/RTL helper preview flags are not ported. Activating an embedded drawing requires desktop Word and Visio on Windows with OLE permitted.

---

## Changelog

### v4.0 - 2026-06-02
**🖼️ New: Editable Visio Reconstruction from Images**

- 🔍 **Static image geometry parsing**: Added `image_to_visio.py`, using OpenCV to extract diagram elements from PNG, JPG, screenshots, and scans
- 🧩 **Multiple diagram types**: Supports flowcharts, logic block diagrams, architecture diagrams, timelines, tables, and Gantt charts
- 📐 **Automatic shape detection**: Recognizes rectangles, ellipses, diamonds, task bars, grid lines, and regular horizontal or vertical lines
- 🧠 **Agent-assisted overlays**: Use `--annotations` to add labels, semantic connections, or replacements for incorrectly detected elements
- 📝 **Optional OCR support**: Automatically extracts text when `pytesseract` and the Tesseract runtime are installed; geometry reconstruction still works without OCR
- 🛠️ **Native Visio object enhancements**: Added free `lines` and independent `labels`, keeping reconstructed elements editable
- 🎯 **Smart mode inference**: `--mode auto` distinguishes regular diagrams from grid-heavy Gantt charts
- 📄 **Documentation and example**: Added `references/image-reconstruction.md` and `examples/image-reconstruction-overlay.json`

**Technical details**:
- OpenCV contour detection extracts shapes and samples source colors
- Hough line detection, border deduplication, and iterative line merging retain meaningful connectors
- `replaceNodes`, `replaceLines`, and `replaceLabels` control how automatic results combine with agent corrections
- Existing JSON rendering, sequence diagrams, and stencil-based diagrams remain backward compatible

### v3.0 - 2026-06-02
**🔧 Engine Optimization & Icon Library Enhancement**

- 📊 **Complete icon index**: New `visio-stencil-index.md` scans and indexes all 362 built-in Visio stencil libraries
- 🎯 **Smart scenario detection**: Updated SKILL logic — flowcharts use basic shapes, network diagrams use professional icons
- 🔓 **Legacy stencils fully restored**: `NETSYM_M.VSSX`, `SERVER_M.VSSX`, `COMPS_M.VSSX` are now usable again
- 📋 **Stencil reference rewritten**: `stencil-reference.md` rebuilt from live COM enumeration — 100% accurate master names
- 🐛 **Fixed example files**: Corrected non-existent master names in `network-topology-stencil.json`
- 🧹 **Project cleanup**: Removed temporary test files and deprecated scripts, organized examples

**Technical details**:
- Python `win32com.client.gencache.EnsureDispatch` ensures stable COM early binding
- Basic shapes (roundrect, rectangle, ellipse) for flowcharts, avoiding unnecessary stencil loading
- Professional stencils loaded only when user explicitly requests "icons" or "network devices"

### v2.0 - 2026-05-28
**🎉 New: Sequence Diagram Support**

- ✨ **Sequence diagram mode**: Set `"type": "sequence"` to auto-generate UML sequence diagrams
- 📐 **Auto-layout**: Intelligent rendering of actors, lifelines, and message arrows—no manual coordinate calculation
- 🎨 **Semantic coloring**: 4 actor types with automatic color coding (actor/system/database/external)
- 📄 **Complete documentation**: New `references/sequence-format.md` specification
- 🔄 **Message types**: Support for sync calls (solid arrows) and return messages (dashed arrows)
- 🎯 **Example file**: Includes `example-sequence.json` reference template

**Technical details**:
- Implemented `add_sequence_diagram` function in `New-VisioDiagram.py`
- Customizable layout parameters (actorSpacing, messageSpacing, startY, lifelineHeight)
- Backward-compatible with standard diagram mode via `type` field detection

---

### v1.0 - Initial Release
**Core Features**

- ✅ Standard diagram support: flowcharts, architecture diagrams, swimlanes, network topology
- ✅ JSON-driven design: declarative configuration for diagram generation
- ✅ Precise coordinate control: inch-level positioning (x, y, w, h)
- ✅ Multi-page support: multiple pages in a single .vsdx file
- ✅ Custom styling: full support for colors, fonts, line patterns, etc.
- ✅ COM automation: Python script invoking Visio COM interface

---

*Author: Chmy*
