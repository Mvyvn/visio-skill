"""Validate and lay out the portable subset of Visio JSON, in inches (Y up)."""

import math
import re
from collections import defaultdict
from copy import deepcopy


def number(value, name, low=-200, high=200):
    if (
        isinstance(value, bool)
        or not isinstance(value, (int, float))
        or not low <= value <= high
        or not math.isfinite(value)
    ):
        raise ValueError(f"{name} must be a number in [{low}, {high}]")
    return value


def _items(data, key):
    items = data.get(key, [])
    if not isinstance(items, list) or not all(isinstance(x, dict) for x in items):
        raise ValueError(f"{key} must be an array of objects")
    return items


def _id(item, key="id"):
    v = item.get(key)
    if isinstance(v, bool) or not isinstance(v, (str, int)) or not str(v).strip():
        raise ValueError(f"Missing or invalid {key!r}")
    return str(v)


def _style(obj):
    for k in ("line", "fill", "textColor"):
        if k in obj and not re.fullmatch(r"#[0-9a-fA-F]{6}", str(obj[k])):
            raise ValueError(f"{k} must use #RRGGBB")
    for k in ("text", "fontName", "textVerticalAlign"):
        if k in obj and not isinstance(obj[k], str):
            raise ValueError(f"{k} must be a string")
    for k, lo, hi in [
        ("fontSize", 1, 300),
        ("lineWeight", 0, 100),
        ("fillOpacity", 0, 1),
        ("textPinX", 0, 1),
        ("textOffsetX", -200, 200),
        ("textOffsetY", -200, 200),
        ("zOrder", -1000000, 1000000),
    ]:
        if k in obj:
            number(obj[k], k, lo, hi)
    for k in ("beginArrow", "endArrow", "dash"):
        if k in obj and (type(obj[k]) is not int or not 0 <= obj[k] <= 255):
            raise ValueError(f"Invalid {k}")


def _layout(nodes, cfg):
    engine = cfg.get("engine", "manual")
    if engine == "auto":
        engine = (
            "grid"
            if any("grid" in n for n in nodes)
            else "hierarchical"
            if any("layer" in n for n in nodes)
            else "manual"
        )
    if engine == "manual":
        return False
    spacing = cfg.get("spacing", {})
    if not isinstance(spacing, dict):
        raise TypeError("layout.spacing must be an object")
    dx = number(spacing.get("horizontal", 1), "horizontal", 0)
    dy = number(spacing.get("vertical", 0.8), "vertical", 0)
    if engine == "grid":
        positions = {}
        widths, heights = defaultdict(float), defaultdict(float)
        for n in nodes:
            grid = n.get("grid")
            if grid is None:
                continue  # allow additional explicitly positioned shapes
            if (
                not isinstance(grid, list)
                or len(grid) != 2
                or any(type(v) is not int or not 0 <= v <= 1000 for v in grid)
            ):
                raise ValueError("grid must be [row, column] with non-negative indices <= 1000")
            row, col = grid
            if (row, col) in positions:
                raise ValueError(f"Duplicate grid cell {grid}")
            positions[row, col] = n
            widths[col] = max(widths[col], n["w"])
            heights[row] = max(heights[row], n["h"])
        for (row, col), n in positions.items():
            n["x"] = 1 + sum(widths[c] + dx for c in range(col))
            n["y"] = 1 + sum(heights[r] + dy for r in range(row))
        return len(positions) == len(nodes)
    if engine != "hierarchical":
        raise ValueError(f"Unsupported layout.engine: {engine}")
    direction = cfg.get("direction", "LR")
    if direction not in ("LR", "RL", "TB", "BT"):
        raise ValueError("direction must be LR, RL, TB or BT")
    horizontal = direction in ("LR", "RL")
    layers = defaultdict(list)
    for n in nodes:
        if "layer" in n:
            if type(n["layer"]) is not int or n["layer"] < 0:
                raise ValueError("layer must be a non-negative integer")
            layers[n["layer"]].append(n)
    if not layers:
        return False
    axis, across, size, extent, gap = (
        ("x", "y", "w", "h", dy) if horizontal else ("y", "x", "h", "w", dx)
    )
    step = number(cfg.get("layerSpacing", 3), "layerSpacing", 0.01)
    lengths = {i: sum(n[extent] for n in row) + gap * (len(row) - 1) for i, row in layers.items()}
    pos = 1.0
    longest = max(lengths.values())
    for i in sorted(layers, reverse=direction in ("RL", "TB")):
        group = layers[i]
        cursor = 1 + (longest - lengths[i]) / 2
        depth = max(n[size] for n in group)
        for n in reversed(group) if horizontal else group:
            n[axis], n[across] = pos + (depth - n[size]) / 2, cursor
            cursor += n[extent] + gap
        pos += max(step, depth + (dx if horizontal else dy))
    return sum(map(len, layers.values())) == len(nodes)


def _sequence(spec, cfg):
    actors, messages = _items(spec, "actors"), _items(spec, "messages")
    if not actors:
        raise ValueError("A sequence diagram needs actors")
    dx = number(cfg.get("actorSpacing", 3), "actorSpacing", 1.7)
    dy = number(cfg.get("messageSpacing", 0.6), "messageSpacing", 0.25)
    length = number(cfg.get("lifelineHeight", max(2, len(messages) * dy + 0.3)), "lifelineHeight", 0.1)
    top = number(cfg.get("startY", max(3, length + 1)), "startY", 0)
    colors = {
        "actor": ("#EFF6FF", "#3B82F6"),
        "system": ("#F5F3FF", "#8B5CF6"),
        "database": ("#FEF3C7", "#D97706"),
        "external": ("#ECFDF5", "#10B981"),
    }
    centers, nodes, lines = {}, [], []
    for i, actor in enumerate(actors):
        key, x = _id(actor), 1 + i * dx
        centers[key] = x
        kind = actor.get("type", "actor")
        if kind not in tuple(colors):
            raise ValueError(f"Unsupported actor type: {kind}")
        fill, line = colors[kind]
        nodes.append(
            {
                "id": key,
                "x": x - 0.8,
                "y": top - 0.6,
                "w": 1.6,
                "h": 0.6,
                "text": actor.get("name", key),
                "shape": "rectangle",
                "fill": actor.get("fill", fill),
                "line": actor.get("line", line),
            }
        )
        lines.append(
            {
                "x1": x,
                "y1": top - 0.6,
                "x2": x,
                "y2": top - 0.6 - length,
                "dash": 2,
                "line": "#94A3B8",
                "lineWeight": 0.6,
            }
        )
    for i, msg in enumerate(messages):
        a, b = _id(msg, "from"), _id(msg, "to")
        if a not in centers or b not in centers or a == b:
            raise ValueError(f"Invalid or unsupported self message: {a} -> {b}")
        if 0.3 + i * dy > length:
            raise ValueError("Increase layout.lifelineHeight for all messages")
        y = top - 0.9 - i * dy
        if msg.get("type", "sync") not in ("sync", "async", "return") or msg.get("activation"):
            raise ValueError("Supported messages: sync, async, return (no activation bars)")
        returning = msg.get("type") == "return"
        lines.append(
            {
                "x1": centers[a],
                "y1": y,
                "x2": centers[b],
                "y2": y,
                "text": msg.get("text", ""),
                "endArrow": 1 if returning else 4,
                "dash": 2 if returning else 1,
                "fontSize": 9,
            }
        )
    return {
        "name": spec.get("title") or "Sequence",
        "nodes": nodes,
        "lines": lines,
        "pageWidth": spec.get("pageWidth", 2 + (len(actors) - 1) * dx),
        "pageHeight": spec.get("pageHeight", top + 0.4),
    }


def _overlap(a, b):
    return all(
        max(a[k], b[k]) < min(a[k] + a[d], b[k] + b[d]) - 1e-7 for k, d in [("x", "w"), ("y", "h")]
    )


def prepare(spec, *, no_layout=False, strict=False):
    """Return normalized pages without changing the caller's JSON object."""
    if not isinstance(spec, dict) or not isinstance(spec.get("layout", {}), dict):
        raise TypeError("The specification and layout must be JSON objects")
    spec = deepcopy(spec)
    if spec.get("stencils"):
        raise ValueError("Stencil masters require the Windows Visio COM backend")
    if any(k in spec for k in ("nodes", "lines", "connections", "labels")) and "pages" in spec:
        raise ValueError("Use either pages or top-level drawing elements, not both")
    cfg = spec.get("layout", {})
    if spec.get("type", "standard") == "sequence":
        pages = [_sequence(spec, cfg)]
        cfg = {}
    elif spec.get("type", "standard") == "standard":
        pages = _items(spec, "pages") if "pages" in spec else [spec]
    else:
        raise ValueError("Expected type standard or sequence")
    if not pages or len(pages) > 100:
        raise ValueError("Expected 1–100 pages")
    names = set()
    for i, p in enumerate(pages, 1):
        name = p.setdefault("name", f"Page-{i}")
        if not isinstance(name, str) or not name.strip() or name.casefold() in names:
            raise ValueError(f"Empty or duplicate page name: {name!r}")
        names.add(name.casefold())
        if p.get("stencils"):
            raise ValueError("Stencil masters require Windows Visio COM")
        if p is not spec and "layout" in p:
            raise ValueError("Put layout at the root of the specification")
        nodes, edges, labels, lines = (_items(p, k) for k in ("nodes", "connections", "labels", "lines"))
        if not (nodes or labels or lines):
            raise ValueError(f"{name}: empty page")
        ids = set()
        for n in nodes:
            key = n["id"] = _id(n)
            if key.casefold() in ids:
                raise ValueError(f"{name}: duplicate node {key!r}")
            ids.add(key.casefold())
            if "stencil" in n or "master" in n:
                raise ValueError(f"{key}: stencil masters require Windows Visio COM")
            if "children" in n:
                raise ValueError(f"{key}: flatten container children into page nodes first")
            if n.get("type", "shape") not in ("shape", "container", "node"):
                raise ValueError(f"Unsupported node type: {n['type']}")
            if n.get("shape", "roundrect") not in ("rectangle", "roundrect", "ellipse", "diamond"):
                raise ValueError(f"{key}: unsupported shape {n['shape']!r}")
            number(n.setdefault("w", 2), "w", 0.001)
            number(n.setdefault("h", 0.8), "h", 0.001)
        # Center complete auto layouts, but never move hand-positioned objects.
        if nodes and not no_layout and _layout(nodes, cfg) and not lines and not labels:
            for axis, size, key, default in [("x", "w", "pageWidth", 11), ("y", "h", "pageHeight", 8.5)]:
                lo = min(n[axis] for n in nodes)
                hi = max(n[axis] + n[size] for n in nodes)
                canvas = number(p.get(key, spec.get(key, max(default, hi + 0.25))), key, 0.01)
                if canvas < hi - lo - 1e-7:
                    raise ValueError(f"Increase {key} for the automatic layout")
                p[key] = canvas
                for n in nodes:
                    n[axis] = max(0, n[axis] + (canvas - hi - lo) / 2)
        ids = {n["id"] for n in nodes}
        for e in edges:
            a, b = _id(e, "from"), _id(e, "to")
            if a not in ids or b not in ids or a == b:
                raise ValueError(f"{name}: unknown endpoint or self-loop {a} -> {b}")
            e["from"], e["to"] = a, b
        for item in nodes + labels + edges + lines:
            _style(item)
        right = top = 0
        for obj in nodes + labels:
            number(obj.setdefault("w", 1.5), "w", 0.001)
            number(obj.setdefault("h", 0.3), "h", 0.001)
            for axis in ("x", "y"):
                number(obj.get(axis), f"{name}/{obj.get('id', 'label')}.{axis}", 0)
            right = max(right, obj["x"] + obj["w"])
            top = max(top, obj["y"] + obj["h"])
        for line in lines:
            x1, y1, x2, y2 = (number(line.get(k), k, 0) for k in ("x1", "y1", "x2", "y2"))
            if (x1, y1) == (x2, y2):
                raise ValueError(f"{name}: zero-length line")
            right, top = max(right, x1, x2), max(top, y1, y2)
        for k, extent, default in [("pageWidth", right, 11), ("pageHeight", top, 8.5)]:
            size = p.setdefault(k, spec.get(k, max(default, extent + 0.25)))
            if number(size, k, 0.01) + 1e-7 < extent:
                raise ValueError(f"{name}: increase {k} to at least {extent:.3f} in")
        if strict or cfg.get("checkCollisions"):
            boxes = [n for n in nodes if n.get("type") != "container" and not n.get("sendToBack")]
            for j, a in enumerate(boxes):
                for b in boxes[:j]:
                    if _overlap(a, b):
                        raise ValueError(f"{name}: overlapping nodes {a['id']} and {b['id']}")
        p.update(nodes=nodes, connections=edges, labels=labels, lines=lines)
    return pages
