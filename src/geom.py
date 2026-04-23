"""
PPT shape geometry → SVG path conversion.

PPT shapes come in two flavors inside `<a:spPr>`:

1. `<a:prstGeom prst="NAME">` — one of ~180 preset shapes. Each has a canonical
   SVG rendering that depends on the shape's bounds (and, for some, adjustment
   values in `<a:avLst>`). We implement the common subset here; unknowns fall
   back to a rectangle with the preset name preserved on the schema so the AI
   can still reason about it.

2. `<a:custGeom>` — freeform path. Commands live under `<a:pathLst>/<a:path>`
   and include `moveTo`, `lnTo`, `cubicBezTo`, `quadBezTo`, `arcTo`, `close`,
   each pointing at `<a:pt x="…" y="…"/>`. We convert directly into SVG path
   data, using the `<a:path w="…" h="…">` box as the SVG viewBox.

The output `ShapeGeometry` is shape-agnostic: a single SVG path string plus a
local coordinate box. The renderer wraps it in `<svg viewBox="0 0 w h"
preserveAspectRatio="none">` so it stretches to the shape's pixel bounds.
"""

from __future__ import annotations

import math
from typing import Callable

from lxml import etree

from .theme import NSMAP
from .schema import ShapeGeometry


# ---------------------------------------------------------------------------
# custGeom → SVG path
# ---------------------------------------------------------------------------


def _pt(el: etree._Element) -> tuple[float, float]:
    pt = el.find("a:pt", NSMAP)
    if pt is None:
        return (0.0, 0.0)
    return (float(pt.get("x", "0")), float(pt.get("y", "0")))


def _ptlist(el: etree._Element) -> list[tuple[float, float]]:
    return [
        (float(p.get("x", "0")), float(p.get("y", "0")))
        for p in el.findall("a:pt", NSMAP)
    ]


def _arc_to_path(cx: float, cy: float, wr: float, hr: float,
                 start_deg: float, sweep_deg: float,
                 cursor: tuple[float, float]) -> tuple[str, tuple[float, float]]:
    """Approximate PPT arcTo as an SVG `A` command.

    PPT arcTo uses an ellipse centered at (cursor + delta) with radii (wr, hr),
    starting at `start_deg` and sweeping `sweep_deg` degrees (clockwise in PPT).
    SVG A is defined by endpoint + radii + flags; we derive endpoint from the
    parametric form.
    """
    start = math.radians(start_deg / 60000.0) if abs(start_deg) > 1000 else math.radians(start_deg)
    sweep = math.radians(sweep_deg / 60000.0) if abs(sweep_deg) > 1000 else math.radians(sweep_deg)
    # PPT angles are in 60000ths of a degree when from XML; caller may pass already-converted
    sx, sy = cursor
    # center is chosen so arc starts at cursor
    cx0 = sx - wr * math.cos(start)
    cy0 = sy - hr * math.sin(start)
    end_angle = start + sweep
    ex = cx0 + wr * math.cos(end_angle)
    ey = cy0 + hr * math.sin(end_angle)
    large_arc = 1 if abs(sweep) > math.pi else 0
    sweep_flag = 1 if sweep > 0 else 0
    return (f" A {wr:.2f},{hr:.2f} 0 {large_arc} {sweep_flag} {ex:.2f},{ey:.2f}", (ex, ey))


def custgeom_to_geometry(cust_geom: etree._Element | None,
                         flip_h: bool = False,
                         flip_v: bool = False,
                         has_fill: bool = True,
                         has_stroke: bool = True) -> ShapeGeometry | None:
    """Convert an <a:custGeom> element to a `ShapeGeometry`.

    Multiple <a:path> elements are concatenated into one `d` attribute.
    """
    if cust_geom is None:
        return None
    path_lst = cust_geom.find("a:pathLst", NSMAP)
    if path_lst is None:
        return None
    paths = path_lst.findall("a:path", NSMAP)
    if not paths:
        return None

    # Use the first path's declared w/h as the viewBox. PPT docs say all paths
    # within a custGeom share the same space so this is safe for our cases.
    path_w = float(paths[0].get("w", "1") or 1)
    path_h = float(paths[0].get("h", "1") or 1)

    d_parts: list[str] = []
    cursor = (0.0, 0.0)

    for path in paths:
        # Determine per-path fill/stroke hints (default = true/true)
        p_fill = path.get("fill", "norm") not in {"none"}
        p_stroke = path.get("stroke", "true") not in {"false", "0"}
        # Track but don't split paths — SVG 'd' handles multi-subpath
        for cmd in path:
            tag = etree.QName(cmd).localname
            if tag == "moveTo":
                x, y = _pt(cmd)
                d_parts.append(f"M {x:.2f} {y:.2f}")
                cursor = (x, y)
            elif tag == "lnTo":
                x, y = _pt(cmd)
                d_parts.append(f"L {x:.2f} {y:.2f}")
                cursor = (x, y)
            elif tag == "cubicBezTo":
                pts = _ptlist(cmd)
                if len(pts) == 3:
                    (x1, y1), (x2, y2), (x3, y3) = pts
                    d_parts.append(
                        f"C {x1:.2f} {y1:.2f} {x2:.2f} {y2:.2f} {x3:.2f} {y3:.2f}"
                    )
                    cursor = (x3, y3)
            elif tag == "quadBezTo":
                pts = _ptlist(cmd)
                if len(pts) == 2:
                    (x1, y1), (x2, y2) = pts
                    d_parts.append(f"Q {x1:.2f} {y1:.2f} {x2:.2f} {y2:.2f}")
                    cursor = (x2, y2)
            elif tag == "arcTo":
                # wR, hR, stAng, swAng are attributes on <a:arcTo>
                try:
                    wr = float(cmd.get("wR", "0"))
                    hr = float(cmd.get("hR", "0"))
                    st = float(cmd.get("stAng", "0")) / 60000.0
                    sw = float(cmd.get("swAng", "0")) / 60000.0
                    frag, cursor = _arc_to_path(0, 0, wr, hr, st, sw, cursor)
                    d_parts.append(frag.strip())
                except Exception:
                    pass
            elif tag == "close":
                d_parts.append("Z")

    if not d_parts:
        return None

    # Guess fill mode: any path declared stroke="false" and fill turned off → stroke only
    fill_mode = "both" if (has_fill and has_stroke) else ("fill" if has_fill else "stroke")

    return ShapeGeometry(
        svg_path=" ".join(d_parts),
        path_w=path_w,
        path_h=path_h,
        preset=None,
        flip_h=flip_h,
        flip_v=flip_v,
        fill_mode=fill_mode,
    )


# ---------------------------------------------------------------------------
# prstGeom → SVG path
# ---------------------------------------------------------------------------
# We express each preset in a unit coordinate space of W × H, where W and H are
# passed in (typically the shape's EMU bounds). Renderer uses the same viewBox,
# so the path scales with the shape.


def _preset_rect(W: float, H: float, av: dict) -> str:
    return f"M 0 0 L {W} 0 L {W} {H} L 0 {H} Z"


def _preset_round_rect(W: float, H: float, av: dict) -> str:
    # adj = fraction of min(W,H)/2 used as corner radius; default 0.35 (PPT default)
    frac = av.get("adj", 35000) / 100000.0
    r = min(W, H) * frac / 2.0
    r = max(0, min(r, min(W, H) / 2))
    return (
        f"M {r} 0 L {W - r} 0 "
        f"Q {W} 0 {W} {r} "
        f"L {W} {H - r} "
        f"Q {W} {H} {W - r} {H} "
        f"L {r} {H} "
        f"Q 0 {H} 0 {H - r} "
        f"L 0 {r} "
        f"Q 0 0 {r} 0 Z"
    )


def _preset_ellipse(W: float, H: float, av: dict) -> str:
    # SVG path for an ellipse via 2 arcs
    rx, ry = W / 2, H / 2
    return (
        f"M 0 {ry} "
        f"A {rx} {ry} 0 1 0 {W} {ry} "
        f"A {rx} {ry} 0 1 0 0 {ry} Z"
    )


def _preset_triangle(W: float, H: float, av: dict) -> str:
    # adj = fraction from left for apex; default 0.5
    frac = av.get("adj", 50000) / 100000.0
    ax = W * frac
    return f"M {ax} 0 L {W} {H} L 0 {H} Z"


def _preset_diamond(W: float, H: float, av: dict) -> str:
    return f"M {W/2} 0 L {W} {H/2} L {W/2} {H} L 0 {H/2} Z"


def _preset_parallelogram(W: float, H: float, av: dict) -> str:
    frac = av.get("adj", 25000) / 100000.0
    off = W * frac
    return f"M {off} 0 L {W} 0 L {W - off} {H} L 0 {H} Z"


def _preset_trapezoid(W: float, H: float, av: dict) -> str:
    frac = av.get("adj", 25000) / 100000.0
    off = W * frac
    return f"M 0 {H} L {off} 0 L {W - off} 0 L {W} {H} Z"


def _preset_right_arrow(W: float, H: float, av: dict) -> str:
    # adj1 = head height fraction, adj2 = head width fraction (of shape width)
    a1 = av.get("adj1", 50000) / 100000.0
    a2 = av.get("adj2", 50000) / 100000.0
    head_w = W * a2
    body_top = H * (1 - a1) / 2
    body_bot = H - body_top
    return (
        f"M 0 {body_top} L {W - head_w} {body_top} "
        f"L {W - head_w} 0 L {W} {H/2} L {W - head_w} {H} "
        f"L {W - head_w} {body_bot} L 0 {body_bot} Z"
    )


def _preset_left_arrow(W: float, H: float, av: dict) -> str:
    a1 = av.get("adj1", 50000) / 100000.0
    a2 = av.get("adj2", 50000) / 100000.0
    head_w = W * a2
    body_top = H * (1 - a1) / 2
    body_bot = H - body_top
    return (
        f"M {W} {body_top} L {head_w} {body_top} "
        f"L {head_w} 0 L 0 {H/2} L {head_w} {H} "
        f"L {head_w} {body_bot} L {W} {body_bot} Z"
    )


def _preset_up_arrow(W: float, H: float, av: dict) -> str:
    a1 = av.get("adj1", 50000) / 100000.0
    a2 = av.get("adj2", 50000) / 100000.0
    head_h = H * a2
    body_l = W * (1 - a1) / 2
    body_r = W - body_l
    return (
        f"M {body_l} {H} L {body_l} {head_h} L 0 {head_h} "
        f"L {W/2} 0 L {W} {head_h} L {body_r} {head_h} "
        f"L {body_r} {H} Z"
    )


def _preset_down_arrow(W: float, H: float, av: dict) -> str:
    a1 = av.get("adj1", 50000) / 100000.0
    a2 = av.get("adj2", 50000) / 100000.0
    head_h = H * a2
    body_l = W * (1 - a1) / 2
    body_r = W - body_l
    return (
        f"M {body_l} 0 L {body_l} {H - head_h} L 0 {H - head_h} "
        f"L {W/2} {H} L {W} {H - head_h} L {body_r} {H - head_h} "
        f"L {body_r} 0 Z"
    )


def _preset_pentagon(W: float, H: float, av: dict) -> str:
    # Regular-ish pentagon (5-sided)
    cx, cy = W / 2, H / 2
    rx, ry = W / 2, H / 2
    pts = []
    for i in range(5):
        theta = -math.pi / 2 + i * 2 * math.pi / 5
        pts.append((cx + rx * math.cos(theta), cy + ry * math.sin(theta)))
    d = f"M {pts[0][0]:.2f} {pts[0][1]:.2f}"
    for x, y in pts[1:]:
        d += f" L {x:.2f} {y:.2f}"
    return d + " Z"


def _preset_hexagon(W: float, H: float, av: dict) -> str:
    frac = av.get("adj", 25000) / 100000.0
    off = W * frac
    return (
        f"M {off} 0 L {W - off} 0 L {W} {H/2} "
        f"L {W - off} {H} L {off} {H} L 0 {H/2} Z"
    )


def _preset_chevron(W: float, H: float, av: dict) -> str:
    frac = av.get("adj", 50000) / 100000.0
    off = W * frac * 0.5
    return (
        f"M 0 0 L {W - off} 0 L {W} {H/2} L {W - off} {H} "
        f"L 0 {H} L {off} {H/2} Z"
    )


def _preset_line(W: float, H: float, av: dict) -> str:
    # A straight line; the canonical diagonal is (0,0) → (W,H). The connector's
    # flipH/flipV decides orientation elsewhere.
    return f"M 0 0 L {W} {H}"


PRESETS: dict[str, Callable[[float, float, dict], str]] = {
    "rect": _preset_rect,
    "roundRect": _preset_round_rect,
    "round1Rect": _preset_round_rect,
    "round2SameRect": _preset_round_rect,
    "round2DiagRect": _preset_round_rect,
    "ellipse": _preset_ellipse,
    "oval": _preset_ellipse,
    "triangle": _preset_triangle,
    "rtTriangle": _preset_triangle,
    "diamond": _preset_diamond,
    "parallelogram": _preset_parallelogram,
    "trapezoid": _preset_trapezoid,
    "rightArrow": _preset_right_arrow,
    "leftArrow": _preset_left_arrow,
    "upArrow": _preset_up_arrow,
    "downArrow": _preset_down_arrow,
    "pentagon": _preset_pentagon,
    "hexagon": _preset_hexagon,
    "chevron": _preset_chevron,
    "homePlate": _preset_chevron,
    "line": _preset_line,
    "straightConnector1": _preset_line,
}


def preset_to_geometry(preset_name: str,
                       w_emu: int, h_emu: int,
                       av_lst: etree._Element | None,
                       flip_h: bool = False, flip_v: bool = False) -> ShapeGeometry | None:
    """Build a `ShapeGeometry` for a prstGeom by name.

    Unknown presets fall back to a rectangle but keep `preset` populated so the
    renderer can distinguish "truly rectangular" from "approximated rectangle".
    """
    if not preset_name:
        return None
    builder = PRESETS.get(preset_name)
    av: dict = {}
    if av_lst is not None:
        for gd in av_lst.findall("a:gd", NSMAP):
            name = gd.get("name", "")
            fmla = gd.get("fmla", "")
            # Expect "val N" with an integer in the PPT 0-100000 fractional system
            if fmla.startswith("val "):
                try:
                    av[name] = int(fmla.split()[1])
                except (ValueError, IndexError):
                    pass
    W, H = float(max(w_emu, 1)), float(max(h_emu, 1))
    if builder is None:
        # Fallback: rectangle, but keep original preset name on geometry
        d = _preset_rect(W, H, av)
        return ShapeGeometry(
            svg_path=d, path_w=W, path_h=H,
            preset=preset_name, flip_h=flip_h, flip_v=flip_v,
        )
    d = builder(W, H, av)
    return ShapeGeometry(
        svg_path=d, path_w=W, path_h=H,
        preset=preset_name, flip_h=flip_h, flip_v=flip_v,
    )


# ---------------------------------------------------------------------------
# top-level extractor invoked from extract.py
# ---------------------------------------------------------------------------


def extract_geometry(sp_pr: etree._Element | None,
                     w_emu: int, h_emu: int) -> ShapeGeometry | None:
    """Given a shape's `<a:spPr>`, return a `ShapeGeometry` if we can build one."""
    if sp_pr is None:
        return None
    xfrm = sp_pr.find("a:xfrm", NSMAP)
    flip_h = xfrm is not None and xfrm.get("flipH") == "1"
    flip_v = xfrm is not None and xfrm.get("flipV") == "1"

    cust = sp_pr.find("a:custGeom", NSMAP)
    if cust is not None:
        return custgeom_to_geometry(cust, flip_h=flip_h, flip_v=flip_v)

    prst = sp_pr.find("a:prstGeom", NSMAP)
    if prst is not None:
        name = prst.get("prst", "")
        av_lst = prst.find("a:avLst", NSMAP)
        return preset_to_geometry(name, w_emu, h_emu, av_lst, flip_h=flip_h, flip_v=flip_v)

    return None
