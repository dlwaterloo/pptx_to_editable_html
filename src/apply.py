"""
Apply edits from a structured Deck model back into a PPTX file.

This is the inverse of `extract.py`. Given a source .pptx and an edited Deck
(typically loaded from `model.json` after the user or an AI modified it), we
walk the presentation in the same order as the extractor and patch each
shape's XML in place so the saved .pptx reflects the edits.

MVP scope (what this applier can change):
    - Shape transform:    x_emu, y_emu, w_emu, h_emu, rotation
    - Text runs:          text content, font name, size, bold, italic, color
    - Shape solid fill:   color
    - Shape line:         color, width

Out of scope for now:
    - Adding or deleting shapes or runs
    - Tables, charts (the cell/data model exists but no writer yet)
    - Group membership changes

Design notes:
    - We reuse python-pptx only for opening/saving and for iterating slides &
      shapes in the exact same order the extractor used. All XML edits happen
      via lxml on the underlying elements because python-pptx doesn't expose
      many of the attributes we want to set.
    - Shape identity is matched through `_mk_id(...)` (same hash function as
      the extractor) so stable IDs round-trip even if the PPT shape tree is
      reordered.
    - Child-of-group coordinates are slide-absolute in our model but the XML
      stores them in group-local space. We undo the group transform (inverse
      of `_apply_group_transform` in extract.py) before writing.
"""

from __future__ import annotations

import copy
from pathlib import Path
from typing import Iterator

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from .extract import _mk_id, _group_transform
from .schema import (
    BaseShape,
    Color,
    Deck,
    GradientFill,
    ImageFill,
    LineStyle,
    NoFill,
    Paragraph,
    SolidFill,
    TextFrame,
    TextRun,
)
from .theme import NSMAP


A_NS = NSMAP["a"]
P_NS = NSMAP["p"]


def _q(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


# ---------------------------------------------------------------------------
# Entry points
# ---------------------------------------------------------------------------


def apply_deck_edits(
    src_pptx: str | Path,
    edited_deck: Deck,
    out_pptx: str | Path,
) -> list[str]:
    """Patch `src_pptx` with the edits in `edited_deck`, writing `out_pptx`.

    Returns a list of human-readable notes describing what was changed and what
    was skipped (for diagnostics).
    """
    src = Path(src_pptx)
    out = Path(out_pptx)
    notes: list[str] = []

    prs = Presentation(str(src))
    for slide_idx, slide in enumerate(prs.slides):
        if slide_idx >= len(edited_deck.slides):
            break
        slide_model = edited_deck.slides[slide_idx]
        by_id = _index_shapes_by_id(slide_model.shapes)

        for shape in slide.shapes:
            _walk_and_patch(
                shape,
                by_id,
                slide_idx=slide_idx,
                parent_key="",
                parent_tform=None,
                notes=notes,
            )

    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    notes.append(f"saved: {out}")
    return notes


# ---------------------------------------------------------------------------
# Shape tree walking (mirrors extract._extract_shape)
# ---------------------------------------------------------------------------


def _index_shapes_by_id(shapes: list[BaseShape]) -> dict[str, BaseShape]:
    """Flatten a (possibly nested) list of shapes into {id: shape}."""
    out: dict[str, BaseShape] = {}

    def walk(lst: list[BaseShape]) -> None:
        for s in lst:
            out[s.id] = s
            if s.children:
                walk(s.children)

    walk(shapes)
    return out


def _walk_and_patch(
    shape,  # python-pptx shape
    by_id: dict[str, BaseShape],
    *,
    slide_idx: int,
    parent_key: str,
    parent_tform: tuple | None,
    notes: list[str],
) -> None:
    """Match this shape to the model by ID; patch it; recurse into groups."""
    pptx_shape_id = getattr(shape, "shape_id", None)
    if pptx_shape_id is None:
        return

    shape_key = (
        f"{parent_key}:{pptx_shape_id}" if parent_key else f"s{slide_idx}:{pptx_shape_id}"
    )
    sid = _mk_id("sh", shape_key)
    model = by_id.get(sid)

    if model is not None:
        try:
            _patch_shape(shape, model, parent_tform, notes)
        except Exception as e:
            notes.append(f"[{sid}] patch failed: {e}")

    # Recurse into groups. A group shape is itself patchable (its own xfrm)
    # and then its children live in a nested coordinate system.
    is_group = False
    try:
        is_group = shape.shape_type == MSO_SHAPE_TYPE.GROUP
    except Exception:
        pass
    if is_group:
        child_tform = _group_transform(shape)
        for child in shape.shapes:
            _walk_and_patch(
                child,
                by_id,
                slide_idx=slide_idx,
                parent_key=shape_key,
                parent_tform=child_tform,
                notes=notes,
            )


# ---------------------------------------------------------------------------
# Patching: per-shape
# ---------------------------------------------------------------------------


def _patch_shape(
    shape,
    model: BaseShape,
    parent_tform: tuple | None,
    notes: list[str],
) -> None:
    el: etree._Element = shape._element

    _patch_xfrm(el, model, parent_tform)

    sp_pr = _find_sp_pr(el)
    if sp_pr is not None:
        if model.fill is not None:
            _patch_fill(sp_pr, model.fill)
        if model.line is not None:
            _patch_line(sp_pr, model.line)

    if model.text is not None:
        tx_body = _find_tx_body(el)
        if tx_body is not None:
            _patch_text_frame(tx_body, model.text, notes)


# ---- transform ------------------------------------------------------------


def _patch_xfrm(el: etree._Element, model: BaseShape, parent_tform: tuple | None) -> None:
    """Write x/y/w/h (and rotation) to the shape's <a:xfrm>.

    Coordinates in the model are slide-absolute. If the shape is inside a
    group, we invert the group transform to get group-local values.
    """
    if parent_tform is not None:
        x, y, w, h = _inverse_group_transform(parent_tform, model)
    else:
        x, y, w, h = model.x_emu, model.y_emu, model.w_emu, model.h_emu

    # Locate xfrm. It lives inside spPr for regular shapes and inside grpSpPr
    # for group shapes. Use direct-child paths (no `.//`) because a group's
    # descendants include its children's xfrms and we'd match those instead.
    xfrm = None
    for container_tag in ("grpSpPr", "spPr"):
        for ns in (P_NS, A_NS):
            container = el.find(_q(ns, container_tag))
            if container is None:
                continue
            xfrm = container.find(_q(A_NS, "xfrm"))
            if xfrm is not None:
                break
        if xfrm is not None:
            break
    if xfrm is None:
        return

    off = xfrm.find(_q(A_NS, "off"))
    ext = xfrm.find(_q(A_NS, "ext"))
    if off is None:
        off = etree.SubElement(xfrm, _q(A_NS, "off"))
    if ext is None:
        ext = etree.SubElement(xfrm, _q(A_NS, "ext"))
    off.set("x", str(int(x)))
    off.set("y", str(int(y)))
    ext.set("cx", str(int(w)))
    ext.set("cy", str(int(h)))

    # rotation: PPT stores in 60_000ths of a degree
    if model.rotation is not None:
        rot_emu = int(round(float(model.rotation) * 60000))
        if rot_emu == 0:
            if xfrm.get("rot") is not None:
                del xfrm.attrib["rot"]
        else:
            xfrm.set("rot", str(rot_emu))


def _inverse_group_transform(tform: tuple, shape: BaseShape) -> tuple[int, int, int, int]:
    """Invert `_apply_group_transform`: slide-abs -> group-local coords."""
    off_x, off_y, ext_cx, ext_cy, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy = tform
    sx = ext_cx / ch_ext_cx if ch_ext_cx else 1.0
    sy = ext_cy / ch_ext_cy if ch_ext_cy else 1.0
    local_x = int(round(ch_off_x + (shape.x_emu - off_x) / (sx or 1.0)))
    local_y = int(round(ch_off_y + (shape.y_emu - off_y) / (sy or 1.0)))
    local_w = int(round(shape.w_emu / (sx or 1.0)))
    local_h = int(round(shape.h_emu / (sy or 1.0)))
    return local_x, local_y, local_w, local_h


# ---- fill / line ----------------------------------------------------------


def _find_sp_pr(el: etree._Element) -> etree._Element | None:
    # Use direct-child (not descendants) so we don't accidentally grab a
    # child shape's spPr when `el` is a group.
    for tag in (_q(P_NS, "spPr"), _q(A_NS, "spPr")):
        f = el.find(tag)
        if f is not None:
            return f
    return None


_FILL_CHILD_TAGS = {
    _q(A_NS, "solidFill"),
    _q(A_NS, "gradFill"),
    _q(A_NS, "blipFill"),
    _q(A_NS, "pattFill"),
    _q(A_NS, "noFill"),
    _q(A_NS, "grpFill"),
}


def _clear_fill_children(parent: etree._Element) -> None:
    for child in list(parent):
        if child.tag in _FILL_CHILD_TAGS:
            parent.remove(child)


def _color_to_hex(c: Color | None) -> str | None:
    if c is None:
        return None
    if c.rgb:
        return c.rgb.lstrip("#").upper()
    # theme-only color: skip (let inheritance handle it)
    return None


def _make_solid_fill(c: Color) -> etree._Element:
    sf = etree.Element(_q(A_NS, "solidFill"))
    srgb = etree.SubElement(sf, _q(A_NS, "srgbClr"))
    srgb.set("val", _color_to_hex(c) or "000000")
    if c.alpha is not None and c.alpha < 1.0:
        alpha = etree.SubElement(srgb, _q(A_NS, "alpha"))
        alpha.set("val", str(int(c.alpha * 100000)))
    return sf


def _patch_fill(sp_pr: etree._Element, fill) -> None:
    """Replace the current fill under <spPr> with the model's fill."""
    if isinstance(fill, NoFill):
        _clear_fill_children(sp_pr)
        nf = etree.Element(_q(A_NS, "noFill"))
        # fill must appear before <a:ln> etc. in the schema; append is fine for
        # in-memory editing because PPT tolerates schema-order violations in
        # practice, but we place it at the start to be safe.
        sp_pr.insert(0, nf)
        return
    if isinstance(fill, SolidFill):
        hex6 = _color_to_hex(fill.color)
        if hex6 is None:
            return  # theme-only, leave existing fill alone
        _clear_fill_children(sp_pr)
        sp_pr.insert(0, _make_solid_fill(fill.color))
        return
    if isinstance(fill, GradientFill):
        _clear_fill_children(sp_pr)
        grad = etree.Element(_q(A_NS, "gradFill"))
        gs_lst = etree.SubElement(grad, _q(A_NS, "gsLst"))
        for stop in fill.stops:
            gs = etree.SubElement(gs_lst, _q(A_NS, "gs"))
            gs.set("pos", str(int(stop.pos * 100000)))
            hex6 = _color_to_hex(stop.color)
            if hex6:
                srgb = etree.SubElement(gs, _q(A_NS, "srgbClr"))
                srgb.set("val", hex6)
        lin = etree.SubElement(grad, _q(A_NS, "lin"))
        lin.set("ang", str(int(fill.angle_deg * 60000)))
        lin.set("scaled", "0")
        sp_pr.insert(0, grad)
        return
    if isinstance(fill, ImageFill):
        # Leaving existing blipFill as-is is safer than crafting a new one
        # without the relationship ID machinery.
        return


def _patch_line(sp_pr: etree._Element, line: LineStyle) -> None:
    ln = sp_pr.find(_q(A_NS, "ln"))
    if ln is None:
        ln = etree.SubElement(sp_pr, _q(A_NS, "ln"))
    if line.width_emu:
        ln.set("w", str(int(line.width_emu)))
    if line.color is not None:
        _clear_fill_children(ln)
        hex6 = _color_to_hex(line.color)
        if hex6:
            ln.insert(0, _make_solid_fill(line.color))
    if line.dash:
        # Remove any existing prstDash then add a new one
        for d in ln.findall(_q(A_NS, "prstDash")):
            ln.remove(d)
        d = etree.SubElement(ln, _q(A_NS, "prstDash"))
        d.set("val", line.dash)


# ---- text -----------------------------------------------------------------


def _find_tx_body(el: etree._Element) -> etree._Element | None:
    # Direct child only (see _find_sp_pr comment).
    for tag in (_q(P_NS, "txBody"), _q(A_NS, "txBody")):
        f = el.find(tag)
        if f is not None:
            return f
    return None


def _iter_ap(tx_body: etree._Element) -> list[etree._Element]:
    return tx_body.findall(_q(A_NS, "p"))


def _iter_ar(ap: etree._Element) -> list[etree._Element]:
    return ap.findall(_q(A_NS, "r"))


def _patch_text_frame(
    tx_body: etree._Element,
    tf_model: TextFrame,
    notes: list[str],
) -> None:
    paras = _iter_ap(tx_body)
    for i, para_model in enumerate(tf_model.paragraphs):
        if i >= len(paras):
            # model has more paragraphs than XML — skip adding new ones in MVP
            notes.append(f"skipped extra paragraph {i} (paragraph creation not yet supported)")
            continue
        _patch_paragraph(paras[i], para_model, notes)


def _patch_paragraph(
    ap: etree._Element,
    para_model: Paragraph,
    notes: list[str],
) -> None:
    # Alignment on <a:pPr algn="...">
    if para_model.alignment is not None:
        p_pr = ap.find(_q(A_NS, "pPr"))
        if p_pr is None:
            p_pr = etree.Element(_q(A_NS, "pPr"))
            ap.insert(0, p_pr)
        algn_map = {"left": "l", "center": "ctr", "right": "r", "justify": "just"}
        algn = algn_map.get(para_model.alignment)
        if algn:
            p_pr.set("algn", algn)

    runs = _iter_ar(ap)
    for i, run_model in enumerate(para_model.runs):
        if i >= len(runs):
            notes.append("skipped extra run (run creation not yet supported)")
            continue
        _patch_run(runs[i], run_model)


def _patch_run(ar: etree._Element, run_model: TextRun) -> None:
    # Text content
    t = ar.find(_q(A_NS, "t"))
    if t is None:
        t = etree.SubElement(ar, _q(A_NS, "t"))
    t.text = run_model.text

    # rPr
    r_pr = ar.find(_q(A_NS, "rPr"))
    if r_pr is None:
        r_pr = etree.Element(_q(A_NS, "rPr"))
        ar.insert(0, r_pr)

    font = run_model.font
    if font.size_pt is not None:
        r_pr.set("sz", str(int(round(font.size_pt * 100))))
    if font.bold is not None:
        r_pr.set("b", "1" if font.bold else "0")
    if font.italic is not None:
        r_pr.set("i", "1" if font.italic else "0")
    if font.underline is not None:
        r_pr.set("u", "sng" if font.underline else "none")

    # Color: replace solidFill child if the model has a concrete rgb
    if font.color is not None:
        hex6 = _color_to_hex(font.color)
        if hex6:
            _clear_fill_children(r_pr)
            r_pr.insert(0, _make_solid_fill(font.color))

    # Font family on <a:latin typeface="..."/>
    if font.name:
        for latin in r_pr.findall(_q(A_NS, "latin")):
            r_pr.remove(latin)
        latin = etree.SubElement(r_pr, _q(A_NS, "latin"))
        latin.set("typeface", font.name)


# ---------------------------------------------------------------------------
# Convenience: load a deck from model.json
# ---------------------------------------------------------------------------


def load_deck_from_json(path: str | Path) -> Deck:
    """Parse a serialized model.json back into a Deck dataclass tree.

    Only the fields the applier reads are reconstructed with strong typing;
    everything else stays as nested dicts on the dataclass. Good enough for
    the applier's needs.
    """
    import json

    with open(path) as f:
        raw = json.load(f)

    from .schema import (
        BaseShape,
        Color,
        Deck,
        GradientFill,
        GradientStop,
        ImageFill,
        LineStyle,
        NoFill,
        Paragraph,
        RunFont,
        ShapeGeometry,
        Slide,
        SlideBackground,
        SolidFill,
        Table,
        TableCell,
        TextFrame,
        TextRun,
    )

    def color(d):
        if d is None:
            return None
        return Color(rgb=d.get("rgb"), theme=d.get("theme"), alpha=d.get("alpha", 1.0))

    def fill(d):
        if d is None:
            return None
        k = d.get("kind")
        if k == "solid":
            return SolidFill(color=color(d.get("color")) or Color())
        if k == "gradient":
            stops = [GradientStop(pos=s.get("pos", 0.0), color=color(s.get("color")) or Color()) for s in d.get("stops", [])]
            return GradientFill(angle_deg=d.get("angle_deg", 0.0), stops=stops)
        if k == "image":
            return ImageFill(image_ref=d.get("image_ref", ""))
        if k == "none":
            return NoFill()
        return None

    def line(d):
        if d is None:
            return None
        return LineStyle(color=color(d.get("color")), width_emu=d.get("width_emu", 0), dash=d.get("dash"))

    def run(d):
        f = d.get("font") or {}
        return TextRun(
            id=d["id"],
            text=d.get("text", ""),
            font=RunFont(
                name=f.get("name"),
                size_pt=f.get("size_pt"),
                bold=f.get("bold"),
                italic=f.get("italic"),
                underline=f.get("underline"),
                color=color(f.get("color")),
            ),
            hyperlink=d.get("hyperlink"),
        )

    def paragraph(d):
        return Paragraph(
            id=d["id"],
            runs=[run(r) for r in d.get("runs", [])],
            alignment=d.get("alignment"),
            level=d.get("level", 0),
            bullet=d.get("bullet"),
            space_before_pt=d.get("space_before_pt"),
            space_after_pt=d.get("space_after_pt"),
            line_height=d.get("line_height"),
        )

    def text_frame(d):
        if d is None:
            return None
        return TextFrame(
            paragraphs=[paragraph(p) for p in d.get("paragraphs", [])],
            anchor=d.get("anchor"),
            word_wrap=d.get("word_wrap", True),
            auto_size=d.get("auto_size"),
            margin_left_emu=d.get("margin_left_emu", 0),
            margin_right_emu=d.get("margin_right_emu", 0),
            margin_top_emu=d.get("margin_top_emu", 0),
            margin_bottom_emu=d.get("margin_bottom_emu", 0),
        )

    def geometry(d):
        if d is None:
            return None
        return ShapeGeometry(
            svg_path=d.get("svg_path", ""),
            path_w=d.get("path_w", 1.0),
            path_h=d.get("path_h", 1.0),
            preset=d.get("preset"),
            flip_h=d.get("flip_h", False),
            flip_v=d.get("flip_v", False),
            fill_mode=d.get("fill_mode", "both"),
        )

    def table(d):
        if d is None:
            return None
        cells = [
            [
                TableCell(
                    text=text_frame(c.get("text")),
                    fill=fill(c.get("fill")),
                    row_span=c.get("row_span", 1),
                    col_span=c.get("col_span", 1),
                    merged_skip=c.get("merged_skip", False),
                )
                for c in row
            ]
            for row in d.get("cells", [])
        ]
        return Table(
            rows=d.get("rows", 0),
            cols=d.get("cols", 0),
            col_widths_emu=d.get("col_widths_emu", []),
            row_heights_emu=d.get("row_heights_emu", []),
            cells=cells,
        )

    def shape(d):
        s = BaseShape(
            id=d["id"],
            name=d.get("name", ""),
            kind=d.get("kind", "unknown"),
            x_emu=d.get("x_emu", 0),
            y_emu=d.get("y_emu", 0),
            w_emu=d.get("w_emu", 0),
            h_emu=d.get("h_emu", 0),
            rotation=d.get("rotation", 0.0),
            z=d.get("z", 0),
            fill=fill(d.get("fill")),
            line=line(d.get("line")),
            text=text_frame(d.get("text")),
            placeholder_type=d.get("placeholder_type"),
            placeholder_idx=d.get("placeholder_idx"),
            auto_shape_type=d.get("auto_shape_type"),
            geometry=geometry(d.get("geometry")),
            image_ref=d.get("image_ref"),
            table=table(d.get("table")),
            raw_xml_available=d.get("raw_xml_available", False),
        )
        s.children = [shape(c) for c in d.get("children", [])]
        return s

    def slide(d):
        return Slide(
            id=d["id"],
            index=d.get("index", 0),
            w_emu=d.get("w_emu", 0),
            h_emu=d.get("h_emu", 0),
            background=SlideBackground(fill=fill((d.get("background") or {}).get("fill"))),
            shapes=[shape(s) for s in d.get("shapes", [])],
            notes=d.get("notes"),
            pdf_spans=[],  # not needed for applying
        )

    return Deck(
        source_path=raw.get("source_path", ""),
        title=raw.get("title", ""),
        w_emu=raw.get("w_emu", 0),
        h_emu=raw.get("h_emu", 0),
        slide_count=raw.get("slide_count", 0),
        slides=[slide(s) for s in raw.get("slides", [])],
        media_dir=raw.get("media_dir", "media"),
    )
