"""
PPTX → structured JSON model.

Walks a Presentation using python-pptx and emits a Deck dataclass tree.
Images are extracted to `<out_dir>/media/` and referenced by relative path.

Design notes:
- We prefer to be *lossy-but-correct* in the MVP: we extract what python-pptx
  reliably exposes (explicit RGB colors, sizes, positions, text runs, images,
  basic tables). Things that require theme/master inheritance resolution
  (theme colors, font inheritance) are captured when present and otherwise
  left unset so the renderer can apply sensible defaults.
- Every shape/paragraph/run gets a stable id so the AI layer and the HTML
  layer can address them.
"""

from __future__ import annotations

import hashlib
import os
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_FILL_TYPE, MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn
from pptx.util import Emu

from .geom import extract_geometry
from .theme import (
    NSMAP,
    Theme,
    color_from_xml,
    fill_from_xml,
    read_theme,
    text_color_from_xml,
)
from .schema import (
    BaseShape,
    Color,
    Deck,
    Fill,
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


# ---------------------------------------------------------------------------
# small helpers
# ---------------------------------------------------------------------------


def _mk_id(prefix: str, *parts: Any) -> str:
    key = ":".join(str(p) for p in parts)
    h = hashlib.md5(key.encode()).hexdigest()[:8]
    return f"{prefix}_{h}"


def _safe(fn, default=None):
    try:
        return fn()
    except Exception:
        return default


def _color_from_pptx(color_obj, theme: Theme | None = None) -> Color | None:
    """Turn a pptx ColorFormat into our Color, if we can."""
    if color_obj is None:
        return None
    try:
        rgb = color_obj.rgb
        if isinstance(rgb, RGBColor):
            return Color(rgb=str(rgb))
    except Exception:
        pass
    try:
        theme_color = color_obj.theme_color
        if theme_color is not None:
            name = str(theme_color).split(".")[-1].lower()
            if theme is not None:
                resolved = theme.resolve(name)
                if resolved:
                    return Color(rgb=resolved)
            return Color(theme=name)
    except Exception:
        pass
    return None


def _fill_from_pptx(fill, theme: Theme | None = None) -> Fill | None:
    """Extract a fill, handling the common cases."""
    if fill is None:
        return None
    try:
        ftype = fill.type
    except Exception:
        return None
    if ftype is None:
        return None
    if ftype == MSO_FILL_TYPE.SOLID:
        c = _color_from_pptx(fill.fore_color, theme)
        return SolidFill(color=c or Color())
    if ftype == MSO_FILL_TYPE.BACKGROUND:
        return NoFill()
    if ftype == MSO_FILL_TYPE.GRADIENT:
        stops: list[GradientStop] = []
        try:
            for gs in fill.gradient_stops:
                c = _color_from_pptx(gs.color, theme)
                stops.append(GradientStop(pos=gs.position, color=c or Color()))
        except Exception:
            pass
        return GradientFill(stops=stops)
    if ftype == MSO_FILL_TYPE.PICTURE:
        # We'd need the blip ref; skipped in MVP
        return ImageFill(image_ref="")
    # PATTERNED, TEXTURED, GROUP etc. not yet modeled
    return NoFill()


def _line_from_pptx(line, theme: Theme | None = None) -> LineStyle | None:
    if line is None:
        return None
    try:
        width = int(line.width) if line.width is not None else 0
    except Exception:
        width = 0
    color = None
    try:
        color = _color_from_pptx(line.color, theme)
    except Exception:
        color = None
    dash = None
    try:
        if line.dash_style is not None:
            dash = str(line.dash_style).split(".")[-1].lower()
    except Exception:
        dash = None
    if width == 0 and color is None and dash is None:
        return None
    return LineStyle(color=color, width_emu=width, dash=dash)


# ---------------------------------------------------------------------------
# text extraction
# ---------------------------------------------------------------------------


_ALIGN_MAP = {
    PP_ALIGN.LEFT: "left",
    PP_ALIGN.CENTER: "center",
    PP_ALIGN.RIGHT: "right",
    PP_ALIGN.JUSTIFY: "justify",
    PP_ALIGN.DISTRIBUTE: "justify",
    PP_ALIGN.JUSTIFY_LOW: "justify",
    PP_ALIGN.THAI_DISTRIBUTE: "justify",
}

_ANCHOR_MAP = {
    MSO_ANCHOR.TOP: "top",
    MSO_ANCHOR.MIDDLE: "middle",
    MSO_ANCHOR.BOTTOM: "bottom",
}


def _extract_run(run, para_id: str, run_idx: int, theme: Theme | None = None) -> TextRun:
    font = run.font
    color = _safe(lambda: _color_from_pptx(font.color, theme))
    # Fallback: walk the run's XML directly (handles schemeClr that pptx skips).
    if color is None or color.rgb is None:
        rPr = _safe(lambda: run._r.get_or_add_rPr())
        xml_color = _safe(lambda: text_color_from_xml(rPr, theme)) if theme else None
        if xml_color and xml_color.rgb:
            color = xml_color
    rf = RunFont(
        name=_safe(lambda: font.name),
        size_pt=_safe(lambda: font.size.pt if font.size is not None else None),
        bold=_safe(lambda: font.bold),
        italic=_safe(lambda: font.italic),
        underline=_safe(lambda: bool(font.underline) if font.underline is not None else None),
        color=color,
    )
    hyperlink = _safe(lambda: run.hyperlink.address)
    return TextRun(
        id=_mk_id("run", para_id, run_idx),
        text=run.text or "",
        font=rf,
        hyperlink=hyperlink,
    )


def _extract_paragraph(para, shape_id: str, para_idx: int, theme: Theme | None = None) -> Paragraph:
    para_id = _mk_id("p", shape_id, para_idx)
    runs = [_extract_run(r, para_id, i, theme) for i, r in enumerate(para.runs)]
    if not runs and para.text:
        runs = [TextRun(id=_mk_id("run", para_id, 0), text=para.text)]
    alignment = _ALIGN_MAP.get(_safe(lambda: para.alignment))
    return Paragraph(
        id=para_id,
        runs=runs,
        alignment=alignment,
        level=_safe(lambda: para.level, 0) or 0,
        space_before_pt=_safe(lambda: para.space_before.pt if para.space_before else None),
        space_after_pt=_safe(lambda: para.space_after.pt if para.space_after else None),
        line_height=_safe(lambda: float(para.line_spacing) if para.line_spacing is not None else None),
    )


def _extract_text_frame(tf, shape_id: str, theme: Theme | None = None) -> TextFrame:
    paragraphs = [_extract_paragraph(p, shape_id, i, theme) for i, p in enumerate(tf.paragraphs)]
    anchor = _ANCHOR_MAP.get(_safe(lambda: tf.vertical_anchor))
    return TextFrame(
        paragraphs=paragraphs,
        anchor=anchor,
        word_wrap=bool(_safe(lambda: tf.word_wrap, True)),
        margin_left_emu=int(_safe(lambda: tf.margin_left, 0) or 0),
        margin_right_emu=int(_safe(lambda: tf.margin_right, 0) or 0),
        margin_top_emu=int(_safe(lambda: tf.margin_top, 0) or 0),
        margin_bottom_emu=int(_safe(lambda: tf.margin_bottom, 0) or 0),
    )


# ---------------------------------------------------------------------------
# picture extraction
# ---------------------------------------------------------------------------


def _extract_picture(shape, media_dir: Path, shape_id: str) -> str | None:
    try:
        img = shape.image
    except Exception:
        return None
    blob = img.blob
    ext = img.ext or "png"
    # hash the blob so duplicates dedupe
    h = hashlib.md5(blob).hexdigest()[:16]
    fname = f"{h}.{ext}"
    fp = media_dir / fname
    if not fp.exists():
        fp.write_bytes(blob)
    return f"media/{fname}"


# Office-style SVG icons are stored as an extension on <a:blip>. The raster
# blip points to the PNG fallback; a sibling <asvg:svgBlip r:embed="..."/>
# under <a:extLst> references the vector source. We surface that SVG so the
# AI can edit the paths/colors instead of treating the icon as opaque.
_SVG_EXT_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"


def _extract_picture_svg(shape, media_dir: Path) -> str | None:
    try:
        el = shape._element
    except Exception:
        return None
    # Find the <a:blip> in this picture element
    blip = None
    for e in el.iter(qn("a:blip")):
        blip = e
        break
    if blip is None:
        return None
    # Walk extLst children for svgBlip
    ext_lst = blip.find(qn("a:extLst"))
    if ext_lst is None:
        return None
    svg_rel = None
    for ext in ext_lst.findall(qn("a:ext")):
        for child in ext:
            tag = child.tag
            if tag.endswith("}svgBlip") or "svg" in tag.lower():
                svg_rel = child.get(
                    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
                )
                if svg_rel:
                    break
        if svg_rel:
            break
    if not svg_rel:
        return None
    # Resolve the relationship to the part name
    try:
        part = shape.part
        rel = part.rels[svg_rel]
        target_part = rel.target_part
        blob = target_part.blob
    except Exception:
        return None
    h = hashlib.md5(blob).hexdigest()[:16]
    fname = f"{h}.svg"
    fp = media_dir / fname
    if not fp.exists():
        fp.write_bytes(blob)
    return f"media/{fname}"


# ---------------------------------------------------------------------------
# table extraction
# ---------------------------------------------------------------------------


def _extract_table(tbl_shape, shape_id: str, theme: Theme | None = None) -> Table:
    tbl = tbl_shape.table
    rows = len(tbl.rows)
    cols = len(tbl.columns)
    col_widths = [int(c.width) for c in tbl.columns]
    row_heights = [int(r.height) for r in tbl.rows]
    cells: list[list[TableCell]] = []
    for ri, row in enumerate(tbl.rows):
        row_cells: list[TableCell] = []
        for ci, cell in enumerate(row.cells):
            cell_id = f"{shape_id}_r{ri}c{ci}"
            tf = None
            if cell.text_frame is not None:
                tf = _extract_text_frame(cell.text_frame, cell_id, theme)
            fill = _fill_from_pptx(_safe(lambda: cell.fill), theme)
            row_cells.append(
                TableCell(
                    text=tf,
                    fill=fill,
                    row_span=int(_safe(lambda: cell.span_height, 1) or 1),
                    col_span=int(_safe(lambda: cell.span_width, 1) or 1),
                    merged_skip=bool(_safe(lambda: cell.is_spanned, False)),
                )
            )
        cells.append(row_cells)
    return Table(
        rows=rows,
        cols=cols,
        col_widths_emu=col_widths,
        row_heights_emu=row_heights,
        cells=cells,
    )


# ---------------------------------------------------------------------------
# shape dispatcher
# ---------------------------------------------------------------------------


def _classify_shape(shape) -> str:
    try:
        st = shape.shape_type
    except Exception:
        return "unknown"
    mapping = {
        MSO_SHAPE_TYPE.AUTO_SHAPE: "auto_shape",
        MSO_SHAPE_TYPE.PICTURE: "picture",
        MSO_SHAPE_TYPE.GROUP: "group",
        MSO_SHAPE_TYPE.PLACEHOLDER: "placeholder",
        MSO_SHAPE_TYPE.TABLE: "table",
        MSO_SHAPE_TYPE.CHART: "chart",
        MSO_SHAPE_TYPE.LINE: "connector",
        MSO_SHAPE_TYPE.TEXT_BOX: "text",
        MSO_SHAPE_TYPE.FREEFORM: "auto_shape",
    }
    return mapping.get(st, "unknown")


def _sp_pr(shape):
    """Return the <a:spPr> / <p:spPr> element for a shape, or None."""
    try:
        el = shape._element
    except Exception:
        return None
    for xpath in (".//p:spPr", ".//a:spPr"):
        found = el.find(xpath, NSMAP)
        if found is not None:
            return found
    return None


def _group_transform(group_shape):
    """Return (off_x, off_y, ext_cx, ext_cy, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy).

    PPT group shapes use a nested coordinate system: children specify positions in
    the chOff/chExt space, which is then mapped onto the group's off/ext rectangle
    on the slide. We read the xfrm directly because python-pptx doesn't expose it.
    """
    try:
        el = group_shape._element
    except Exception:
        return None
    xfrm = el.find(".//p:grpSpPr/a:xfrm", NSMAP)
    if xfrm is None:
        xfrm = el.find(".//a:grpSpPr/a:xfrm", NSMAP)
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NSMAP)
    ext = xfrm.find("a:ext", NSMAP)
    chOff = xfrm.find("a:chOff", NSMAP)
    chExt = xfrm.find("a:chExt", NSMAP)
    if off is None or ext is None or chOff is None or chExt is None:
        return None
    try:
        return (
            int(off.get("x", "0")),
            int(off.get("y", "0")),
            int(ext.get("cx", "0")),
            int(ext.get("cy", "0")),
            int(chOff.get("x", "0")),
            int(chOff.get("y", "0")),
            int(chExt.get("cx", "1")) or 1,
            int(chExt.get("cy", "1")) or 1,
        )
    except ValueError:
        return None


def _apply_group_transform(child_shape: BaseShape, tform) -> None:
    """Map a child's (x, y, w, h) from group-internal space into slide space."""
    off_x, off_y, ext_cx, ext_cy, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy = tform
    sx = ext_cx / ch_ext_cx
    sy = ext_cy / ch_ext_cy
    child_shape.x_emu = int(off_x + (child_shape.x_emu - ch_off_x) * sx)
    child_shape.y_emu = int(off_y + (child_shape.y_emu - ch_off_y) * sy)
    child_shape.w_emu = int(child_shape.w_emu * sx)
    child_shape.h_emu = int(child_shape.h_emu * sy)
    # Recursively apply to grandchildren (group within group)
    for gc in child_shape.children:
        _apply_group_transform(gc, tform)


def _extract_shape(shape, media_dir: Path, z: int, slide_idx: int, theme: Theme | None = None, parent_key: str = "") -> BaseShape | None:
    kind = _classify_shape(shape)
    # group shape position comes from shape.left/top; children have their own
    shape_key = f"{parent_key}:{shape.shape_id}" if parent_key else f"s{slide_idx}:{shape.shape_id}"
    shape_id = _mk_id("sh", shape_key)

    try:
        left = int(shape.left) if shape.left is not None else 0
        top = int(shape.top) if shape.top is not None else 0
        width = int(shape.width) if shape.width is not None else 0
        height = int(shape.height) if shape.height is not None else 0
    except Exception:
        left = top = width = height = 0

    rotation = float(_safe(lambda: shape.rotation, 0.0) or 0.0)

    # placeholder info
    ph_type = None
    ph_idx = None
    try:
        if shape.is_placeholder:
            pf = shape.placeholder_format
            ph_type = str(pf.type).split(".")[-1].lower() if pf.type is not None else None
            ph_idx = pf.idx
    except Exception:
        pass

    # auto_shape geometry
    auto_shape_type = None
    if kind in {"auto_shape", "placeholder"}:
        try:
            if shape.auto_shape_type is not None:
                auto_shape_type = str(shape.auto_shape_type).split(".")[-1].lower()
        except Exception:
            pass

    # fills / lines: only valid for non-group, non-picture
    fill = None
    line = None
    geometry: ShapeGeometry | None = None
    if kind not in {"group", "picture"}:
        fill = _fill_from_pptx(_safe(lambda: shape.fill), theme)
        # Fallback: walk spPr XML directly if python-pptx gave us nothing useful.
        sp = _sp_pr(shape)
        if fill is None or (isinstance(fill, SolidFill) and fill.color.rgb is None and fill.color.theme is None):
            xf = fill_from_xml(sp, theme) if theme else None
            if xf is not None:
                fill = xf
        line = _line_from_pptx(_safe(lambda: shape.line), theme)
        # Pull geometry from the raw spPr (covers both prstGeom and custGeom).
        if kind != "table":
            try:
                geometry = extract_geometry(sp, width, height)
            except Exception:
                geometry = None

    # text
    text = None
    if kind != "group" and _safe(lambda: shape.has_text_frame, False):
        text = _extract_text_frame(shape.text_frame, shape_id, theme)
        # if the shape has text but no other specific kind, mark as text
        if kind in {"placeholder", "auto_shape"} and text and any(
            r.text.strip() for p in text.paragraphs for r in p.runs
        ):
            # keep original kind so the renderer can distinguish shape-with-text
            # vs pure text box; both are rendered the same way but styling differs
            pass

    # picture
    image_ref = None
    svg_ref = None
    if kind == "picture":
        image_ref = _extract_picture(shape, media_dir, shape_id)
        svg_ref = _extract_picture_svg(shape, media_dir)

    # table
    table = None
    if kind == "table" and _safe(lambda: shape.has_table, False):
        table = _extract_table(shape, shape_id, theme)

    base = BaseShape(
        id=shape_id,
        name=_safe(lambda: shape.name, "") or "",
        kind=kind,
        x_emu=left,
        y_emu=top,
        w_emu=width,
        h_emu=height,
        rotation=rotation,
        z=z,
        fill=fill,
        line=line,
        text=text,
        placeholder_type=ph_type,
        placeholder_idx=ph_idx,
        auto_shape_type=auto_shape_type,
        geometry=geometry,
        image_ref=image_ref,
        svg_ref=svg_ref,
        table=table,
    )

    if kind == "group":
        try:
            children = list(shape.shapes)
        except Exception:
            children = []
        tform = _group_transform(shape)
        for cz, child in enumerate(children):
            ch = _extract_shape(child, media_dir, cz, slide_idx, theme, parent_key=shape_key)
            if ch is not None:
                if tform is not None:
                    _apply_group_transform(ch, tform)
                base.children.append(ch)

    return base


# ---------------------------------------------------------------------------
# slide + deck
# ---------------------------------------------------------------------------


def _extract_slide_background(slide) -> SlideBackground:
    bg = SlideBackground()
    try:
        fill = slide.background.fill
        bg.fill = _fill_from_pptx(fill)
    except Exception:
        pass
    return bg


def _extract_slide(slide, index: int, media_dir: Path, w_emu: int, h_emu: int, theme: Theme | None = None) -> Slide:
    slide_id = _mk_id("slide", slide.slide_id, index)
    shapes: list[BaseShape] = []
    for z, shape in enumerate(slide.shapes):
        sh = _extract_shape(shape, media_dir, z, index, theme)
        if sh is not None:
            shapes.append(sh)
    notes = None
    try:
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text or None
    except Exception:
        pass
    return Slide(
        id=slide_id,
        index=index,
        w_emu=w_emu,
        h_emu=h_emu,
        background=_extract_slide_background(slide),
        shapes=shapes,
        notes=notes,
    )


def extract_deck(pptx_path: str | os.PathLike, out_dir: str | os.PathLike) -> Deck:
    out = Path(out_dir)
    media_dir = out / "media"
    media_dir.mkdir(parents=True, exist_ok=True)

    prs = Presentation(str(pptx_path))
    w_emu = int(prs.slide_width)
    h_emu = int(prs.slide_height)

    theme = read_theme(str(pptx_path))

    title = _safe(lambda: prs.core_properties.title) or Path(pptx_path).stem
    deck = Deck(
        source_path=str(pptx_path),
        title=title,
        w_emu=w_emu,
        h_emu=h_emu,
        slide_count=len(prs.slides),
    )

    for idx, slide in enumerate(prs.slides):
        deck.slides.append(_extract_slide(slide, idx, media_dir, w_emu, h_emu, theme))

    return deck
