"""
Structured Deck → HTML per slide + index viewer.

Rendering rules:
- Slide container is sized in px at 96 DPI from the EMU dimensions.
- Every shape is absolutely positioned within that container.
- Every visible node carries `data-shape-id`, `data-para-id`, `data-run-id`
  so the AI layer can edit by id without parsing the DOM.
- Text nodes are `contenteditable="true"` so a human can also edit inline
  (the AI tool UI can toggle that).
- Non-rectangular auto_shapes are rendered as rectangles in the MVP but
  their `auto_shape_type` is preserved on `data-auto-shape` for future
  SVG-based geometry rendering.
"""

from __future__ import annotations

import html
import json
import math
from pathlib import Path

from .schema import (
    BaseShape,
    Color,
    Deck,
    Fill,
    GradientFill,
    ImageFill,
    NoFill,
    Paragraph,
    PdfTextSpan,
    ShapeGeometry,
    Slide,
    SolidFill,
    Table,
    TableCell,
    TextFrame,
    TextRun,
    emu_to_px,
    to_jsonable,
)


# Default font stack -- McKinsey-ish fallback that handles CJK on macOS/Windows
FONT_STACK_FALLBACK = (
    '"McKinsey Sans", "Bower", "Helvetica Neue", "Segoe UI", Helvetica, Arial, '
    '"PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", sans-serif'
)


def _css_escape(s: str) -> str:
    return s.replace("\\", "\\\\").replace('"', '\\"')


def _esc(s: str) -> str:
    return html.escape(s, quote=True)


# ---------------------------------------------------------------------------
# fill / line → css
# ---------------------------------------------------------------------------


def _as_color(c) -> Color | None:
    if c is None:
        return None
    if isinstance(c, Color):
        return c
    if isinstance(c, dict):
        return Color(**{k: v for k, v in c.items() if k in {"rgb", "theme", "alpha"}})
    return None


def _fill_to_css_background(fill: Fill | None) -> str:
    if fill is None:
        return ""
    kind = getattr(fill, "kind", None)
    if kind == "solid":
        col = _as_color(fill.color if isinstance(fill, SolidFill) else None)
        if col is None or (col.rgb is None and col.theme is None):
            return ""
        return f"background:{col.css('transparent')};"
    if kind == "gradient" and isinstance(fill, GradientFill):
        stops_css: list[str] = []
        for s in fill.stops:
            col = _as_color(s.color)
            if col is None:
                continue
            stops_css.append(f"{col.css('transparent')} {s.pos*100:.1f}%")
        if stops_css:
            return f"background:linear-gradient({fill.angle_deg}deg, {', '.join(stops_css)});"
    if kind == "image" and isinstance(fill, ImageFill) and fill.image_ref:
        return f"background:url('{_esc(fill.image_ref)}') center/cover no-repeat;"
    return ""


def _line_to_css(line) -> str:
    if line is None:
        return ""
    width_px = emu_to_px(line.width_emu)
    if width_px <= 0:
        return ""
    color = line.color
    color_css = color.css("#000") if color is not None else "#000"
    dash = line.dash or "solid"
    style = "dashed" if "dash" in dash else ("dotted" if "dot" in dash else "solid")
    return f"border:{width_px:.2f}px {style} {color_css};box-sizing:border-box;"


def _fill_to_svg_attrs(fill: Fill | None, svg_id: str) -> tuple[str, str]:
    """Return (fill_attr_value, gradient_def_markup) for an SVG <path>.

    If the fill is a gradient we emit an <linearGradient> definition and
    reference it via url(#id).
    """
    if fill is None:
        return ("none", "")
    kind = getattr(fill, "kind", None)
    if kind == "solid":
        col = _as_color(fill.color) if isinstance(fill, SolidFill) else None
        if col is None or (col.rgb is None and col.theme is None):
            return ("none", "")
        return (col.css("#000000"), "")
    if kind == "gradient" and isinstance(fill, GradientFill):
        stops = []
        for s in fill.stops:
            col = _as_color(s.color)
            if col is None:
                continue
            stops.append(
                f'<stop offset="{s.pos*100:.1f}%" stop-color="{col.css("#000000")}"/>'
            )
        if not stops:
            return ("none", "")
        # PPT angles: 0° = left→right. Convert to x1,y1,x2,y2 unit vector.
        ang = math.radians(fill.angle_deg or 0)
        x1 = 0.5 - 0.5 * math.cos(ang)
        y1 = 0.5 - 0.5 * math.sin(ang)
        x2 = 0.5 + 0.5 * math.cos(ang)
        y2 = 0.5 + 0.5 * math.sin(ang)
        grad = (
            f'<linearGradient id="{svg_id}" x1="{x1:.3f}" y1="{y1:.3f}" '
            f'x2="{x2:.3f}" y2="{y2:.3f}">{"".join(stops)}</linearGradient>'
        )
        return (f"url(#{svg_id})", grad)
    if kind == "image" and isinstance(fill, ImageFill) and fill.image_ref:
        pat = (
            f'<pattern id="{svg_id}" patternUnits="objectBoundingBox" width="1" height="1">'
            f'<image href="{_esc(fill.image_ref)}" x="0" y="0" width="1" height="1" '
            f'preserveAspectRatio="xMidYMid slice"/></pattern>'
        )
        return (f"url(#{svg_id})", pat)
    return ("none", "")


def _line_to_svg_attrs(line) -> tuple[str, float, str]:
    """Return (stroke, stroke_width_px, stroke_dasharray)."""
    if line is None or line.width_emu <= 0:
        return ("none", 0.0, "")
    w = emu_to_px(line.width_emu)
    col = line.color.css("#000") if line.color is not None else "#000"
    dash = ""
    if line.dash and "dash" in line.dash:
        dash = f"{w*3:.2f} {w*2:.2f}"
    elif line.dash and "dot" in line.dash:
        dash = f"{w:.2f} {w*2:.2f}"
    return (col, w, dash)


# ---------------------------------------------------------------------------
# text rendering
# ---------------------------------------------------------------------------


def _run_to_html(run: TextRun) -> str:
    font = run.font
    styles: list[str] = []
    if font.name:
        styles.append(f'font-family:"{_css_escape(font.name)}", {FONT_STACK_FALLBACK}')
    if font.size_pt:
        styles.append(f"font-size:{font.size_pt}pt")
    if font.bold:
        styles.append("font-weight:700")
    elif font.bold is False:
        styles.append("font-weight:400")
    if font.italic:
        styles.append("font-style:italic")
    if font.underline:
        styles.append("text-decoration:underline")
    col = _as_color(font.color)
    if col is not None and (col.rgb is not None or col.theme is not None):
        styles.append(f"color:{col.css('inherit')}")
    style_attr = f' style="{";".join(styles)}"' if styles else ""
    text = _esc(run.text) if run.text else ""
    # Preserve whitespace runs (spaces between words are often their own runs
    # in PowerPoint). Without this, a run containing only " " collapses to
    # nothing and words glue together.
    if run.text and run.text.strip() == "" and run.text != "":
        style_attr = style_attr[:-1] + ';white-space:pre"' if style_attr else ' style="white-space:pre"'
    if run.hyperlink:
        return f'<a href="{_esc(run.hyperlink)}" data-run-id="{run.id}"{style_attr}>{text}</a>'
    return f'<span data-run-id="{run.id}"{style_attr}>{text}</span>'


def _para_to_html(p: Paragraph) -> str:
    styles: list[str] = []
    if p.alignment:
        styles.append(f"text-align:{p.alignment}")
    if p.space_before_pt is not None:
        styles.append(f"margin-top:{p.space_before_pt}pt")
    if p.space_after_pt is not None:
        styles.append(f"margin-bottom:{p.space_after_pt}pt")
    if p.line_height is not None:
        styles.append(f"line-height:{p.line_height}")
    if p.level:
        styles.append(f"margin-left:{p.level * 18}px")
    style_attr = f' style="{";".join(styles)}"' if styles else ""
    if not p.runs:
        return f'<p data-para-id="{p.id}"{style_attr}><br></p>'
    runs_html = "".join(_run_to_html(r) for r in p.runs)
    return f'<p data-para-id="{p.id}"{style_attr}>{runs_html}</p>'


def _text_frame_to_html(tf: TextFrame) -> str:
    paras = "\n".join(_para_to_html(p) for p in tf.paragraphs)
    anchor = tf.anchor or "top"
    anchor_css = {"top": "flex-start", "middle": "center", "bottom": "flex-end"}[anchor]
    margin = (
        f"padding:{emu_to_px(tf.margin_top_emu):.2f}px {emu_to_px(tf.margin_right_emu):.2f}px "
        f"{emu_to_px(tf.margin_bottom_emu):.2f}px {emu_to_px(tf.margin_left_emu):.2f}px;"
    )
    word_wrap = "white-space:normal;" if tf.word_wrap else "white-space:nowrap;"
    # Individual runs carry `contenteditable` in Edit mode (see viewer.js) so
    # the whole frame stays non-editable — prevents accidental drag/selection
    # of the entire shape and lets us persist per-run edits granularly.
    return (
        f'<div class="tf" '
        f'style="display:flex;flex-direction:column;justify-content:{anchor_css};'
        f'width:100%;height:100%;{margin}{word_wrap}">'
        f"{paras}</div>"
    )


# ---------------------------------------------------------------------------
# table rendering
# ---------------------------------------------------------------------------


def _table_to_html(tbl: Table, shape_id: str) -> str:
    col_defs = "".join(
        f'<col style="width:{emu_to_px(w):.2f}px">' for w in tbl.col_widths_emu
    )
    rows_html: list[str] = []
    for ri, row in enumerate(tbl.cells):
        cells_html: list[str] = []
        for ci, cell in enumerate(row):
            if cell.merged_skip:
                continue
            bg = _fill_to_css_background(cell.fill)
            span_attrs = ""
            if cell.row_span > 1:
                span_attrs += f' rowspan="{cell.row_span}"'
            if cell.col_span > 1:
                span_attrs += f' colspan="{cell.col_span}"'
            inner = _text_frame_to_html(cell.text) if cell.text else ""
            h = emu_to_px(tbl.row_heights_emu[ri]) if ri < len(tbl.row_heights_emu) else 0
            cells_html.append(
                f'<td data-cell-id="{shape_id}_r{ri}c{ci}"{span_attrs} '
                f'style="{bg}height:{h:.2f}px;vertical-align:top;border:1px solid #ccc;padding:0">{inner}</td>'
            )
        rows_html.append(f'<tr>{"".join(cells_html)}</tr>')
    return (
        f'<table data-table-of="{shape_id}" '
        f'style="width:100%;height:100%;border-collapse:collapse;table-layout:fixed">'
        f"<colgroup>{col_defs}</colgroup>"
        f"{''.join(rows_html)}"
        f"</table>"
    )


# ---------------------------------------------------------------------------
# shape rendering
# ---------------------------------------------------------------------------


def _shape_wrapper_style(shape: BaseShape) -> str:
    x = emu_to_px(shape.x_emu)
    y = emu_to_px(shape.y_emu)
    w = emu_to_px(shape.w_emu)
    h = emu_to_px(shape.h_emu)
    parts = [
        "position:absolute",
        f"left:{x:.2f}px",
        f"top:{y:.2f}px",
        f"width:{w:.2f}px",
        f"height:{h:.2f}px",
        f"z-index:{shape.z}",
    ]
    if shape.rotation:
        parts.append(f"transform:rotate({shape.rotation}deg);transform-origin:center")
    return ";".join(parts) + ";"


def _geometry_to_svg(shape: BaseShape) -> str:
    """Render a shape's geometry as an inline <svg> element that fills its box."""
    g = shape.geometry
    if g is None or not g.svg_path:
        return ""
    vb_w = max(g.path_w, 1.0)
    vb_h = max(g.path_h, 1.0)
    grad_id = f"grad_{shape.id}"
    fill_val, grad_def = _fill_to_svg_attrs(shape.fill, grad_id)
    stroke_val, stroke_w, stroke_dash = _line_to_svg_attrs(shape.line)

    # For freeform custGeom we may only want stroke (no fill) if PPT said so.
    # Our `fill_mode` heuristic governs when to suppress fill.
    if g.fill_mode == "stroke":
        fill_val = "none"

    path_attrs = [f'd="{g.svg_path}"', f'fill="{fill_val}"']
    if stroke_val != "none":
        path_attrs.append(f'stroke="{stroke_val}"')
        path_attrs.append(f'stroke-width="{stroke_w * vb_w / 100:.3f}"'
                          if vb_w > 100 else f'stroke-width="{stroke_w:.3f}"')
        if stroke_dash:
            path_attrs.append(f'stroke-dasharray="{stroke_dash}"')
        path_attrs.append('stroke-linejoin="round"')
    # Flip via transform
    flips = []
    if g.flip_h:
        flips.append(f"translate({vb_w},0) scale(-1,1)")
    if g.flip_v:
        flips.append(f"translate(0,{vb_h}) scale(1,-1)")
    transform_attr = f' transform="{" ".join(flips)}"' if flips else ""

    defs = f"<defs>{grad_def}</defs>" if grad_def else ""
    return (
        f'<svg class="shape-geom" viewBox="0 0 {vb_w:.2f} {vb_h:.2f}" '
        f'preserveAspectRatio="none" '
        f'style="position:absolute;inset:0;width:100%;height:100%;overflow:visible;pointer-events:none">'
        f'{defs}<path {" ".join(path_attrs)}{transform_attr}/></svg>'
    )


def _shape_to_html(shape: BaseShape) -> str:
    if shape.kind == "group":
        # Children already have slide-absolute coords (applied in extractor),
        # so flatten and render them directly at the slide level.
        return "\n".join(_shape_to_html(c) for c in shape.children)

    # Decide whether to render via SVG geometry or the simpler "styled div" path.
    # Rules:
    #  - Pictures always use <img>
    #  - Tables always use <table>
    #  - Shapes with non-rect geometry (custGeom, or preset other than plain "rect")
    #    render as <svg><path/></svg> + a text overlay on top
    #  - Plain rectangles can still use the div approach (CSS background/border is
    #    pixel-perfect and lets the browser do text layout naturally)
    g = shape.geometry
    use_svg = (
        g is not None
        and shape.kind not in {"picture", "table"}
        and (g.preset is None or g.preset != "rect")
    )

    fill_css = ""
    line_css = ""
    if not use_svg and shape.kind not in {"picture"}:
        fill_css = _fill_to_css_background(shape.fill)
        line_css = _line_to_css(shape.line)
    overflow = "overflow:hidden;" if shape.kind == "picture" else "overflow:visible;"
    wrapper_style = _shape_wrapper_style(shape) + fill_css + line_css + overflow

    data_attrs = (
        f'data-shape-id="{shape.id}" '
        f'data-shape-kind="{shape.kind}" '
        f'data-shape-name="{_esc(shape.name)}"'
    )
    if shape.auto_shape_type:
        data_attrs += f' data-auto-shape="{_esc(shape.auto_shape_type)}"'
    if g is not None and g.preset:
        data_attrs += f' data-preset="{_esc(g.preset)}"'
    if shape.placeholder_type:
        data_attrs += f' data-placeholder="{_esc(shape.placeholder_type)}"'

    # body
    body_parts: list[str] = []

    if use_svg:
        body_parts.append(_geometry_to_svg(shape))

    if shape.kind == "picture" and shape.image_ref:
        # Prefer the SVG source when available (editable vector) over the PNG
        # fallback. Browsers display the <object> fallback if the SVG fails.
        src = shape.svg_ref or shape.image_ref
        body_parts.append(
            f'<img src="{_esc(src)}" alt="{_esc(shape.name)}" '
            f'style="width:100%;height:100%;object-fit:contain;display:block"/>'
        )
    elif shape.kind == "table" and shape.table is not None:
        body_parts.append(_table_to_html(shape.table, shape.id))
    elif shape.text is not None and any(
        r.text.strip() for p in shape.text.paragraphs for r in p.runs
    ):
        body_parts.append(_text_frame_to_html(shape.text))

    body = "".join(body_parts)
    return f'<div class="shape" {data_attrs} style="{wrapper_style}">{body}</div>'


# ---------------------------------------------------------------------------
# slide rendering
# ---------------------------------------------------------------------------


SLIDE_HTML_TEMPLATE = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>{title} — slide {slide_no}</title>
<link rel="stylesheet" href="styles.css">
</head>
<body class="slide-view" data-mode="{default_mode}" style="--slide-bg:{slide_bg_color};">
<header class="topbar">
  <a href="index.html" class="back">← all slides</a>
  <span class="slide-label">Slide {slide_no} of {slide_total}</span>
  <div class="mode-switch" role="tablist" aria-label="View mode">
    <button data-mode="edit" type="button" title="Rendered HTML — click any text to edit">Edit</button>
    <button data-mode="structure" type="button" title="Rendered HTML + shape outlines">Structure</button>
    <button data-mode="fidelity" type="button" title="Original PNG rendering (read-only, for comparison)">Fidelity</button>
  </div>
  <nav class="pager">
    {prev_link}
    {next_link}
  </nav>
</header>
<main class="slide-scale">
<div class="slide" data-slide-id="{slide_id}" data-slide-index="{slide_index}"
     style="width:{slide_w_px:.2f}px;height:{slide_h_px:.2f}px;{bg_css}">
  {fidelity_img}
  <div class="shape-layer" aria-hidden="true">
{shapes_html}
  </div>
  <div class="text-layer">
{spans_html}
  </div>
</div>
</main>
<footer class="notes" {notes_hidden}>
<h3>Speaker notes</h3>
<pre>{notes}</pre>
</footer>
<script src="viewer.js"></script>
</body>
</html>
"""


def _spans_to_html(slide: Slide) -> str:
    """Render the PDF-measured text spans as PDF-positioned editable spans.

    Each span becomes a `<span class="pdf-span">` anchored by absolute px
    coordinates. In View mode it is fully transparent (PNG shows through).
    In Edit mode it stays transparent but catches hover/click; on click it
    gains `.editing`, becomes opaque with the slide background color masking
    the PNG region, reveals its text in the measured font/size/color, and
    receives contenteditable focus so the user can type.
    """
    if not slide.pdf_spans:
        return ""
    parts: list[str] = []
    for i, s in enumerate(slide.pdf_spans):
        # Generous padding around the measured bbox. The HTML span must fully
        # mask the PNG text underneath when editing — browser font metrics
        # differ slightly from the PDF rasterizer, so we grow the box by a
        # few px on each side to guarantee full coverage.
        pad_x = 3.0
        pad_y = 2.0
        x = s.x_px - pad_x
        y = s.y_px - pad_y
        w = s.w_px + pad_x * 2
        h = s.h_px + pad_y * 2
        # The PDF bbox runs from ascender to descender. We use inline-block +
        # line-height:<box-height> to center the text vertically the same way
        # a PDF rasterizer does, without flex (which can shift first-glyph
        # side-bearings in some browsers).
        style_parts = [
            "position:absolute",
            f"left:{x:.2f}px",
            f"top:{y:.2f}px",
            f"width:{w:.2f}px",
            f"height:{h:.2f}px",
            f'font-family:"{_css_escape(s.font_family)}",{FONT_STACK_FALLBACK}',
            f"font-size:{s.size_pt:.2f}pt",
            f"font-weight:{s.font_weight}",
            f"font-style:{s.font_style}",
            f"color:{s.color_hex}",
            "white-space:pre",
            f"line-height:{h:.2f}px",
            "text-align:left",
            "padding:0",
            "margin:0",
            "box-sizing:border-box",
        ]
        style = ";".join(style_parts)
        data = f'data-span-idx="{i}"'
        if s.shape_id:
            data += f' data-shape-id="{_esc(s.shape_id)}"'
        if s.run_id:
            data += f' data-run-id="{_esc(s.run_id)}"'
        if s.para_id:
            data += f' data-para-id="{_esc(s.para_id)}"'
        aria = f'role="textbox" aria-label="{_esc(s.text)}" tabindex="0"'
        parts.append(
            f'<span class="pdf-span" {data} {aria} style="{style}">{_esc(s.text)}</span>'
        )
    return "\n".join(parts)


def _slide_bg_color(slide: Slide) -> str:
    """Best-effort single color for masking PNG regions during in-place edit."""
    f = slide.background.fill
    if isinstance(f, SolidFill):
        col = _as_color(f.color)
        if col is not None and (col.rgb or col.theme):
            return col.css("#ffffff")
    if isinstance(f, GradientFill) and f.stops:
        col = _as_color(f.stops[0].color)
        if col is not None and (col.rgb or col.theme):
            return col.css("#ffffff")
    return "#ffffff"


def _slide_to_html(deck: Deck, slide: Slide, total: int, has_fidelity_png: bool) -> str:
    shapes_html = "\n".join(_shape_to_html(s) for s in slide.shapes)
    spans_html = _spans_to_html(slide)
    bg_css = _fill_to_css_background(slide.background.fill) or "background:#fff;"
    slide_bg_color = _slide_bg_color(slide)
    prev_link = (
        f'<a href="slide_{slide.index:02d}.html">‹ prev</a>' if slide.index > 0 else "<span></span>"
    )
    next_link = (
        f'<a href="slide_{slide.index+2:02d}.html">next ›</a>'
        if slide.index + 1 < total
        else "<span></span>"
    )
    # Default is Edit — HTML is the canonical visual. Fidelity mode is
    # available when a PNG exists so users can A/B check against LibreOffice.
    fidelity_img = ""
    default_mode = "edit"
    if has_fidelity_png:
        fidelity_img = (
            f'<img class="fidelity-bg" src="renders/slide_{slide.index + 1:02d}.png" '
            f'alt="" draggable="false" '
            f'style="position:absolute;inset:0;width:100%;height:100%;object-fit:fill;user-select:none;pointer-events:none">'
        )
    return SLIDE_HTML_TEMPLATE.format(
        title=_esc(deck.title),
        slide_no=slide.index + 1,
        slide_total=total,
        slide_id=slide.id,
        slide_index=slide.index,
        slide_w_px=emu_to_px(slide.w_emu),
        slide_h_px=emu_to_px(slide.h_emu),
        bg_css=bg_css,
        slide_bg_color=slide_bg_color,
        shapes_html=shapes_html,
        spans_html=spans_html,
        fidelity_img=fidelity_img,
        default_mode=default_mode,
        prev_link=prev_link,
        next_link=next_link,
        notes=_esc(slide.notes or ""),
        notes_hidden="" if slide.notes else 'style="display:none"',
    )


# ---------------------------------------------------------------------------
# index
# ---------------------------------------------------------------------------


INDEX_HTML_TEMPLATE = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>{title}</title>
<link rel="stylesheet" href="styles.css">
</head>
<body class="portal-view">
<header class="portal-topbar">
  <div class="portal-title">
    <h1>{title}</h1>
    <span class="meta">{count} slides · {slide_w}×{slide_h}</span>
  </div>
  <div class="mode-switch" role="tablist">
    <button data-mode="edit" type="button" title="Rendered HTML — click text to edit">Edit</button>
    <button data-mode="structure" type="button" title="Rendered HTML + shape outlines">Structure</button>
    <button data-mode="fidelity" type="button" title="Original PNG — read-only fidelity check">Fidelity</button>
  </div>
  <div class="portal-actions">
    <span id="save-badge" class="save-badge" aria-live="polite">local</span>
    <a id="download-pptx" class="download-link" href="#" download>Download .pptx</a>
  </div>
</header>
<div class="portal-body">
  <aside class="portal-sidebar" aria-label="Slide list">
    <ol class="slide-list">
{thumb_items}
    </ol>
  </aside>
  <main class="portal-main">
    <div class="portal-stage" id="stage">
      <iframe id="slide-frame" src="slide_01.html?embed=1"
              title="slide preview" allow="clipboard-write"></iframe>
    </div>
    <div class="portal-footer">
      <button id="prev-btn" type="button" aria-label="Previous slide">‹ Prev</button>
      <span class="slide-indicator"><span id="cur-n">1</span> / {count}</span>
      <button id="next-btn" type="button" aria-label="Next slide">Next ›</button>
    </div>
  </main>
</div>
<script src="portal.js"></script>
</body>
</html>
"""

THUMB_ITEM_IFRAME = """
<li class="thumb-item" data-n="{n}">
  <button type="button" data-n="{n}" aria-label="Go to slide {n}">
    <div class="t-frame" style="--scale:{scale:.4f};--sw:{sw:.0f}px;--sh:{sh:.0f}px">
      <iframe src="slide_{n:02d}.html?thumb=1" loading="lazy" tabindex="-1" aria-hidden="true"
              style="width:{sw:.0f}px;height:{sh:.0f}px;transform:scale({scale:.4f})"></iframe>
    </div>
    <span class="t-label">{n}</span>
  </button>
</li>
"""

THUMB_ITEM_PNG = """
<li class="thumb-item" data-n="{n}">
  <button type="button" data-n="{n}" aria-label="Go to slide {n}">
    <div class="t-frame" style="aspect-ratio:{sw:.0f}/{sh:.0f}">
      <img loading="lazy" src="renders/slide_{n:02d}.png" alt="Slide {n}">
    </div>
    <span class="t-label">{n}</span>
  </button>
</li>
"""


def _index_to_html(deck: Deck, has_fidelity: bool) -> str:
    sw = emu_to_px(deck.w_emu)
    sh = emu_to_px(deck.h_emu)
    THUMB_W = 180.0
    scale = THUMB_W / sw if sw else 0.15
    template = THUMB_ITEM_PNG if has_fidelity else THUMB_ITEM_IFRAME
    thumb_items = "".join(
        template.format(n=i + 1, sw=sw, sh=sh, scale=scale)
        for i in range(deck.slide_count)
    )
    return INDEX_HTML_TEMPLATE.format(
        title=_esc(deck.title),
        count=deck.slide_count,
        slide_w=int(sw),
        slide_h=int(sh),
        thumb_items=thumb_items,
    )


# ---------------------------------------------------------------------------
# styles
# ---------------------------------------------------------------------------


VIEWER_JS = """(() => {
  const body = document.body;
  const params = new URLSearchParams(location.search);
  const embedded = params.has('embed');
  if (embedded) body.classList.add('embedded');

  const buttons = document.querySelectorAll('.mode-switch button');
  const setMode = (mode) => {
    body.dataset.mode = mode;
    buttons.forEach((b) => b.classList.toggle('active', b.dataset.mode === mode));
    if (mode !== 'edit') exitEdit();
  };
  buttons.forEach((b) => b.addEventListener('click', () => setMode(b.dataset.mode)));
  setMode(body.dataset.mode || 'edit');

  window.addEventListener('message', (e) => {
    if (e.data && e.data.type === 'set-mode' && typeof e.data.mode === 'string') {
      setMode(e.data.mode);
    }
  });

  const fitSlide = () => {
    if (!embedded) return;
    const slide = document.querySelector('.slide');
    if (!slide) return;
    const sw = parseFloat(slide.style.width);
    const sh = parseFloat(slide.style.height);
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const scale = Math.min(vw / sw, vh / sh);
    slide.style.transform = `translate(-50%, -50%) scale(${scale})`;
    slide.style.position = 'absolute';
    slide.style.left = '50%';
    slide.style.top = '50%';
    slide.style.margin = '0';
  };
  fitSlide();
  window.addEventListener('resize', fitSlide);

  // ---------- Click-to-edit PDF text spans ----------
  let editingEl = null;

  const notifyParent = (type, payload) => {
    if (window.parent !== window) {
      try { window.parent.postMessage({ type, ...payload }, '*'); } catch (_) {}
    }
  };

  const closestShapeId = (el) => {
    const p = el.closest('[data-shape-id]');
    return p ? p.dataset.shapeId : el.dataset.shapeId;
  };
  const closestParaId = (el) => {
    const p = el.closest('[data-para-id]');
    return p ? p.dataset.paraId : el.dataset.paraId;
  };

  const exitEdit = () => {
    if (!editingEl) return;
    editingEl.classList.remove('editing');
    editingEl.removeAttribute('contenteditable');
    const newText = editingEl.textContent;
    const payload = {
      spanIdx: editingEl.dataset.spanIdx,
      shapeId: closestShapeId(editingEl),
      runId: editingEl.dataset.runId,
      paraId: closestParaId(editingEl),
      text: newText,
    };
    console.log('[edit committed]', payload);
    notifyParent('text-edited', { edit: payload });
    editingEl = null;
  };

  const enterEdit = (el) => {
    exitEdit();
    editingEl = el;
    el.classList.add('editing');
    el.setAttribute('contenteditable', 'plaintext-only');
    el.focus();
    // place caret at end
    const r = document.createRange();
    r.selectNodeContents(el);
    r.collapse(false);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(r);
    notifyParent('text-selected', {
      edit: {
        spanIdx: el.dataset.spanIdx,
        shapeId: closestShapeId(el),
        runId: el.dataset.runId,
        paraId: closestParaId(el),
        text: el.textContent,
      },
    });
  };

  const wireEditable = (el) => {
    el.addEventListener('mousedown', (e) => {
      if (body.dataset.mode !== 'edit') return;
      e.stopPropagation();
      enterEdit(el);
    });
    el.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        exitEdit();
        el.blur();
      } else if (e.key === 'Enter' && !e.shiftKey) {
        e.preventDefault();
        exitEdit();
        el.blur();
      }
    });
    el.addEventListener('blur', () => {
      if (editingEl === el) exitEdit();
    });
  };
  document.querySelectorAll('.pdf-span').forEach(wireEditable);
  document.querySelectorAll('.shape-layer [data-run-id]').forEach(wireEditable);

  document.addEventListener('mousedown', (e) => {
    if (editingEl && !editingEl.contains(e.target)) exitEdit();
  });

  // ---------- Shape-level selection (AI structure hook) ----------
  document.querySelectorAll('.shape-layer .shape').forEach((sh) => {
    sh.addEventListener('click', (e) => {
      if (body.dataset.mode !== 'structure') return;
      e.stopPropagation();
      document.querySelectorAll('.shape.selected').forEach((x) => x.classList.remove('selected'));
      sh.classList.add('selected');
      const payload = {
        id: sh.dataset.shapeId,
        kind: sh.dataset.shapeKind,
        name: sh.dataset.shapeName,
        auto_shape: sh.dataset.autoShape,
      };
      console.log('[shape selected]', payload);
      notifyParent('shape-selected', { shape: payload });
    });
  });
})();
"""

PORTAL_JS = """(() => {
  const frame = document.getElementById('slide-frame');
  const thumbs = document.querySelectorAll('.thumb-item');
  const prevBtn = document.getElementById('prev-btn');
  const nextBtn = document.getElementById('next-btn');
  const curN = document.getElementById('cur-n');
  const modeButtons = document.querySelectorAll('.mode-switch button');
  const total = thumbs.length;
  let current = 1;
  let currentMode = 'edit';

  const slidePath = (n) => `slide_${String(n).padStart(2, '0')}.html?embed=1`;

  const goTo = (n) => {
    n = Math.max(1, Math.min(total, n));
    current = n;
    frame.src = slidePath(n);
    curN.textContent = n;
    thumbs.forEach((t) => t.classList.toggle('active', Number(t.dataset.n) === n));
    const active = document.querySelector('.thumb-item.active');
    if (active) active.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    prevBtn.disabled = n <= 1;
    nextBtn.disabled = n >= total;
    history.replaceState(null, '', `#${n}`);
  };

  const setMode = (mode) => {
    currentMode = mode;
    modeButtons.forEach((b) => b.classList.toggle('active', b.dataset.mode === mode));
    try {
      frame.contentWindow.postMessage({ type: 'set-mode', mode }, '*');
    } catch (e) {}
  };

  thumbs.forEach((t) => {
    t.querySelector('button').addEventListener('click', () => goTo(Number(t.dataset.n)));
  });
  prevBtn.addEventListener('click', () => goTo(current - 1));
  nextBtn.addEventListener('click', () => goTo(current + 1));
  modeButtons.forEach((b) => b.addEventListener('click', () => setMode(b.dataset.mode)));

  document.addEventListener('keydown', (e) => {
    if (e.target.isContentEditable || ['INPUT', 'TEXTAREA'].includes(e.target.tagName)) return;
    if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === 'j') goTo(current + 1);
    else if (e.key === 'ArrowLeft' || e.key === 'PageUp' || e.key === 'k') goTo(current - 1);
    else if (e.key === 'Home') goTo(1);
    else if (e.key === 'End') goTo(total);
  });

  // Re-apply mode once the new slide iframe finishes loading
  frame.addEventListener('load', () => setMode(currentMode));

  window.addEventListener('message', (e) => {
    if (!e.data) return;
    if (e.data.type === 'shape-selected') {
      console.log('[portal] shape selected:', e.data.shape);
    } else if (e.data.type === 'text-selected') {
      console.log('[portal] text selected:', e.data.edit);
    } else if (e.data.type === 'text-edited') {
      console.log('[portal] text edited:', e.data.edit);
      // Relay to the edit server so the .pptx stays in sync. Silent on failure
      // (e.g. opening index.html directly without running edit_server).
      try {
        fetch('/api/edit', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            runId: e.data.edit.runId,
            text: e.data.edit.text,
          }),
        }).then(r => r.json()).then(j => {
          console.log('[portal] edit saved:', j);
          const badge = document.getElementById('save-badge');
          if (badge) {
            badge.textContent = 'saved · ' + new Date().toLocaleTimeString();
            badge.classList.add('flash');
            setTimeout(() => badge.classList.remove('flash'), 1200);
          }
        }).catch(err => console.warn('[portal] edit server unreachable:', err));
      } catch (err) { /* nothing */ }
    }
  });

  // Wire up the download-pptx link. When the edit server is running, grab
  // the edited-pptx basename from /api/status so the link always points at
  // the latest saved version. Falls back to the built-in edited.pptx guess
  // so offline use still works if the file happens to exist.
  const dlLink = document.getElementById('download-pptx');
  if (dlLink) {
    fetch('/api/status').then(r => r.json()).then(s => {
      const base = s.edited_pptx.split('/').pop();
      dlLink.href = './' + base;
      dlLink.style.display = 'inline-block';
    }).catch(() => {
      dlLink.style.display = 'none';
    });
  }

  const initialN = Number(location.hash.replace('#', '')) || 1;
  goTo(initialN);
})();
"""


STYLES_CSS = """/* ========================================================================
   Core architecture (HTML-first):
     - .shape-layer renders the real fills, borders, SVG geometry, and images.
       These are the visible blocks/shapes on the slide.
     - .text-layer renders PDF-measured text spans in their true font/size/color,
       pixel-aligned to PPT's layout. Click any span in Edit mode to edit it.
     - .fidelity-bg is the LibreOffice PNG. Hidden by default; shown in
       Fidelity mode as a read-only reference to compare against the HTML.
     - Text that's attached to a shape (via python-pptx) is suppressed on the
       shape itself — the text-layer is the canonical text renderer.
   ======================================================================== */

html, body { margin:0; padding:0; background:#f0f0f3; font-family:-apple-system, BlinkMacSystemFont, "Segoe UI", Helvetica, Arial, sans-serif; color:#222; }
.topbar { display:flex; align-items:center; gap:16px; padding:10px 16px; background:#fff; border-bottom:1px solid #e5e5ea; position:sticky; top:0; z-index:1000; }
.topbar .back, .pager a { text-decoration:none; color:#2563eb; font-size:14px; }
.topbar .pager { margin-left:auto; display:flex; gap:12px; }
.slide-label { color:#666; font-size:13px; }
.mode-switch { display:flex; background:#f3f4f6; border-radius:6px; padding:2px; gap:2px; }
.mode-switch button { border:0; background:transparent; padding:4px 10px; border-radius:4px; font-size:12px; color:#555; cursor:pointer; }
.mode-switch button.active { background:#fff; color:#111; box-shadow:0 1px 2px rgba(0,0,0,0.08); }

.slide-scale { padding:24px; display:flex; justify-content:center; }
.slide { position:relative; background:#fff; box-shadow:0 4px 24px rgba(0,0,0,0.12); overflow:hidden; transform-origin: top left; }

/* Fidelity PNG — hidden except in Fidelity mode. */
.fidelity-bg { user-select:none; display:none; }

/* Shape layer = the canonical visual. Fills/borders/SVG/images/text visible. */
.shape-layer { position:absolute; inset:0; pointer-events:none; }
.shape-layer .shape { pointer-events:none; box-sizing:border-box; }
.shape-layer .shape .tf { pointer-events:none; }
/* Run spans become individually-editable hotspots in Edit mode. */
.shape-layer [data-run-id] {
  pointer-events:none;
  border:1px solid transparent;
  border-radius:2px;
  transition: background-color .05s ease, border-color .1s ease;
  outline:none;
}

/* Text layer = optional pixel-precise PDF spans (populated when available). */
.text-layer { position:absolute; inset:0; pointer-events:none; }
.pdf-span {
  pointer-events:none;
  background:transparent;
  border:1px solid transparent;
  box-sizing:border-box;
  border-radius:2px;
  cursor:text;
  outline:none;
  overflow:visible;
  transition: background-color .05s ease, border-color .1s ease;
}

/* ---- Edit mode (default): HTML visible; click a text run to edit. ---- */
body[data-mode="edit"] .pdf-span { pointer-events:auto; }
body[data-mode="edit"] .pdf-span:hover {
  background:rgba(37, 99, 235, 0.08);
  border-color:rgba(37, 99, 235, 0.3);
}
body[data-mode="edit"] .pdf-span.editing {
  background:var(--slide-bg, #ffffff);
  border-color:#2563eb;
  box-shadow:0 0 0 2px rgba(37, 99, 235, 0.25), 0 2px 6px rgba(0,0,0,0.08);
  z-index:100;
}
body[data-mode="edit"] .shape-layer [data-run-id] { pointer-events:auto; cursor:text; }
body[data-mode="edit"] .shape-layer [data-run-id]:hover {
  background:rgba(37, 99, 235, 0.08);
  border-color:rgba(37, 99, 235, 0.3);
}
body[data-mode="edit"] .shape-layer [data-run-id].editing {
  background:var(--slide-bg, #ffffff);
  border-color:#2563eb;
  box-shadow:0 0 0 2px rgba(37, 99, 235, 0.25), 0 2px 6px rgba(0,0,0,0.08);
  z-index:100;
  position:relative;
}

/* ---- Structure mode: HTML visible + shape outlines for AI debugging. ---- */
body[data-mode="structure"] .shape-layer { pointer-events:auto; }
body[data-mode="structure"] .shape-layer .shape { pointer-events:auto; outline:1px dashed rgba(37, 99, 235, 0.4); }
body[data-mode="structure"] .shape-layer .shape:hover { outline:2px solid rgba(37, 99, 235, 0.9); cursor:pointer; }
body[data-mode="structure"] .shape-layer .shape.selected { outline:2px solid #2563eb; box-shadow:inset 0 0 0 9999px rgba(37, 99, 235, 0.08); }

/* ---- Fidelity mode: read-only PNG reference; hide HTML layers. ---- */
body[data-mode="fidelity"] .fidelity-bg { display:block; }
body[data-mode="fidelity"] .shape-layer,
body[data-mode="fidelity"] .text-layer { display:none; }

/* notes */
.notes { max-width:900px; margin:0 auto; padding:16px 24px; color:#555; }
.notes h3 { font-size:13px; text-transform:uppercase; letter-spacing:0.08em; margin:0 0 8px; color:#888; }
.notes pre { white-space:pre-wrap; font-family:inherit; margin:0; font-size:14px; line-height:1.5; }

/* portal: side-by-side layout like PowerPoint normal view */
.portal-view { height:100vh; overflow:hidden; display:flex; flex-direction:column; }
.portal-topbar { display:flex; align-items:center; gap:16px; padding:10px 16px; background:#fff; border-bottom:1px solid #e5e5ea; flex-shrink:0; }
.portal-title { display:flex; flex-direction:column; gap:2px; min-width:0; flex:1; }
.portal-title h1 { margin:0; font-size:15px; font-weight:600; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.portal-title .meta { color:#777; font-size:12px; }
.portal-actions { display:flex; align-items:center; gap:10px; }
.save-badge {
  font-size:11px; color:#6b7280; padding:4px 8px; border-radius:999px;
  background:#f3f4f6; border:1px solid #e5e7eb; transition: background .2s, color .2s;
  font-variant-numeric: tabular-nums;
}
.save-badge.flash { background:#d1fae5; color:#065f46; border-color:#6ee7b7; }
.download-link {
  font-size:12px; color:#fff; background:#2563eb; padding:6px 12px;
  border-radius:6px; text-decoration:none; font-weight:500;
  transition: background .12s;
}
.download-link:hover { background:#1d4ed8; }
.portal-body { display:flex; flex:1; min-height:0; }

.portal-sidebar { width:220px; background:#fafafa; border-right:1px solid #e5e5ea; overflow-y:auto; flex-shrink:0; }
.slide-list { list-style:none; margin:0; padding:8px; display:flex; flex-direction:column; gap:6px; }
.thumb-item button {
  display:flex; align-items:center; gap:10px; width:100%;
  padding:6px 8px; border:1px solid transparent; background:#fff;
  border-radius:6px; cursor:pointer; text-align:left;
  box-shadow:0 1px 2px rgba(0,0,0,0.04);
  transition:border-color .12s ease, transform .12s ease;
}
.thumb-item button:hover { border-color:#d1d5db; }
.thumb-item.active button { border-color:#2563eb; box-shadow:0 0 0 2px rgba(37,99,235,0.15); }
.thumb-item .t-frame { position:relative; flex-shrink:0; width:140px; background:#fff; border:1px solid #e5e5ea; overflow:hidden; border-radius:3px; }
.thumb-item .t-frame iframe { position:absolute; top:0; left:0; border:0; transform-origin:top left; pointer-events:none; }
.thumb-item .t-frame img { display:block; width:100%; height:100%; object-fit:cover; }
.thumb-item .t-label { color:#6b7280; font-size:11px; font-variant-numeric:tabular-nums; min-width:20px; }

.portal-main { flex:1; display:flex; flex-direction:column; min-width:0; background:#f0f0f3; }
.portal-stage { flex:1; display:flex; align-items:center; justify-content:center; padding:16px; overflow:hidden; }
.portal-stage iframe { width:100%; height:100%; border:0; background:transparent; box-shadow:0 4px 24px rgba(0,0,0,0.14); border-radius:4px; }
.portal-footer { display:flex; align-items:center; justify-content:center; gap:16px; padding:10px; background:#fff; border-top:1px solid #e5e5ea; flex-shrink:0; }
.portal-footer button { border:1px solid #d1d5db; background:#fff; padding:6px 14px; border-radius:6px; cursor:pointer; color:#374151; font-size:13px; }
.portal-footer button:hover { background:#f3f4f6; }
.portal-footer button:disabled { opacity:0.4; cursor:not-allowed; }
.slide-indicator { color:#6b7280; font-size:13px; font-variant-numeric:tabular-nums; }

/* When slide page is embedded (?embed=1), hide its own topbar and notes */
body.embedded .topbar, body.embedded .notes { display:none !important; }
body.embedded { background:transparent; }
body.embedded .slide-scale { padding:0; height:100vh; align-items:center; }
body.embedded .slide { transform-origin:center; }
"""


# ---------------------------------------------------------------------------
# entry
# ---------------------------------------------------------------------------


def render_deck(deck: Deck, out_dir: str | Path, has_fidelity: bool = False) -> None:
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    (out / "styles.css").write_text(STYLES_CSS, encoding="utf-8")
    (out / "viewer.js").write_text(VIEWER_JS, encoding="utf-8")
    (out / "portal.js").write_text(PORTAL_JS, encoding="utf-8")
    (out / "model.json").write_text(
        json.dumps(to_jsonable(deck), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    for slide in deck.slides:
        path = out / f"slide_{slide.index + 1:02d}.html"
        path.write_text(
            _slide_to_html(deck, slide, deck.slide_count, has_fidelity),
            encoding="utf-8",
        )
    (out / "index.html").write_text(_index_to_html(deck, has_fidelity), encoding="utf-8")
