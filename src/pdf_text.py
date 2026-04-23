"""
PDF → per-span text layout extraction.

We convert the deck to PDF with LibreOffice, which is the same source used for
the fidelity PNG. PyMuPDF then hands us every rendered text span with:
  - its exact bbox in PDF points,
  - the resolved font name (after substitution),
  - the resolved font size in points,
  - the color.

These positions align pixel-perfectly with the PNG background, so any HTML
element placed at the same coordinates sits *exactly* on top of its
rendered-text counterpart. That lets us keep the PNG as the fidelity truth
while layering click-to-edit affordances on top.

PDF points → CSS pixels at 96 DPI: 1 pt = 96/72 px = 4/3 px.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import fitz  # PyMuPDF


PT_TO_PX = 96.0 / 72.0


# Rough PostScript → CSS family map. Extend as new fonts appear.
_FONT_FAMILY_MAP = {
    "ArialMT": ("Arial", "400", "normal"),
    "Arial": ("Arial", "400", "normal"),
    "Arial-BoldMT": ("Arial", "700", "normal"),
    "Arial-Bold": ("Arial", "700", "normal"),
    "Arial-ItalicMT": ("Arial", "400", "italic"),
    "Arial-BoldItalicMT": ("Arial", "700", "italic"),
    "Helvetica": ("Helvetica", "400", "normal"),
    "Helvetica-Bold": ("Helvetica", "700", "normal"),
    "TimesNewRomanPSMT": ("Times New Roman", "400", "normal"),
    "TimesNewRomanPS-BoldMT": ("Times New Roman", "700", "normal"),
    "Georgia": ("Georgia", "400", "normal"),
    "Georgia-Bold": ("Georgia", "700", "normal"),
    "Georgia-Italic": ("Georgia", "400", "italic"),
    "Georgia-BoldItalic": ("Georgia", "700", "italic"),
    "Calibri": ("Calibri", "400", "normal"),
    "Calibri-Bold": ("Calibri", "700", "normal"),
}


def pdf_font_to_css(psname: str) -> tuple[str, str, str]:
    """Return (font_family, weight, style) for a PDF PostScript font name."""
    if psname in _FONT_FAMILY_MAP:
        return _FONT_FAMILY_MAP[psname]
    # Fallback: strip common suffixes
    name = psname
    weight = "400"
    style = "normal"
    lower = name.lower()
    if "bold" in lower:
        weight = "700"
    if "italic" in lower or "oblique" in lower:
        style = "italic"
    # Clean name
    for suffix in ("-BoldItalicMT", "-BoldItalic", "-BoldMT", "-Bold",
                   "-ItalicMT", "-Italic", "MT", "PS"):
        if name.endswith(suffix):
            name = name[: -len(suffix)]
            break
    # Split subset prefix like "ABCDEF+ArialMT"
    if "+" in name:
        name = name.split("+", 1)[1]
    return (name or "sans-serif", weight, style)


def _rgb_int_to_hex(c: int) -> str:
    return f"#{c & 0xFFFFFF:06x}"


@dataclass
class PdfSpan:
    """A single text span as laid out in the rendered PDF."""

    page: int
    text: str
    x_px: float
    y_px: float
    w_px: float
    h_px: float
    font_ps: str  # raw PDF font name
    font_family: str  # CSS family
    font_weight: str
    font_style: str
    size_pt: float
    color_hex: str

    # Linkage back to the PPT model. Filled in during a later matching pass.
    shape_id: str | None = None
    run_id: str | None = None
    para_id: str | None = None


@dataclass
class PageSpans:
    page_index: int
    page_w_px: float
    page_h_px: float
    spans: list[PdfSpan] = field(default_factory=list)


def extract_pdf_spans(pdf_path: str | Path) -> list[PageSpans]:
    """Return per-page list of rendered text spans for the given PDF."""
    doc = fitz.open(str(pdf_path))
    out: list[PageSpans] = []
    for pidx, page in enumerate(doc):
        rect = page.rect  # in PDF points
        page_w_px = rect.width * PT_TO_PX
        page_h_px = rect.height * PT_TO_PX
        spans: list[PdfSpan] = []
        data = page.get_text("dict")
        for block in data.get("blocks", []):
            if block.get("type", 0) != 0:  # 0 = text block, 1 = image
                continue
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    text = span.get("text", "")
                    if not text:
                        continue
                    bbox = span.get("bbox", (0, 0, 0, 0))
                    x0, y0, x1, y1 = bbox
                    font_ps = span.get("font", "")
                    family, weight, style = pdf_font_to_css(font_ps)
                    spans.append(
                        PdfSpan(
                            page=pidx,
                            text=text,
                            x_px=x0 * PT_TO_PX,
                            y_px=y0 * PT_TO_PX,
                            w_px=(x1 - x0) * PT_TO_PX,
                            h_px=(y1 - y0) * PT_TO_PX,
                            font_ps=font_ps,
                            font_family=family,
                            font_weight=weight,
                            font_style=style,
                            size_pt=float(span.get("size", 12.0)),
                            color_hex=_rgb_int_to_hex(int(span.get("color", 0))),
                        )
                    )
        out.append(PageSpans(
            page_index=pidx,
            page_w_px=page_w_px,
            page_h_px=page_h_px,
            spans=spans,
        ))
    doc.close()
    return out


# ---------------------------------------------------------------------------
# Match PDF spans back to PPT model runs
# ---------------------------------------------------------------------------


def _bbox_contains(outer: tuple[float, float, float, float],
                   inner_cx: float, inner_cy: float) -> bool:
    ox, oy, ow, oh = outer
    return ox <= inner_cx <= ox + ow and oy <= inner_cy <= oy + oh


def attach_model_ids(pages: list[PageSpans], deck) -> None:
    """Mutates `pages[*].spans`: sets shape_id/run_id/para_id when a PDF span
    can be matched to a PPT text run by (a) substring match and (b) the span's
    center falling inside the shape's bbox.

    This is best-effort; unmatched spans remain editable as standalone text but
    without a run_id linkage. That's fine for MVP: the PPT model is the source
    for authoring, and we can improve matching later.
    """
    from .schema import emu_to_px  # local import to avoid cycles

    def flatten_text_shapes(shape_list):
        """Yield (shape, para, run) tuples for every text run, with slide-absolute px bounds."""
        for sh in shape_list:
            if sh.kind == "group":
                yield from flatten_text_shapes(sh.children)
                continue
            if sh.text is None:
                continue
            bx = emu_to_px(sh.x_emu)
            by = emu_to_px(sh.y_emu)
            bw = emu_to_px(sh.w_emu)
            bh = emu_to_px(sh.h_emu)
            for p in sh.text.paragraphs:
                for r in p.runs:
                    if r.text.strip():
                        yield (sh, p, r, (bx, by, bw, bh))

    for slide, page in zip(deck.slides, pages):
        runs = list(flatten_text_shapes(slide.shapes))
        if not runs:
            continue
        for span in page.spans:
            cx = span.x_px + span.w_px / 2
            cy = span.y_px + span.h_px / 2
            span_text = span.text.strip()
            best: tuple[int, object] | None = None
            for (sh, p, r, bounds) in runs:
                if not _bbox_contains(bounds, cx, cy):
                    continue
                # prefer runs whose text equals or contains the span text
                run_text = r.text.strip()
                if not run_text:
                    continue
                if span_text == run_text:
                    best = (3, (sh, p, r)); break
                if span_text in run_text or run_text in span_text:
                    score = 2 if len(run_text) > 0 else 1
                    if best is None or best[0] < score:
                        best = (score, (sh, p, r))
                else:
                    if best is None:
                        best = (1, (sh, p, r))
            if best is not None:
                sh, p, r = best[1]
                span.shape_id = sh.id
                span.para_id = p.id
                span.run_id = r.id
