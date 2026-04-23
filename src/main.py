"""CLI: python -m src.main path/to/deck.pptx [--out out/<name>] [--no-fidelity]"""

from __future__ import annotations

import argparse
import re
import sys
import time
from pathlib import Path

from .extract import extract_deck
from .render_html import render_deck
from .schema import PdfTextSpan


def _slugify(name: str) -> str:
    s = re.sub(r"[^\w\-\u4e00-\u9fff]+", "_", name, flags=re.UNICODE)
    s = s.strip("_")
    return s[:80] or "deck"


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Convert a PPTX into structured JSON + editable HTML.")
    ap.add_argument("pptx", help="Path to the .pptx file")
    ap.add_argument("--out", help="Output directory (default: out/<slug>)")
    ap.add_argument(
        "--no-fidelity",
        action="store_true",
        help="Skip LibreOffice rendering of high-fidelity PNG backgrounds",
    )
    ap.add_argument("--dpi", type=int, default=150, help="DPI for fidelity PNGs (default: 150)")
    ap.add_argument("--force-fidelity", action="store_true", help="Regenerate fidelity PNGs even if they exist")
    args = ap.parse_args(argv)

    pptx = Path(args.pptx).expanduser().resolve()
    if not pptx.exists():
        print(f"error: not found: {pptx}", file=sys.stderr)
        return 2

    out_dir = Path(args.out) if args.out else Path("out") / _slugify(pptx.stem)
    out_dir.mkdir(parents=True, exist_ok=True)

    t0 = time.time()
    print(f"→ extracting: {pptx.name}")
    deck = extract_deck(pptx, out_dir)
    print(f"  · {deck.slide_count} slides · {deck.w_emu/914400:.2f}in × {deck.h_emu/914400:.2f}in ({time.time()-t0:.1f}s)")

    # Chart data (native MS Office charts). For decks without any, this is a no-op.
    try:
        from .charts import attach_charts_to_deck
        n_bound = attach_charts_to_deck(pptx, deck)
        if n_bound:
            print(f"  · {n_bound} chart objects extracted")
    except Exception as e:
        print(f"  ! chart extraction skipped: {e}")

    from .render_fidelity import render_fidelity_pngs, find_existing_pdf

    has_fidelity = False
    pdf_path = None
    existing_pngs = sorted((out_dir / "renders").glob("slide_*.png")) if (out_dir / "renders").exists() else []
    existing_pdf = find_existing_pdf(out_dir)
    if len(existing_pngs) == deck.slide_count and existing_pdf is not None and not args.force_fidelity:
        print(f"  · reusing {len(existing_pngs)} existing fidelity PNGs + PDF (use --force-fidelity to regenerate)")
        has_fidelity = True
        pdf_path = existing_pdf
    elif not args.no_fidelity:
        try:
            t1 = time.time()
            print(f"→ rendering fidelity PNGs via LibreOffice at {args.dpi} DPI...")
            pngs, pdf_path = render_fidelity_pngs(pptx, out_dir, dpi=args.dpi)
            print(f"  · {len(pngs)} PNGs rendered ({time.time()-t1:.1f}s)")
            has_fidelity = True
        except Exception as e:
            print(f"  ! fidelity rendering skipped: {e}")

    # Extract per-span text positions from the PDF. These pixel-align with the
    # PNG fidelity layer and become our click-to-edit hotspots.
    if pdf_path is not None:
        try:
            from .pdf_text import extract_pdf_spans, attach_model_ids
            t2 = time.time()
            page_spans = extract_pdf_spans(pdf_path)
            attach_model_ids(page_spans, deck)
            for slide, page in zip(deck.slides, page_spans):
                slide.pdf_spans = [
                    PdfTextSpan(
                        text=s.text,
                        x_px=s.x_px, y_px=s.y_px, w_px=s.w_px, h_px=s.h_px,
                        font_family=s.font_family,
                        font_weight=s.font_weight,
                        font_style=s.font_style,
                        size_pt=s.size_pt,
                        color_hex=s.color_hex,
                        shape_id=s.shape_id,
                        para_id=s.para_id,
                        run_id=s.run_id,
                    )
                    for s in page.spans
                ]
            total = sum(len(s.pdf_spans) for s in deck.slides)
            print(f"  · {total} PDF text spans measured ({time.time()-t2:.1f}s)")
        except Exception as e:
            print(f"  ! PDF span extraction skipped: {e}")

    print(f"→ rendering HTML into: {out_dir}")
    render_deck(deck, out_dir, has_fidelity=has_fidelity)
    print(f"✓ done in {time.time()-t0:.1f}s. open: {out_dir / 'index.html'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
