"""
End-to-end demo: reverse the row order in both columns of slide 6.

Usage:
    python -m src.demo_reverse_rows <pptx> <out_dir> [--slide N]

Pipeline:
    1. Load the existing `model.json` for the deck.
    2. Identify row groups in the target slide by clustering shapes via (x, y).
    3. Reverse row order within each column by swapping y_emu values.
    4. Run the applier to produce a patched .pptx.
    5. Re-run the extraction + fidelity + HTML render so the viewer updates.
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
import time
from pathlib import Path

from .apply import apply_deck_edits, load_deck_from_json
from .extract import extract_deck
from .render_fidelity import render_fidelity_pngs
from .render_html import render_deck
from .schema import BaseShape, PdfTextSpan, to_jsonable


EMU = 914400


def _reverse_rows_on_slide(slide, slide_idx: int) -> list[str]:
    """Reverse the vertical order of content rows within each slide half.

    Approach: split the slide into left/right halves. In each half,
    cluster body-band shapes by y-proximity into rows (each "row" is
    [icon, label, body] on the left or [icon, body] on the right).
    Then swap y positions so row 1 becomes the last row, etc.
    """
    slide_w = slide.w_emu
    slide_h = slide.h_emu

    def cx(s: BaseShape) -> float:
        return s.x_emu + s.w_emu / 2

    def cy(s: BaseShape) -> float:
        return s.y_emu + s.h_emu / 2

    # Filter to the "body band" only: skip title, section headers, footer.
    # Section headers (e.g. "VBP scope has expanded...") sit near the top of
    # the body area; excluding the top 23% of the slide drops them along with
    # the title. Very wide shapes are likely title/banner/horizontal rules.
    candidates: list[BaseShape] = []
    for s in slide.shapes:
        if s.w_emu <= 0 or s.h_emu <= 0:
            continue
        scy = cy(s)
        if scy < slide_h * 0.23:
            continue
        if scy > slide_h * 0.92:
            continue
        if s.w_emu > slide_w * 0.55:
            continue
        candidates.append(s)

    if not candidates:
        return ["no candidate shapes in body band"]

    mid = slide_w / 2
    halves: list[tuple[str, list[BaseShape]]] = [
        ("left", [s for s in candidates if cx(s) < mid]),
        ("right", [s for s in candidates if cx(s) >= mid]),
    ]

    row_tol_emu = int(EMU * 0.55)  # ~0.55 inch ≈ 53 px — tighter than row gap

    notes: list[str] = []
    for name, group in halves:
        if len(group) < 2:
            continue
        group_sorted = sorted(group, key=cy)
        rows: list[list[BaseShape]] = []
        anchor_cy = -10**12
        for s in group_sorted:
            if not rows or cy(s) - anchor_cy > row_tol_emu:
                rows.append([s])
            else:
                rows[-1].append(s)
            anchor_cy = sum(cy(x) for x in rows[-1]) / len(rows[-1])
        if len(rows) < 2:
            continue
        # Use bounding box of each row (min top, max bottom across its shapes).
        row_tops = [min(s.y_emu for s in row) for row in rows]
        row_bots = [max(s.y_emu + s.h_emu for s in row) for row in rows]
        row_heights = [b - t for t, b in zip(row_tops, row_bots)]

        # Gaps between consecutive rows in the original layout.
        gaps = [row_tops[i + 1] - row_bots[i] for i in range(len(rows) - 1)]

        # Pack rows downward in reverse order from the original start y, using
        # each row's own height and the gaps in reverse. This preserves each
        # row's visual height while flipping the sequence.
        reversed_rows = list(reversed(rows))
        reversed_heights = list(reversed(row_heights))
        reversed_gaps = list(reversed(gaps))

        cursor = row_tops[0]
        new_tops: list[int] = []
        for i, row in enumerate(reversed_rows):
            new_tops.append(cursor)
            old_top = row_tops[len(rows) - 1 - i]
            delta = cursor - old_top
            for s in row:
                s.y_emu += delta
            cursor += reversed_heights[i]
            if i < len(reversed_gaps):
                cursor += reversed_gaps[i]

        tops_px = [int(t / EMU * 96) for t in row_tops]
        new_px = [int(t / EMU * 96) for t in new_tops]
        notes.append(f"{name}: reversed {len(rows)} rows  tops {tops_px} -> {new_px}")

    return notes


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx", help="path to original .pptx (will be copied, not mutated)")
    ap.add_argument("out_dir", help="the previously-generated output dir for this deck")
    ap.add_argument("--slide", type=int, default=6, help="1-based slide number to reorder (default 6)")
    ap.add_argument("--dpi", type=int, default=150)
    args = ap.parse_args(argv)

    out_dir = Path(args.out_dir)
    model_json = out_dir / "model.json"
    if not model_json.exists():
        print(f"error: {model_json} does not exist; run `python -m src.main {args.pptx} --out {out_dir}` first", file=sys.stderr)
        return 2

    print(f"→ loading {model_json}")
    deck = load_deck_from_json(model_json)

    idx = args.slide - 1
    if not (0 <= idx < len(deck.slides)):
        print(f"error: slide {args.slide} out of range", file=sys.stderr)
        return 2

    print(f"→ reversing rows on slide {args.slide}")
    notes = _reverse_rows_on_slide(deck.slides[idx], idx)
    for n in notes:
        print("  ·", n)

    # Patch a copy of the source .pptx
    src = Path(args.pptx)
    patched = out_dir / (src.stem + ".edited.pptx")
    print(f"→ writing patched pptx: {patched}")
    t0 = time.time()
    apply_notes = apply_deck_edits(src, deck, patched)
    for n in apply_notes[-5:]:
        print("  ·", n)
    print(f"  ({time.time() - t0:.1f}s)")

    # Re-run extraction + fidelity + html so the viewer reflects the edit.
    # We use the same out_dir so existing links stay valid.
    print("→ re-extracting patched deck")
    t1 = time.time()
    new_deck = extract_deck(patched, out_dir)
    print(f"  {new_deck.slide_count} slides ({time.time() - t1:.1f}s)")

    # Delete the stale fidelity renders so LibreOffice regenerates them.
    renders = out_dir / "renders"
    if renders.exists():
        shutil.rmtree(renders)
    print("→ re-rendering fidelity PNGs")
    t2 = time.time()
    pngs, pdf_path = render_fidelity_pngs(patched, out_dir, dpi=args.dpi)
    print(f"  {len(pngs)} PNGs ({time.time() - t2:.1f}s)")

    # Re-measure PDF spans
    print("→ re-measuring pdf spans")
    from .pdf_text import attach_model_ids, extract_pdf_spans
    t3 = time.time()
    pages = extract_pdf_spans(pdf_path)
    attach_model_ids(pages, new_deck)
    for slide, page in zip(new_deck.slides, pages):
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
    print(f"  {sum(len(s.pdf_spans) for s in new_deck.slides)} spans ({time.time() - t3:.1f}s)")

    print("→ re-rendering html")
    render_deck(new_deck, out_dir, has_fidelity=True)

    # Write updated model.json
    (out_dir / "model.json").write_text(json.dumps(to_jsonable(new_deck), indent=2))

    print(f"✓ done. open: {out_dir / 'index.html'}")
    print(f"  edited pptx kept at: {patched}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
