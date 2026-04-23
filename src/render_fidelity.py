"""
PPTX → high-fidelity PNG per slide via LibreOffice + PyMuPDF.

LibreOffice's headless mode renders PPTX to PDF with very high accuracy
(shadow/gradient/font/chart handling is essentially pixel-perfect relative to
PowerPoint). PyMuPDF then rasterizes each PDF page to PNG at a chosen DPI.

This gives us the "visual truth" layer for the dual-layer editor:
  - thumbnails/slide_{N}.png   — full-fidelity bitmap per slide (for display)
  - the JSON model             — structured editable data (for AI/humans)
  - HTML viewer                — overlays editable hotspots on the PNG

Usage:
    render_fidelity_pngs(pptx_path, out_dir, dpi=150)
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

import fitz  # pymupdf


def _find_soffice() -> str:
    for candidate in ("soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if shutil.which(candidate) or Path(candidate).exists():
            return candidate
    raise RuntimeError(
        "LibreOffice (soffice) not found. Install with `brew install --cask libreoffice`."
    )


def pptx_to_pdf(pptx_path: str | Path, out_dir: str | Path) -> Path:
    """Convert a PPTX file to PDF using headless LibreOffice. Returns the PDF path."""
    soffice = _find_soffice()
    pptx = Path(pptx_path).resolve()
    out = Path(out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    # LibreOffice writes <stem>.pdf into the target dir.
    cmd = [
        soffice,
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        str(out),
        str(pptx),
    ]
    # LibreOffice may leave a lock when multiple instances run; isolate user profile per invocation.
    with tempfile.TemporaryDirectory() as profile:
        cmd = cmd[:1] + [f"-env:UserInstallation=file://{profile}"] + cmd[1:]
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
    if result.returncode != 0:
        raise RuntimeError(
            f"soffice failed (exit {result.returncode}):\nstdout: {result.stdout}\nstderr: {result.stderr}"
        )
    pdf_path = out / (pptx.stem + ".pdf")
    if not pdf_path.exists():
        raise RuntimeError(f"soffice did not produce expected PDF at {pdf_path}")
    return pdf_path


def pdf_to_pngs(pdf_path: str | Path, out_dir: str | Path, dpi: int = 150) -> list[Path]:
    """Rasterize every page of a PDF into PNGs named slide_{N:02d}.png."""
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(str(pdf_path))
    scale = dpi / 72.0
    matrix = fitz.Matrix(scale, scale)
    paths: list[Path] = []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        fp = out / f"slide_{i + 1:02d}.png"
        pix.save(str(fp))
        paths.append(fp)
    doc.close()
    return paths


def render_fidelity_pngs(pptx_path: str | Path, out_dir: str | Path, dpi: int = 150) -> tuple[list[Path], Path]:
    """End-to-end: PPTX → PDF → per-slide PNG. Returns (pngs, pdf_path)."""
    out = Path(out_dir)
    renders_dir = out / "renders"
    renders_dir.mkdir(parents=True, exist_ok=True)
    pdf = pptx_to_pdf(pptx_path, renders_dir)
    pngs = pdf_to_pngs(pdf, renders_dir, dpi=dpi)
    return pngs, pdf


def find_existing_pdf(out_dir: str | Path) -> Path | None:
    """Return the LibreOffice-generated PDF inside out_dir/renders, if present."""
    renders_dir = Path(out_dir) / "renders"
    if not renders_dir.exists():
        return None
    for p in renders_dir.glob("*.pdf"):
        return p
    return None
