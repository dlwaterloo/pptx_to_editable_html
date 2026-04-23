"""
Typed schema for the structured slide model.

This is the single source of truth. An AI editor manipulates instances of these
dataclasses; HTML rendering and PPTX export are both derived from them.

Coordinates are in EMU (English Metric Units, 914400 per inch) to preserve
lossless round-trip with the PPTX format.
"""

from __future__ import annotations

from dataclasses import dataclass, field, asdict
from typing import Any, Literal


EMU_PER_INCH = 914400
EMU_PER_PX_96 = 9525  # at 96 DPI


def emu_to_px(emu: int | None) -> float:
    if emu is None:
        return 0.0
    return emu / EMU_PER_PX_96


# ---------------------------------------------------------------------------
# Fills, lines, colors
# ---------------------------------------------------------------------------


@dataclass
class Color:
    """A color. Either rgb (hex, no #) or a theme reference we couldn't resolve."""

    rgb: str | None = None
    theme: str | None = None  # e.g. "accent1", "dk1"
    alpha: float = 1.0

    def css(self, fallback: str = "#000000") -> str:
        if self.rgb:
            hex6 = self.rgb if self.rgb.startswith("#") else f"#{self.rgb}"
            if self.alpha < 1.0:
                r = int(hex6[1:3], 16)
                g = int(hex6[3:5], 16)
                b = int(hex6[5:7], 16)
                return f"rgba({r},{g},{b},{self.alpha:.3f})"
            return hex6
        return fallback


@dataclass
class SolidFill:
    kind: Literal["solid"] = "solid"
    color: Color = field(default_factory=Color)


@dataclass
class GradientStop:
    pos: float  # 0..1
    color: Color = field(default_factory=Color)


@dataclass
class GradientFill:
    kind: Literal["gradient"] = "gradient"
    angle_deg: float = 0.0
    stops: list[GradientStop] = field(default_factory=list)


@dataclass
class ImageFill:
    kind: Literal["image"] = "image"
    image_ref: str = ""  # path in media/


@dataclass
class NoFill:
    kind: Literal["none"] = "none"


Fill = SolidFill | GradientFill | ImageFill | NoFill


@dataclass
class LineStyle:
    color: Color | None = None
    width_emu: int = 0
    dash: str | None = None  # "solid", "dash", "dot", etc.


# ---------------------------------------------------------------------------
# Text
# ---------------------------------------------------------------------------


@dataclass
class RunFont:
    name: str | None = None
    size_pt: float | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    color: Color | None = None


@dataclass
class TextRun:
    id: str
    text: str
    font: RunFont = field(default_factory=RunFont)
    hyperlink: str | None = None


@dataclass
class Paragraph:
    id: str
    runs: list[TextRun] = field(default_factory=list)
    alignment: str | None = None  # left|center|right|justify
    level: int = 0
    bullet: str | None = None  # "•" or numbered etc. — simplified
    space_before_pt: float | None = None
    space_after_pt: float | None = None
    line_height: float | None = None


@dataclass
class TextFrame:
    paragraphs: list[Paragraph] = field(default_factory=list)
    anchor: str | None = None  # top|middle|bottom
    word_wrap: bool = True
    auto_size: str | None = None
    margin_left_emu: int = 0
    margin_right_emu: int = 0
    margin_top_emu: int = 0
    margin_bottom_emu: int = 0


# ---------------------------------------------------------------------------
# Shapes
# ---------------------------------------------------------------------------


@dataclass
class ShapeGeometry:
    """Geometry of a drawn shape expressed as SVG path data.

    The path is defined in its own local coordinate space (`path_w` × `path_h`);
    when rendered we scale it via SVG `viewBox` to fit the shape's pixel bounds.
    - `preset` carries the original PPT preset name (e.g. "rect", "roundRect",
      "rightArrow") when available, otherwise `None` for freeform (custGeom).
    - `flip_h` / `flip_v` mirror the path around the shape center.
    - `fill_mode`: "fill", "stroke", or "both" — custGeom paths can be stroke-only.
    """

    svg_path: str = ""
    path_w: float = 1.0
    path_h: float = 1.0
    preset: str | None = None
    flip_h: bool = False
    flip_v: bool = False
    fill_mode: str = "both"  # fill | stroke | both


@dataclass
class BaseShape:
    id: str
    name: str
    kind: str  # "text" | "picture" | "group" | "table" | "chart" | "connector" | "auto_shape" | "placeholder" | "unknown"
    x_emu: int = 0
    y_emu: int = 0
    w_emu: int = 0
    h_emu: int = 0
    rotation: float = 0.0
    z: int = 0
    fill: Fill | None = None
    line: LineStyle | None = None
    text: TextFrame | None = None
    # placeholder info
    placeholder_type: str | None = None
    placeholder_idx: int | None = None
    # auto_shape geometry hint
    auto_shape_type: str | None = None
    # explicit geometry (SVG path + preset info)
    geometry: ShapeGeometry | None = None
    # picture
    image_ref: str | None = None
    # vector image (SVG source) when the picture is an Office SVG icon
    svg_ref: str | None = None
    # group
    children: list["BaseShape"] = field(default_factory=list)
    # table
    table: "Table | None" = None
    # chart data (for shapes of kind="chart")
    chart: "Any | None" = None
    # raw xml fallback (for things we don't model yet)
    raw_xml_available: bool = False


@dataclass
class TableCell:
    text: TextFrame | None = None
    fill: Fill | None = None
    row_span: int = 1
    col_span: int = 1
    merged_skip: bool = False  # this cell is covered by a span from another cell


@dataclass
class Table:
    rows: int
    cols: int
    col_widths_emu: list[int] = field(default_factory=list)
    row_heights_emu: list[int] = field(default_factory=list)
    cells: list[list[TableCell]] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Slide / Deck
# ---------------------------------------------------------------------------


@dataclass
class SlideBackground:
    fill: Fill | None = None


@dataclass
class PdfTextSpan:
    """A precisely-positioned text span as rendered in the fidelity PDF.

    These are measured from the LibreOffice-generated PDF and pixel-align with
    the fidelity PNG. We overlay editable HTML at these positions so the edit
    experience sits exactly on top of the PNG text the user sees.
    """

    text: str
    x_px: float
    y_px: float
    w_px: float
    h_px: float
    font_family: str
    font_weight: str
    font_style: str
    size_pt: float
    color_hex: str
    shape_id: str | None = None  # linkage back to the PPT structured model
    para_id: str | None = None
    run_id: str | None = None


@dataclass
class Slide:
    id: str
    index: int
    w_emu: int
    h_emu: int
    background: SlideBackground = field(default_factory=SlideBackground)
    shapes: list[BaseShape] = field(default_factory=list)
    notes: str | None = None
    pdf_spans: list[PdfTextSpan] = field(default_factory=list)


@dataclass
class Deck:
    source_path: str
    title: str
    w_emu: int
    h_emu: int
    slide_count: int
    slides: list[Slide] = field(default_factory=list)
    media_dir: str = "media"


def to_jsonable(obj: Any) -> Any:
    """Dataclass tree → JSON-ready nested dicts/lists."""
    if hasattr(obj, "__dataclass_fields__"):
        return {k: to_jsonable(v) for k, v in asdict(obj).items()}
    if isinstance(obj, list):
        return [to_jsonable(v) for v in obj]
    if isinstance(obj, dict):
        return {k: to_jsonable(v) for k, v in obj.items()}
    return obj
