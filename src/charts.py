"""
Chart extraction: /ppt/charts/chartN.xml -> structured data model.

PPTX stores native charts as separate XML parts under /ppt/charts/. Each
slide references them through a `<p:graphicFrame>` with a chart relationship.
This module reads those parts and produces a structured `ChartData` object
containing the chart's type, categories, series, values, and series colors.

Many consulting/design decks *draw* charts as regular shapes (custom geometry,
freeforms, grouped paths). Those are already covered by the shape extractor
in `extract.py`. This module specifically handles the "real" chart object.

Usage:
    from .charts import extract_charts, chart_for_shape
    charts = extract_charts(pptx_path)
    chart = chart_for_shape(pptx_path, slide_idx, shape)
"""

from __future__ import annotations

import io
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal

from lxml import etree


# Namespaces used by chart XML
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CHART_NSMAP = {"c": C_NS, "a": A_NS, "r": R_NS}


def _q(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------


ChartKind = Literal[
    "bar", "column", "line", "pie", "doughnut", "area", "scatter",
    "bubble", "radar", "stock", "surface", "unknown",
]


@dataclass
class ChartSeries:
    name: str | None = None
    values: list[float | None] = field(default_factory=list)
    # Per-series color (from explicit spPr). None = inherited from theme.
    color_hex: str | None = None


@dataclass
class ChartData:
    """Structured chart: kind + categories + series."""

    kind: ChartKind = "unknown"
    # Sub-variant metadata (bar/column/line): e.g. "clustered", "stacked",
    # "percentStacked". For line: "marker" flag, etc.
    grouping: str | None = None
    title: str | None = None
    categories: list[str] = field(default_factory=list)
    series: list[ChartSeries] = field(default_factory=list)
    x_axis_title: str | None = None
    y_axis_title: str | None = None
    # The underlying chartN.xml relationship part name (e.g. "chart1.xml").
    part: str | None = None


# Mapping of plotArea child tag -> (ChartKind, expected grouping behavior)
_CHART_KIND_MAP: dict[str, ChartKind] = {
    "barChart": "bar",           # orientation decided by barDir
    "lineChart": "line",
    "pieChart": "pie",
    "doughnutChart": "doughnut",
    "areaChart": "area",
    "scatterChart": "scatter",
    "bubbleChart": "bubble",
    "radarChart": "radar",
    "stockChart": "stock",
    "surface3DChart": "surface",
    "surfaceChart": "surface",
    "bar3DChart": "bar",
    "line3DChart": "line",
    "pie3DChart": "pie",
    "area3DChart": "area",
}


# ---------------------------------------------------------------------------
# Low-level XML -> ChartData
# ---------------------------------------------------------------------------


def _text_or_none(el) -> str | None:
    """Pull a string out of a chart <c:tx> (or its container).

    Handles three common shapes:
      1. `<c:tx><c:strRef><c:strCache><c:pt><c:v>X</c:v>...` (data-bound)
      2. `<c:tx><c:rich>...<a:t>X</a:t>...` (rich text)
      3. `<c:strRef><c:strCache><c:pt><c:v>X</c:v>...` (when called on tx directly)
    """
    if el is None:
        return None
    # Find strCache/pt/v anywhere in the subtree (handles both passing in the
    # <c:tx> element and one of its containers).
    v = el.find(f".//{_q(C_NS, 'strCache')}/{_q(C_NS, 'pt')}/{_q(C_NS, 'v')}")
    if v is not None and v.text:
        return v.text
    rich_ts = el.findall(f".//{_q(A_NS, 't')}")
    if rich_ts:
        return "".join(r.text or "" for r in rich_ts).strip() or None
    return None


def _extract_categories(ser) -> list[str]:
    cat = ser.find(_q(C_NS, "cat"))
    if cat is None:
        cat = ser.find(_q(C_NS, "xVal"))  # scatter uses xVal
    if cat is None:
        return []
    pts = cat.findall(f".//{_q(C_NS, 'pt')}/{_q(C_NS, 'v')}")
    return [p.text or "" for p in pts]


def _extract_values(ser) -> list[float | None]:
    val = ser.find(_q(C_NS, "val"))
    if val is None:
        val = ser.find(_q(C_NS, "yVal"))  # scatter uses yVal
    if val is None:
        return []
    pts = val.findall(f".//{_q(C_NS, 'pt')}/{_q(C_NS, 'v')}")
    out: list[float | None] = []
    for p in pts:
        s = (p.text or "").strip()
        try:
            out.append(float(s))
        except ValueError:
            out.append(None)
    return out


def _series_color(ser) -> str | None:
    sp_pr = ser.find(_q(C_NS, "spPr"))
    if sp_pr is None:
        return None
    sf = sp_pr.find(_q(A_NS, "solidFill"))
    if sf is None:
        return None
    srgb = sf.find(_q(A_NS, "srgbClr"))
    if srgb is not None:
        v = srgb.get("val")
        if v:
            return v.upper()
    return None


def _parse_chart_xml(xml_bytes: bytes) -> ChartData:
    root = etree.fromstring(xml_bytes)

    chart = root.find(_q(C_NS, "chart"))
    if chart is None:
        return ChartData()

    cd = ChartData()

    # Title
    title_el = chart.find(_q(C_NS, "title"))
    if title_el is not None:
        cd.title = _text_or_none(title_el)

    plot = chart.find(_q(C_NS, "plotArea"))
    if plot is None:
        return cd

    # Find chart kind
    chart_node = None
    for child in plot:
        tag = etree.QName(child.tag).localname
        if tag in _CHART_KIND_MAP:
            chart_node = child
            cd.kind = _CHART_KIND_MAP[tag]
            if tag == "barChart" or tag == "bar3DChart":
                bar_dir = child.find(_q(C_NS, "barDir"))
                if bar_dir is not None and bar_dir.get("val") == "col":
                    cd.kind = "column"
            break

    if chart_node is None:
        return cd

    # Grouping (clustered, stacked, percentStacked, standard...)
    grp = chart_node.find(_q(C_NS, "grouping"))
    if grp is not None:
        cd.grouping = grp.get("val")

    # Categories (shared across series: take the first series that has them)
    sers = chart_node.findall(_q(C_NS, "ser"))
    for ser in sers:
        cats = _extract_categories(ser)
        if cats:
            cd.categories = cats
            break

    # Series
    for ser in sers:
        name_el = ser.find(_q(C_NS, "tx"))
        name = _text_or_none(name_el) if name_el is not None else None
        values = _extract_values(ser)
        color = _series_color(ser)
        cd.series.append(ChartSeries(name=name, values=values, color_hex=color))

    # Axis titles (find the first catAx and valAx with a title)
    for ax_tag in ("catAx", "valAx", "dateAx"):
        for ax in plot.findall(_q(C_NS, ax_tag)):
            t = ax.find(_q(C_NS, "title"))
            if t is None:
                continue
            tx = _text_or_none(t)
            if tx is None:
                continue
            if ax_tag == "valAx":
                cd.y_axis_title = tx
            else:
                cd.x_axis_title = tx

    return cd


# ---------------------------------------------------------------------------
# High-level: iterate charts in a pptx
# ---------------------------------------------------------------------------


def extract_charts(pptx_path: str | Path) -> dict[str, ChartData]:
    """Return {chart_part_name: ChartData} for every chart in the pptx.

    chart_part_name is the file basename, e.g. "chart1.xml".
    """
    out: dict[str, ChartData] = {}
    with zipfile.ZipFile(str(pptx_path)) as z:
        for n in z.namelist():
            if n.startswith("ppt/charts/chart") and n.endswith(".xml"):
                cd = _parse_chart_xml(z.read(n))
                cd.part = n.rsplit("/", 1)[-1]
                out[cd.part] = cd
    return out


def attach_charts_to_deck(pptx_path: str | Path, deck) -> int:
    """Populate `shape.chart` on every chart-kind shape in the deck.

    Returns the number of shape/chart bindings made. Walks slide relationships
    to map each `<p:graphicFrame>` chart reference to its chart XML part, then
    matches by slide index + graphicFrame ordering.
    """
    from .schema import BaseShape

    charts = extract_charts(pptx_path)
    if not charts:
        return 0

    bindings = 0
    with zipfile.ZipFile(str(pptx_path)) as z:
        for slide_idx, slide in enumerate(deck.slides):
            rels_name = f"ppt/slides/_rels/slide{slide_idx + 1}.xml.rels"
            slide_name = f"ppt/slides/slide{slide_idx + 1}.xml"
            if rels_name not in z.namelist() or slide_name not in z.namelist():
                continue
            rels_root = etree.fromstring(z.read(rels_name))
            rid_to_target: dict[str, str] = {}
            for rel in rels_root:
                rid = rel.get("Id")
                tgt = rel.get("Target")
                if rid and tgt:
                    rid_to_target[rid] = tgt.rsplit("/", 1)[-1]

            slide_root = etree.fromstring(z.read(slide_name))
            # Find every chart reference in order
            chart_parts_in_order: list[str] = []
            P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
            for gf in slide_root.iter(f"{{{P_NS}}}graphicFrame"):
                for chart_ref in gf.iter(_q(C_NS, "chart")):
                    rid = chart_ref.get(_q(R_NS, "id"))
                    part = rid_to_target.get(rid)
                    if part:
                        chart_parts_in_order.append(part)

            if not chart_parts_in_order:
                continue

            # Now walk slide.shapes in DOM order and match chart-kind shapes
            # with parts in the same order.
            def bind(shapes: list, idx_ref: list[int]):
                nonlocal bindings
                for sh in shapes:
                    if sh.kind == "chart" and idx_ref[0] < len(chart_parts_in_order):
                        part = chart_parts_in_order[idx_ref[0]]
                        idx_ref[0] += 1
                        cd = charts.get(part)
                        if cd is not None:
                            sh.chart = cd
                            bindings += 1
                    if sh.children:
                        bind(sh.children, idx_ref)

            bind(slide.shapes, [0])

    return bindings
