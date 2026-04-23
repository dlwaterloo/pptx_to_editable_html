"""
Resolve theme colors and walk raw OOXML for fills python-pptx doesn't expose.

python-pptx returns `None` for most inherited fills because it doesn't follow
the layout/master/theme inheritance chain. To get accurate rendering we need to:
  1. Read `ppt/theme/themeN.xml` to build a color scheme map (accent1 → #4F81BD).
  2. Walk shape XML directly for solid/gradient/scheme fills before giving up.
"""

from __future__ import annotations

import zipfile
from dataclasses import dataclass
from typing import Any

from lxml import etree

from .schema import Color, Fill, GradientFill, GradientStop, NoFill, SolidFill


A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

NSMAP = {"a": A_NS, "p": P_NS, "r": R_NS}


# System color defaults (Office's interpretation)
SYS_COLOR_FALLBACKS = {
    "windowText": "000000",
    "window": "FFFFFF",
    "buttonText": "000000",
    "buttonFace": "F0F0F0",
}

# Theme scheme synonyms: OOXML uses tx1/bg1/tx2/bg2 for dk1/lt1/dk2/lt2 in some contexts
SCHEME_ALIASES = {
    "tx1": "dk1",
    "bg1": "lt1",
    "tx2": "dk2",
    "bg2": "lt2",
}


@dataclass
class Theme:
    colors: dict[str, str]  # scheme name → rrggbb hex (uppercase, no #)
    font_major: str | None = None
    font_minor: str | None = None

    def resolve(self, scheme_name: str) -> str | None:
        name = SCHEME_ALIASES.get(scheme_name, scheme_name)
        return self.colors.get(name)


def _parse_color_el(el: etree._Element) -> str | None:
    """From an <a:*Clr> wrapping element, return an rrggbb hex or None."""
    for child in el:
        tag = etree.QName(child).localname
        if tag == "srgbClr":
            v = child.get("val")
            if v:
                return v.upper()
        elif tag == "sysClr":
            last = child.get("lastClr")
            if last:
                return last.upper()
            v = child.get("val")
            if v in SYS_COLOR_FALLBACKS:
                return SYS_COLOR_FALLBACKS[v]
    return None


def read_theme(pptx_path: str) -> Theme:
    """Extract the first theme's color scheme from the .pptx zip."""
    colors: dict[str, str] = {}
    font_major = None
    font_minor = None
    try:
        with zipfile.ZipFile(pptx_path, "r") as z:
            theme_names = [n for n in z.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")]
            if not theme_names:
                return Theme(colors=colors)
            theme_names.sort()
            with z.open(theme_names[0]) as f:
                tree = etree.parse(f)
            root = tree.getroot()
            scheme = root.find(".//a:clrScheme", NSMAP)
            if scheme is not None:
                for child in scheme:
                    name = etree.QName(child).localname
                    rgb = _parse_color_el(child)
                    if rgb:
                        colors[name] = rgb
            fonts = root.find(".//a:fontScheme", NSMAP)
            if fonts is not None:
                major = fonts.find(".//a:majorFont/a:latin", NSMAP)
                minor = fonts.find(".//a:minorFont/a:latin", NSMAP)
                if major is not None:
                    font_major = major.get("typeface")
                if minor is not None:
                    font_minor = minor.get("typeface")
    except Exception:
        pass
    return Theme(colors=colors, font_major=font_major, font_minor=font_minor)


# ---------------------------------------------------------------------------
# XML-level fill/color extraction (walks lxml elements directly)
# ---------------------------------------------------------------------------


def color_from_xml(color_parent: etree._Element, theme: Theme) -> Color | None:
    """Given a parent element (e.g. <a:solidFill>, <a:fgClr>), extract its color.

    Handles <a:srgbClr>, <a:schemeClr>, <a:sysClr>, <a:prstClr>.
    Applies <a:lumMod>/<a:lumOff>/<a:alpha>/<a:shade>/<a:tint> as best-effort.
    """
    for child in color_parent:
        tag = etree.QName(child).localname
        if tag not in {"srgbClr", "schemeClr", "sysClr", "prstClr"}:
            continue
        rgb: str | None = None
        if tag == "srgbClr":
            rgb = (child.get("val") or "").upper() or None
        elif tag == "schemeClr":
            v = child.get("val")
            if v:
                rgb = theme.resolve(v)
        elif tag == "sysClr":
            last = child.get("lastClr")
            rgb = (last or SYS_COLOR_FALLBACKS.get(child.get("val") or "", "")).upper() or None
        # prstClr: named colors like "red", "blue". skipped in MVP.

        if rgb is None:
            continue

        alpha = 1.0
        r = int(rgb[0:2], 16)
        g = int(rgb[2:4], 16)
        b = int(rgb[4:6], 16)

        # modifiers
        for mod in child:
            mtag = etree.QName(mod).localname
            val = mod.get("val")
            if val is None:
                continue
            try:
                pct = int(val) / 100000.0  # OOXML stores percentages * 1000
            except ValueError:
                continue
            if mtag == "alpha":
                alpha *= pct
            elif mtag == "lumMod":
                r, g, b = int(r * pct), int(g * pct), int(b * pct)
            elif mtag == "lumOff":
                add = int(255 * pct)
                r = min(255, r + add)
                g = min(255, g + add)
                b = min(255, b + add)
            elif mtag == "shade":  # towards black
                r, g, b = int(r * pct), int(g * pct), int(b * pct)
            elif mtag == "tint":  # towards white
                r = int(r + (255 - r) * (1 - pct))
                g = int(g + (255 - g) * (1 - pct))
                b = int(b + (255 - b) * (1 - pct))

        hex6 = f"{r:02X}{g:02X}{b:02X}"
        return Color(rgb=hex6, alpha=alpha)
    return None


def fill_from_xml(sp_pr: etree._Element | None, theme: Theme) -> Fill | None:
    """Walk an <a:spPr> element for its fill child. Returns None if nothing found."""
    if sp_pr is None:
        return None
    for child in sp_pr:
        tag = etree.QName(child).localname
        if tag == "noFill":
            return NoFill()
        if tag == "solidFill":
            c = color_from_xml(child, theme)
            return SolidFill(color=c or Color())
        if tag == "gradFill":
            stops: list[GradientStop] = []
            for stop in child.findall("a:gsLst/a:gs", NSMAP):
                pos_raw = stop.get("pos") or "0"
                try:
                    pos = int(pos_raw) / 100000.0
                except ValueError:
                    pos = 0.0
                c = color_from_xml(stop, theme)
                stops.append(GradientStop(pos=pos, color=c or Color()))
            angle_deg = 0.0
            lin = child.find("a:lin", NSMAP)
            if lin is not None:
                ang = lin.get("ang")
                if ang:
                    try:
                        # OOXML angle: 60000 per degree
                        angle_deg = int(ang) / 60000.0
                    except ValueError:
                        pass
            return GradientFill(angle_deg=angle_deg, stops=stops)
        if tag == "blipFill":
            # image fills need blip relationship resolution; skipped in MVP
            return None
    return None


def text_color_from_xml(rPr: etree._Element | None, theme: Theme) -> Color | None:
    """For a <a:rPr> run-properties element, extract the solidFill color if present."""
    if rPr is None:
        return None
    sf = rPr.find("a:solidFill", NSMAP)
    if sf is None:
        return None
    return color_from_xml(sf, theme)
