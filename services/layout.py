"""Single source of truth for slide geometry, defaults and auto-fit.

The PPTX generator AND the web preview both use the numbers produced here,
so the preview matches the downloaded PowerPoint.
"""
import math
import re

SLIDE_W, SLIDE_H = 13.333, 7.5  # inches, 16:9

CHURCH_NAME = "PHILADELPHIA CHURCH"
CHURCH_SUBTITLE = "KGF • SERVING SINCE 1955"
LOGO_ASPECT = 1353 / 888

HEADER = {
    "logo_x": 0.4, "logo_y": 0.2, "logo_h": 0.72,
    "name_size": 20, "sub_size": 11,
    "name_font": "Georgia", "sub_font": "Calibri",
    "rule_y": 1.12, "rule_h": 0.03,
}
COLORS = {"gold": "F4C85A", "cream": "FFF4DC", "maroon": "5C0A16"}

THEMES = [
    {"id": "maroon-gold", "name": "Maroon & Gold", "background": "5C0A16", "accent": "F4C85A", "text_color": "FFF4DC", "logo_color": "FFFFFF"},
    {"id": "navy-gold", "name": "Royal Navy & Gold", "background": "0B1F3F", "accent": "F4C85A", "text_color": "FFFFFF", "logo_color": "FFFFFF"},
    {"id": "forest-cream", "name": "Forest Green & Cream", "background": "0F3D2E", "accent": "F2D98B", "text_color": "FFF8E7", "logo_color": "FFFFFF"},
    {"id": "midnight-gold", "name": "Midnight Black & Gold", "background": "0A0A0A", "accent": "FFD54A", "text_color": "FFFFFF", "logo_color": "FFFFFF"},
    {"id": "ivory-maroon", "name": "Ivory & Maroon", "background": "FFF8E7", "accent": "7A0F1E", "text_color": "3B0A12", "logo_color": "7A0F1E"},
    {"id": "royal-purple", "name": "Royal Purple & Gold", "background": "2E1065", "accent": "F4C85A", "text_color": "FFFFFF", "logo_color": "FFFFFF"},
    {"id": "deep-teal", "name": "Deep Teal & Sand", "background": "0B3C49", "accent": "F6D186", "text_color": "FFF8E7", "logo_color": "FFFFFF"},
    {"id": "charcoal-sky", "name": "Charcoal & Sky Blue", "background": "1F2933", "accent": "7CC4FF", "text_color": "FFFFFF", "logo_color": "FFFFFF"},
    {"id": "sunrise-brown", "name": "Espresso & Sunrise", "background": "3B1F0E", "accent": "FFB347", "text_color": "FFF3E0", "logo_color": "FFFFFF"},
    {"id": "white-navy", "name": "White & Navy", "background": "FFFFFF", "accent": "0B1F3F", "text_color": "1F2933", "logo_color": "0B1F3F"},
]

DEFAULTS = {
    "tamil_size": 48, "tanglish_size": 38,
    "tamil_font": "Latha", "tanglish_font": "Calibri",
    "line_spacing": 1.15, "vertical_offset": 0.0,
    "theme": "maroon-gold", "background": "5C0A16", "text_color": "FFF4DC",
    "accent": "F4C85A", "logo_color": "FFFFFF",
    "show_logo": True,
}
TAMIL_FONTS = ["Latha", "Nirmala UI", "Noto Sans Tamil", "Vijaya"]
LATIN_FONTS = ["Calibri", "Arial", "Segoe UI", "Georgia", "Trebuchet MS"]
LIMITS = {"tamil_size": (24, 72), "tanglish_size": (18, 60),
          "line_spacing": (1.0, 1.6), "vertical_offset": (-1.0, 1.0)}

AREA_TOP, AREA_BOTTOM, SIDE_MARGIN, GAP_IN = 1.4, 7.15, 0.5, 0.35
LATIN_CHAR_W, LINE_H = 0.5, 1.2
# average advance per character (em) – Latha measured in real PowerPoint is ~0.81
TAMIL_CHAR_W = {"Latha": 0.86, "Nirmala UI": 0.78, "Noto Sans Tamil": 0.78, "Vijaya": 0.82}  # em estimates
MIN_SIZE = 18
_HEX = re.compile(r"^[0-9A-Fa-f]{6}$")


def _clamp(v, lo, hi, default):
    try:
        v = float(v)
    except (TypeError, ValueError):
        return default
    return max(lo, min(hi, v))


def sanitize_settings(raw):
    raw = raw if isinstance(raw, dict) else {}
    s = dict(DEFAULTS)
    for key in ("tamil_size", "tanglish_size", "line_spacing", "vertical_offset"):
        if key in raw:
            s[key] = _clamp(raw[key], *LIMITS[key], DEFAULTS[key])
    if raw.get("tamil_font") in TAMIL_FONTS:
        s["tamil_font"] = raw["tamil_font"]
    if raw.get("tanglish_font") in LATIN_FONTS:
        s["tanglish_font"] = raw["tanglish_font"]
    if raw.get("theme") in [t["id"] for t in THEMES] or raw.get("theme") == "custom":
        s["theme"] = raw["theme"]
    for key in ("background", "text_color", "accent", "logo_color"):
        val = str(raw.get(key, "")).lstrip("#")
        if _HEX.match(val):
            s[key] = val.upper()
    if "show_logo" in raw:
        s["show_logo"] = bool(raw["show_logo"])
    return s


def _text_len(line):
    return len([c for c in line if c != "\u0BCD"])  # pulli has no width


def _fit(lines, size, char_w):
    max_w_pt = (SLIDE_W - 2 * SIDE_MARGIN) * 72
    longest = max(_text_len(l) for l in lines)
    return max(MIN_SIZE, min(size, math.floor(max_w_pt / (longest * char_w))))


def layout_stanza(stanza, s):
    """Fitted font sizes + text-box geometry (inches) for one slide."""
    t_size = _fit(stanza["tamil"], s["tamil_size"], TAMIL_CHAR_W.get(s["tamil_font"], 0.86))
    e_size = _fit(stanza["tanglish"], s["tanglish_size"], LATIN_CHAR_W)
    avail = AREA_BOTTOM - AREA_TOP

    def heights(t, e):
        return (len(stanza["tamil"]) * t * s["line_spacing"] * LINE_H / 72,
                len(stanza["tanglish"]) * e * s["line_spacing"] * LINE_H / 72)

    t_h, e_h = heights(t_size, e_size)
    if t_h + e_h + GAP_IN > avail:  # shrink both proportionally
        k = (avail - GAP_IN) / (t_h + e_h)
        t_size, e_size = max(MIN_SIZE, int(t_size * k)), max(MIN_SIZE, int(e_size * k))
        t_h, e_h = heights(t_size, e_size)
    total = t_h + GAP_IN + e_h
    top = AREA_TOP + (avail - total) / 2 + s["vertical_offset"]
    top = max(AREA_TOP - 0.2, min(top, AREA_BOTTOM - total + 0.2))
    w = SLIDE_W - 2 * SIDE_MARGIN
    return {
        "index": stanza["index"], "tamil": stanza["tamil"], "tanglish": stanza["tanglish"],
        "tamil_size": t_size, "tanglish_size": e_size,
        "boxes": {
            "tamil": {"x": SIDE_MARGIN, "y": round(top, 3), "w": w, "h": round(t_h, 3)},
            "tanglish": {"x": SIDE_MARGIN, "y": round(top + t_h + GAP_IN, 3), "w": w, "h": round(e_h, 3)},
        },
    }


def layout_info():
    return {"slide_w": SLIDE_W, "slide_h": SLIDE_H, "header": HEADER, "colors": COLORS, "themes": THEMES,
            "church_name": CHURCH_NAME, "church_subtitle": CHURCH_SUBTITLE,
            "logo_aspect": LOGO_ASPECT, "line_h": LINE_H}
