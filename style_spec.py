"""Validation of slide-style specs that Claude reads from a user's reference image.

A style is a small, closed vocabulary so the builder can always honour it:
    layout, background/title/accent/text colours, chart palette, title alignment and size, bullet style.
"""
import re

LAYOUTS = {
    "text_left_visual_right": "Text left, chart / images right",
    "visual_left_text_right": "Chart / images left, text right",
    "text_top_visual_bottom": "Text on top, chart / images below",
    "text_only": "Text only, full width",
    "two_column_text": "Text in two columns",
}
BULLETS = {"dots": "Dots", "numbers": "Numbers", "cards": "Cards", "none": "Plain lines"}
ALIGN = {"left", "center"}
SIZES = {"small", "medium", "large"}

DEFAULTS = {
    "layout": "text_left_visual_right",
    "background": "FFFFFF",
    "title_color": "1B2B33",
    "accent_color": "2C6E7E",
    "text_color": "1B2B33",
    "palette": ["2C6E7E", "B24A1E", "164E5E", "B4B8C0"],
    "title_align": "left",
    "title_size": "medium",
    "bullet_style": "dots",
    "uppercase_label": True,
    "notes": "",
}


def _hex(value, default: str) -> str:
    m = re.fullmatch(r"#?([0-9a-fA-F]{6})", str(value or "").strip())
    return m.group(1).upper() if m else default


def luminance(hex6: str) -> float:
    r, g, b = (int(hex6[i : i + 2], 16) / 255 for i in (0, 2, 4))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def validate(spec, base: dict | None = None) -> dict | None:
    """Return a complete, safe style dict, or None if `spec` isn't a dict.

    Unknown or invalid fields fall back to `base` (e.g. the style being edited) or, without one, to DEFAULTS.
    """
    if not isinstance(spec, dict):
        return None
    out = {**DEFAULTS, **(base or {})}
    if spec.get("layout") in LAYOUTS:
        out["layout"] = spec["layout"]
    for key in ("background", "title_color", "accent_color", "text_color"):
        out[key] = _hex(spec.get(key), out[key])
    pal = spec.get("palette")
    if isinstance(pal, list):
        colours = [_hex(c, "") for c in pal][:6]
        colours = [c for c in colours if c]
        if len(colours) >= 2:
            out["palette"] = colours
    if spec.get("title_align") in ALIGN:
        out["title_align"] = spec["title_align"]
    if spec.get("title_size") in SIZES:
        out["title_size"] = spec["title_size"]
    if spec.get("bullet_style") in BULLETS:
        out["bullet_style"] = spec["bullet_style"]
    out["uppercase_label"] = bool(spec.get("uppercase_label", out["uppercase_label"]))
    out["notes"] = str(spec.get("notes", out["notes"]) or "")[:300]
    return out
