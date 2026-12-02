"""Validation of chart specs proposed by Claude.

Spec shape (same for the UI preview and the native PowerPoint chart):
    {"type": "bar"|"line"|"pie", "title": str, "y_label": str,
     "categories": [str, ...], "series": [{"name": str, "values": [number, ...]}]}
"""
import math

# bar = vertical columns; barh = horizontal bars; stacked = stacked columns. The semi-automatic mode only ever
# asks Claude for bar/line/pie; template mode lets the user pick any of these.
TYPES = {"bar", "barh", "stacked", "line", "area", "pie", "doughnut"}
PIE_LIKE = {"pie", "doughnut"}
MAX_CATEGORIES, MAX_SERIES = 15, 6


def validate(spec) -> dict | None:
    """Return a cleaned spec, or None if it can't be charted."""
    if not isinstance(spec, dict) or spec.get("type") not in TYPES:
        return None
    cats = spec.get("categories")
    series = spec.get("series")
    if not isinstance(cats, list) or not isinstance(series, list) or not cats or not series:
        return None
    if len(cats) > MAX_CATEGORIES or len(series) > MAX_SERIES:
        return None
    cats = [str(c) for c in cats]
    clean = []
    for s in series:
        if not isinstance(s, dict) or not isinstance(s.get("values"), list) or len(s["values"]) != len(cats):
            return None
        try:
            vals = [float(v) for v in s["values"]]
        except (TypeError, ValueError):
            return None
        if not all(math.isfinite(v) for v in vals):
            return None
        clean.append({"name": str(s.get("name") or "Series"), "values": vals})
    if spec["type"] in PIE_LIKE:
        clean = clean[:1]
        if any(v < 0 for v in clean[0]["values"]):
            return None
    return {
        "type": spec["type"],
        "title": str(spec.get("title") or ""),
        "y_label": str(spec.get("y_label") or ""),
        "categories": cats,
        "series": clean,
    }
