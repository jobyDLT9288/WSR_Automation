"""Per-day JSON storage for WSR reports.

Layout:
    data/YYYY-MM-DD.json      one report per day
    uploads/YYYY-MM-DD/*      images belonging to that day's report
"""
import json
import threading
import uuid
from datetime import date
from pathlib import Path

BASE = Path(__file__).parent
DATA_DIR = BASE / "data"
UPLOAD_DIR = BASE / "uploads"
DATA_DIR.mkdir(exist_ok=True)
UPLOAD_DIR.mkdir(exist_ok=True)

_lock = threading.Lock()


def today() -> str:
    return date.today().isoformat()


def new_slide() -> dict:
    return normalize_slide({"id": uuid.uuid4().hex[:8]})


def normalize_slide(s: dict) -> dict:
    """Fill in defaults so slides saved by older versions keep working."""
    s.setdefault("title", "")
    s.setdefault("raw_text", "")
    s.setdefault("images", [])      # [{"file": "abc.png", "description": "..."}]
    s.setdefault("chat", [])        # [{"role": "assistant"|"user", "content": str, "raw": str|None}]
    s.setdefault("bullets", [])
    s.setdefault("headline", "")    # one-sentence takeaway used as the slide headline in designed decks
    s.setdefault("accepted", False)
    s.setdefault("chart", None)             # validated chart spec, see charts.py
    s.setdefault("chart_decision", None)    # None = not asked yet, "yes", "no"
    s.setdefault("chart_suggestion", "")    # what Claude proposes (shown until user decides)
    # Reference image for this slide's look: {"file": name, "spec": validated style or None (analysis pending/failed)}
    s.setdefault("style_ref", None)
    # Which earlier reports Claude may use: off | latest (default) | range (inclusive, null = open end)
    s.setdefault("history", {"mode": "latest", "from": None, "to": None})
    return s


def _path(day: str) -> Path:
    # day is always validated as an ISO date before reaching here
    date.fromisoformat(day)
    return DATA_DIR / f"{day}.json"


def load(day: str):
    p = _path(day)
    if not p.exists():
        return None
    report = json.loads(p.read_text(encoding="utf-8"))
    for s in report["slides"]:
        normalize_slide(s)
    return report


def save(report: dict) -> None:
    with _lock:
        _path(report["date"]).write_text(
            json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8"
        )


def get_or_create(day: str) -> dict:
    report = load(day)
    if report is None:
        report = {"date": day, "title": "Weekly Status Report", "period": "", "slides": [new_slide()]}
        save(report)
    return report


def previous_report(day: str):
    """Latest saved report strictly before `day`, or None."""
    days = sorted(p.stem for p in DATA_DIR.glob("*.json") if p.stem < day)
    return load(days[-1]) if days else None


def find_slide(report: dict, slide_id: str):
    for i, s in enumerate(report["slides"]):
        if s["id"] == slide_id:
            return i, s
    return None, None


def _has_content(s: dict) -> bool:
    return bool(s["bullets"] or s["raw_text"].strip())


def _match_slide(prev: dict, slide_index: int, title: str):
    """Same slide in an earlier report: exact (case-insensitive) title match, else same position."""
    t = (title or "").strip().lower()
    if t:
        for s in prev["slides"]:
            if s["title"].strip().lower() == t and _has_content(s):
                return s
    if slide_index < len(prev["slides"]) and _has_content(prev["slides"][slide_index]):
        return prev["slides"][slide_index]
    return None


def history_entries(report: dict, slide_index: int, title: str) -> list:
    """Every earlier day that has a matching slide, oldest first: [(date, slide), ...]."""
    out = []
    for d in sorted(p.stem for p in DATA_DIR.glob("*.json") if p.stem < report["date"]):
        prev = load(d)
        m = _match_slide(prev, slide_index, title) if prev else None
        if m:
            out.append((d, m))
    return out


def select_history(entries: list, history: dict) -> list:
    """Apply the user's chosen mode/range to the available entries."""
    mode = (history or {}).get("mode", "latest")
    if mode == "off" or not entries:
        return []
    if mode == "range":
        lo, hi = history.get("from") or "", history.get("to") or "9999-12-31"
        return [e for e in entries if lo <= e[0] <= hi]
    return entries[-1:]


def image_dir(day: str) -> Path:
    date.fromisoformat(day)
    d = UPLOAD_DIR / day
    d.mkdir(parents=True, exist_ok=True)
    return d
