"""Reads the Index sheet of a data-feed workbook.

The first sheet of the weekly workbook is an Index: one row per sheet, saying what data that sheet holds, e.g.

    Sheet no. | Sheet name      | What it contains                     | Notes for the generator
    2         | Incidents       | Incident export, one row per incident | Created = date raised ...
    3         | Change Requests | Change request export                 |

The app reads it so that Claude knows what every sheet is before it works out the deck's numbers, and so the user is
warned when the Index and the real sheets disagree (a sheet that is missing, or one nobody described).
Sheets are matched by NAME (case-insensitive); the numbers are only a guide for people.
"""
import io

from openpyxl import load_workbook

import data_query
from data_profile import SKIP_SHEETS


def _col(headers: list[str], *needles) -> int | None:
    for i, h in enumerate(headers):
        if any(n in h for n in needles):
            return i
    return None


def read_index(data: bytes) -> dict | None:
    """Parse the Index sheet of an .xlsx. Returns None when the workbook has no Index sheet, else
    {"entries": [{"no", "name", "about", "notes", "exists", "rows"}], "warnings": [...], "notes": [...], "block": str}."""
    wb = load_workbook(io.BytesIO(data), data_only=True)
    ws = next((w for w in wb.worksheets if w.title.strip().lower() == "index"), None)
    if ws is None:
        return None
    rows = [list(r) for r in ws.iter_rows(values_only=True) if any(c not in (None, "") for c in r)]
    head_at = next((i for i, r in enumerate(rows) if sum(c not in (None, "") for c in r) >= 2), None)
    if head_at is None:
        return {"entries": [], "warnings": ["The Index sheet is empty."], "notes": [], "block": ""}
    headers = [str(c).strip().lower() if c not in (None, "") else "" for c in rows[head_at]]
    name_i = _col(headers, "name")
    if name_i is None:
        return {"entries": [], "warnings": ["The Index sheet needs a 'Sheet name' column."], "notes": [], "block": ""}
    no_i = _col(headers, "no.", "number", "#")
    about_i = _col(headers, "contain", "descr", "what")
    notes_i = _col(headers, "note", "instruction")

    def cell(r, i):
        return "" if i is None or i >= len(r) or r[i] in (None, "") else str(r[i]).strip()

    visible = {w.title.strip().lower(): w.title for w in wb.worksheets if w.sheet_state == "visible"}
    tables = data_query.load_tables_bytes(data, ".xlsx")                  # data sheets that actually have rows
    row_counts = {name.strip().lower(): len(t["rows"]) for name, t in tables.items()}

    entries, listed = [], set()
    for r in rows[head_at + 1:]:
        name = cell(r, name_i)
        if not name:
            continue
        key = name.lower()
        if key in SKIP_SHEETS:                   # the Index describing itself / the README: nothing to tell Claude
            listed.add(key)
            continue
        listed.add(key)
        entries.append({"no": cell(r, no_i), "name": visible.get(key, name), "about": cell(r, about_i),
                        "notes": cell(r, notes_i), "exists": key in visible, "rows": row_counts.get(key, 0)})

    warnings, notes = [], []
    for e in entries:
        if not e["exists"]:
            warnings.append(f"The Index lists “{e['name']}”, but the file has no sheet with that name.")
        elif e["rows"] == 0:
            notes.append(f"“{e['name']}” is empty, so there is no data from it this time.")
    for key, actual in visible.items():
        if key not in listed and key not in SKIP_SHEETS:
            warnings.append(f"The sheet “{actual}” isn't in the Index, so it is known only by its name. "
                            "Add a row to the Index saying what it holds.")
            entries.append({"no": "", "name": actual, "about": "", "notes": "", "exists": True,
                            "rows": row_counts.get(key, 0), "unlisted": True})
    return {"entries": entries, "warnings": warnings, "notes": notes, "block": index_block(entries)}


def index_block(entries: list[dict]) -> str:
    """The Index as text for Claude: what each sheet holds, how many data rows it has, and the owner's notes."""
    if not entries:
        return ""
    lines = ["INDEX of this workbook (written by the data owner; it says what each sheet holds):"]
    for e in entries:
        label = f"Sheet {e['no']} " if e["no"] else "Sheet "
        size = ("sheet not found in the file" if not e["exists"]
                else "empty this time" if e["rows"] == 0 else f"{e['rows']} data rows")
        line = f"- {label}“{e['name']}” ({size}): " + (e["about"] or "(no description given)")
        if e.get("unlisted"):
            line = f"- Sheet “{e['name']}” ({size}): NOT LISTED in the index, known only by its name"
        if e["notes"]:
            line += f"  NOTES FROM THE OWNER: {e['notes']}"
        lines.append(line)
    return "\n".join(lines)
