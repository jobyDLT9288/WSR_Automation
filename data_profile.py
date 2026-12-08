"""Exact statistics for an uploaded spreadsheet, computed in code.

Claude is poor at counting hundreds of rows, so for template mode it is given these figures (row counts, value
counts of low-variety columns, numeric totals, date ranges) and told to use them instead of recounting.
"""
import csv
import io
import re
from collections import Counter
from datetime import date, datetime, timedelta
from pathlib import Path

MAX_DISTINCT = 25
_ISO = re.compile(r"^\d{4}-\d{2}-\d{2}")
# Sheets that describe the workbook instead of holding data (matched case-insensitively): the README, and the Index,
# which data_index.py reads separately to learn what each other sheet is. They are never treated as data.
SKIP_SHEETS = {"readme", "index"}


def _rows_from_xlsx(data: bytes):
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)  # not read_only: see app._extract_text
    for ws in wb.worksheets:
        if ws.sheet_state != "visible" or ws.title.strip().lower() in SKIP_SHEETS:
            continue
        yield ws.title, [list(r) for r in ws.iter_rows(values_only=True)]


def _rows_from_csv(data: bytes):
    text = data.decode("utf-8-sig", errors="replace")
    yield "csv", [r for r in csv.reader(io.StringIO(text))]


def _num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.replace(",", ""))
        except ValueError:
            return None
    return None


def _fmt(x: float) -> str:
    return str(int(x)) if x == int(x) else f"{x:.2f}"


def _describe_column(name: str, values: list) -> str | None:
    vals = [v for v in values if v not in (None, "")]
    if not vals:
        return None
    nums = [_num(v) for v in vals]
    if all(n is not None for n in nums):
        return (f"  - {name}: numeric, n={len(nums)}, sum={_fmt(sum(nums))}, min={_fmt(min(nums))}, "
                f"max={_fmt(max(nums))}, mean={_fmt(sum(nums) / len(nums))}")
    if all(isinstance(v, (date, datetime)) or (isinstance(v, str) and _ISO.match(v)) for v in vals):
        days = Counter(str(v)[:10] for v in vals)
        s = sorted(days)
        line = f"  - {name}: dates from {s[0]} to {s[-1]} (n={len(vals)})"
        # exact counts per day (or per week for a long range): this is what trend charts are built from
        if len(days) <= 45:
            return line + ". Per day -> " + "; ".join(f"{d}: {days[d]}" for d in s)
        weeks = Counter()
        for d, n in days.items():
            try:
                day = date.fromisoformat(d)
            except ValueError:
                continue
            weeks[(day - timedelta(days=day.weekday())).isoformat()] += n
        return line + ". Per week (Monday start) -> " + "; ".join(f"{d}: {weeks[d]}" for d in sorted(weeks))
    counts = Counter(str(v).strip() for v in vals)
    if len(counts) <= MAX_DISTINCT:
        body = "; ".join(f"{k}: {c}" for k, c in counts.most_common())
        return f"  - {name}: {len(vals)} values. Counts -> {body}"
    return f"  - {name}: {len(vals)} values, {len(counts)} distinct (free text / identifiers)"


def profile(filename: str, data: bytes) -> str:
    """A text block of exact stats, or '' for file types that aren't tabular."""
    ext = Path(filename).suffix.lower()
    if ext == ".xlsx":
        sheets = _rows_from_xlsx(data)
    elif ext == ".csv":
        sheets = _rows_from_csv(data)
    else:
        return ""
    out = []
    for title, rows in sheets:
        rows = [r for r in rows if any(c not in (None, "") for c in r)]
        # the header is the first row with at least two filled cells: a one-cell instruction line above the data
        # (like "Paste the incident export here") is not a header
        h = next((i for i, r in enumerate(rows) if sum(c not in (None, "") for c in r) >= 2), None)
        if h is None or h + 1 >= len(rows):
            continue
        header = [str(c).strip() if c not in (None, "") else f"col{i + 1}" for i, c in enumerate(rows[h])]
        body = rows[h + 1:]
        out.append(f"Sheet '{title}': {len(body)} data rows, columns: {', '.join(header)}")
        for i, name in enumerate(header):
            line = _describe_column(name, [r[i] if i < len(r) else None for r in body])
            if line:
                out.append(line)
    return "\n".join(out)
