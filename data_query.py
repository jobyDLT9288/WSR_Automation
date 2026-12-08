"""Exact group-and-count queries over uploaded spreadsheets.

For a slide the user describes in words ("incidents per day, split by priority"), Claude does not do the arithmetic.
It writes a small query (which sheet, which columns, count/sum/mean, filters, date bucket) and this module runs it, so
every number on the new slide is computed by code, not estimated by a language model.

Query shape (all keys optional except x and measure):
    {"source": "file.xlsx", "sheet": "Page 1",
     "x": "Priority", "x_bucket": "none|day|week|month",
     "series": "State",                       # a second column to split by ('' for none)
     "measure": "count|sum|mean", "value": "Hours",
     "filters": [{"column": "State", "op": "eq|ne|in|contains|gte|lte|not_empty|is_empty", "value": "Resolved"}],
     "sort": "x|value_desc", "top_n": 0}
"""
import csv
import io
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

MAX_SERIES = 6


class QueryError(Exception):
    """The query can't be run on this data (unknown column, nothing left after filters, ...)."""


# ------------------------------------------------------------------ loading
def load_tables(path: Path) -> dict:
    """{sheet name: {"columns": [...], "rows": [{column: value}, ...]}} for an .xlsx or .csv file.

    The header is the first row with at least two non-empty cells (same rule as data_profile)."""
    return load_tables_bytes(path.read_bytes(), path.suffix.lower())


def load_tables_bytes(data: bytes, ext: str) -> dict:
    """Same as load_tables, for a file already in memory. `ext` is '.xlsx' or '.csv'."""
    if ext == ".xlsx":
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
        from data_profile import SKIP_SHEETS   # README and Index sheets are never data
        raw = {ws.title: [list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets
               if ws.sheet_state == "visible" and ws.title.strip().lower() not in SKIP_SHEETS}
    elif ext == ".csv":
        raw = {"csv": list(csv.reader(io.StringIO(data.decode("utf-8-sig", errors="replace"))))}
    else:
        return {}
    out = {}
    for title, rows in raw.items():
        rows = [r for r in rows if any(c not in (None, "") for c in r)]
        head_at = next((i for i, r in enumerate(rows) if sum(c not in (None, "") for c in r) >= 2), None)
        if head_at is None or head_at + 1 >= len(rows):
            continue
        cols = [str(c).strip() if c not in (None, "") else f"col{i + 1}" for i, c in enumerate(rows[head_at])]
        body = [{cols[i]: (r[i] if i < len(r) else None) for i in range(len(cols))} for r in rows[head_at + 1:]]
        out[title] = {"columns": cols, "rows": body}
    return out


# ------------------------------------------------------------------ value helpers
def _to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        s = v.strip()
        # (format, length of that format's text). Month-first is tried before day-first for 01/02/2026.
        for fmt, n in (("%Y-%m-%d %H:%M:%S", 19), ("%Y-%m-%dT%H:%M:%S", 19), ("%Y-%m-%d", 10),
                       ("%m/%d/%Y %H:%M:%S", 19), ("%m/%d/%Y", 10), ("%d/%m/%Y", 10)):
            try:
                return datetime.strptime(s[:n], fmt).date()
            except ValueError:
                continue
    return None


def _to_num(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except ValueError:
        return None


def _norm(v) -> str:
    return "" if v is None else str(v).strip()


def _match(value, op: str, target: str) -> bool:
    s, t = _norm(value), str(target).strip()
    if op == "is_empty":
        return s == ""
    if op == "not_empty":
        return s != ""
    if op == "eq":
        return s.lower() == t.lower() if _to_num(s) is None or _to_num(t) is None else _to_num(s) == _to_num(t)
    if op == "ne":
        return not _match(value, "eq", target)
    if op == "in":
        return s.lower() in {x.strip().lower() for x in t.split(",")}
    if op == "contains":
        return t.lower() in s.lower()
    if op in ("gte", "lte"):
        a, b = _to_date(value), _to_date(t)
        if a is not None and b is not None:
            return a >= b if op == "gte" else a <= b
        x, y = _to_num(value), _to_num(t)
        if x is not None and y is not None:
            return x >= y if op == "gte" else x <= y
        return False
    raise QueryError(f"Unknown filter operation '{op}'.")


def _col(columns: list[str], name: str) -> str:
    if not name:
        return ""
    for c in columns:
        if c.strip().lower() == str(name).strip().lower():
            return c
    raise QueryError(f"There is no column called '{name}'. Columns are: {', '.join(columns)}.")


def _bucket_label(d: date, bucket: str):
    """(sort key, label) for a date bucket."""
    if bucket == "day":
        return d, d.strftime("%b-%d")
    if bucket == "week":
        start = d - timedelta(days=d.weekday())          # weeks start on Monday
        return start, "Wk of " + start.strftime("%b-%d")
    return d.replace(day=1), d.strftime("%b %Y")         # month


# ------------------------------------------------------------------ running a query
def run_query(tables_by_file: dict, q: dict) -> dict:
    """tables_by_file: {file name: load_tables(...)}. Returns {"label","categories","series","rows_used",
    "rows_skipped","description"} or raises QueryError."""
    files = list(tables_by_file)
    if not files:
        raise QueryError("No spreadsheet data is available to query.")
    src = next((f for f in files if f.lower() == str(q.get("source", "")).strip().lower()), None)
    if src is None:
        if len(files) == 1 or not str(q.get("source", "")).strip():
            src = files[0]
        else:
            raise QueryError(f"Unknown file '{q.get('source')}'. Files are: {', '.join(files)}.")
    sheets = tables_by_file[src]
    if not sheets:
        raise QueryError(f"'{src}' has no table-like sheet to query.")
    sheet_name = next((s for s in sheets if s.lower() == str(q.get("sheet", "")).strip().lower()), None)
    if sheet_name is None:
        if len(sheets) == 1 or not str(q.get("sheet", "")).strip():
            sheet_name = next(iter(sheets))
        else:
            raise QueryError(f"Unknown sheet '{q.get('sheet')}' in {src}. Sheets are: {', '.join(sheets)}.")
    table = sheets[sheet_name]
    cols, rows = table["columns"], table["rows"]

    x = _col(cols, q.get("x", ""))
    if not x:
        raise QueryError("The query needs an 'x' column to group by.")
    series_col = _col(cols, q.get("series", ""))
    measure = q.get("measure", "count")
    value_col = _col(cols, q.get("value", "")) if measure != "count" else ""
    if measure in ("sum", "mean") and not value_col:
        raise QueryError(f"'{measure}' needs a numeric 'value' column.")
    bucket = q.get("x_bucket", "none")

    # filters
    for f in q.get("filters") or []:
        c, op, val = _col(cols, f.get("column", "")), f.get("op", "eq"), f.get("value", "")
        rows = [r for r in rows if _match(r.get(c), op, val)]
    if not rows:
        raise QueryError("No rows are left after applying the filters.")

    # group
    skipped = 0
    cells = defaultdict(lambda: defaultdict(list))     # x key -> series name -> [values]
    labels = {}
    for r in rows:
        if bucket in ("day", "week", "month"):
            d = _to_date(r.get(x))
            if d is None:
                skipped += 1
                continue
            key, label = _bucket_label(d, bucket)
        else:
            label = _norm(r.get(x)) or "(blank)"
            key = label
        labels[key] = label
        sname = (_norm(r.get(series_col)) or "(blank)") if series_col else (value_col or "Count")
        if measure == "count":
            cells[key][sname].append(1.0)
        else:
            n = _to_num(r.get(value_col))
            if n is None:
                skipped += 1
                continue
            cells[key][sname].append(n)
    if not cells:
        raise QueryError("Nothing could be grouped (the x column has no usable values).")

    # series: most common first, extra ones merged into 'Other'
    totals = Counter()
    for by_series in cells.values():
        for s, vals in by_series.items():
            totals[s] += len(vals)
    names = [s for s, _ in totals.most_common()]
    if len(names) > MAX_SERIES:
        keep = names[: MAX_SERIES - 1]
        for by_series in cells.values():
            other = [v for s in list(by_series) if s not in keep for v in by_series.pop(s)]
            if other:
                by_series["Other"] = other
        names = keep + ["Other"]

    def agg(vals):
        if not vals:
            return 0.0
        return float(sum(vals)) if measure in ("count", "sum") else sum(vals) / len(vals)

    keys = list(cells)
    if bucket in ("day", "week", "month"):
        keys.sort()                                     # chronological
    elif q.get("sort") == "value_desc":
        keys.sort(key=lambda k: -sum(agg(v) for v in cells[k].values()))
    else:
        keys.sort(key=lambda k: (_to_num(k) is None, _to_num(k) if _to_num(k) is not None else 0, str(k).lower()))
    top_n = int(q.get("top_n") or 0)
    if top_n > 0:
        keys = keys[:top_n]

    used = sum(len(v) for k in keys for v in cells[k].values())
    what = {"count": "Count of rows", "sum": f"Sum of {value_col}", "mean": f"Average of {value_col}"}[measure]
    desc = f"{what} in '{sheet_name}' ({src}), grouped by {x}" + (f" per {bucket}" if bucket in ("day", "week", "month") else "")
    if series_col:
        desc += f", split by {series_col}"
    if q.get("filters"):
        desc += "; filtered: " + ", ".join(f"{f.get('column')} {f.get('op')} {f.get('value')}".strip() for f in q["filters"])
    return {"label": str(q.get("label") or ""), "categories": [labels[k] for k in keys],
            "series": [{"name": s, "values": [agg(cells[k].get(s, [])) for k in keys]} for s in names],
            "rows_used": used, "rows_skipped": skipped, "description": desc}
