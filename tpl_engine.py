"""Read an existing .pptx as a list of editable elements, and write new values back IN PLACE.

Template mode never rebuilds slides: it changes the text of existing runs, the data of existing charts and the
cells of existing tables, so every font, colour, position and chart style of the template stays exactly as it is.

Element ids are "s<slide number>:<shape id>", e.g. "s2:7".

Plan shape (what gets applied):
    {"text":  {id: [[run text, ...], ...]},                    # paragraphs -> runs
     "chart": {id: {"categories": [str], "series": [{"name": str, "values": [number|None]}]}},
     "table": {id: [[cell text, ...], ...]}}                   # rows -> cells
"""
import copy
import hashlib
import io
import math
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.oxml.ns import qn

IN = 914400


# ------------------------------------------------------------------ reading
def file_hash(path: Path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()[:16]


def _walk(shapes):
    for sh in shapes:
        if sh.shape_type == 6:  # group: look inside
            yield from _walk(sh.shapes)
        else:
            yield sh


def _para_runs(p) -> list[str]:
    runs = [r.text for r in p.runs]
    if runs:
        return runs
    return [p.text] if p.text else []


def _chart_type(chart) -> str:
    return str(chart.chart_type).split(".")[-1].split(" ")[0]


def _series_name(se) -> str:
    """A series' name. python-pptx misses names stored as a literal <c:tx><c:v>…</c:v></c:tx>, so look there too."""
    name = se.name or ""
    if not name:
        literal = se._element.xpath("./c:tx/c:v/text()")
        if literal:
            name = str(literal[0])
    return name


def table_capacity(slide, shape, slide_height: int) -> int:
    """How many rows the table can hold: today's rows plus however many more fit before the next shape below it
    (or the bottom margin of the slide)."""
    tbl = shape.table
    cur = len(tbl.rows)
    row_h = int(tbl.rows[cur - 1].height or 0)
    if not row_h:
        return cur
    bottom = shape.top + sum(int(r.height) for r in tbl.rows)
    limit = slide_height - int(0.3 * IN)
    for other in _walk(slide.shapes):
        if other is shape or other.top is None or other.width is None:
            continue
        overlaps_x = other.left < shape.left + shape.width and other.left + other.width > shape.left
        if overlaps_x and other.top >= bottom - int(0.05 * IN):
            limit = min(limit, other.top - int(0.08 * IN))
    return cur + max(0, int((limit - bottom) / row_h))


def _element(n: int, sh, slide, slide_height: int):
    base = {"id": f"s{n}:{sh.shape_id}", "name": sh.name}
    if getattr(sh, "has_chart", False) and sh.has_chart:
        ch = sh.chart
        try:
            cats = [str(c) for c in ch.plots[0].categories]
            series = [{"name": _series_name(se), "values": [None if v is None else float(v) for v in se.values]}
                      for plot in ch.plots for se in plot.series]
        except Exception:
            return None  # an XY/bubble chart or something we can't read: leave it untouched
        return {**base, "kind": "chart", "chart_type": _chart_type(ch), "categories": cats, "series": series}
    if getattr(sh, "has_table", False) and sh.has_table:
        return {**base, "kind": "table", "rows": [[c.text for c in row.cells] for row in sh.table.rows],
                "max_rows": table_capacity(slide, sh, slide_height)}
    if sh.has_text_frame and sh.text_frame.text.strip():
        return {**base, "kind": "text", "paragraphs": [_para_runs(p) for p in sh.text_frame.paragraphs]}
    return None


def inventory(prs) -> list[dict]:
    """[{"slide": 1, "elements": [...]}, ...] for every slide, in reading order (top to bottom, left to right)."""
    out = []
    for n, slide in enumerate(prs.slides, 1):
        shapes = sorted(_walk(slide.shapes), key=lambda s: (s.top or 0, s.left or 0))
        els = [e for e in (_element(n, sh, slide, prs.slide_height) for sh in shapes) if e]
        out.append({"slide": n, "elements": els})
    return out


def element_map(inv: list[dict]) -> dict:
    return {e["id"]: e for s in inv for e in s["elements"]}


# ------------------------------------------------------------------ writing
def _clean(text) -> str:
    return str(text).replace("\r", " ").replace("\n", " ")


def _set_runs(p, runs: list[str]):
    runs = [_clean(r) for r in runs] or [""]
    existing = p.runs
    if len(existing) == len(runs):
        for r, t in zip(existing, runs):
            r.text = t
    elif existing:  # run structure differs: keep the first run's look, put everything in it
        existing[0].text = "".join(runs)
        for r in existing[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.text = "".join(runs)


def set_paragraphs(shape, paragraphs: list[list[str]]):
    tf = shape.text_frame
    paras = list(tf.paragraphs)
    while len(paras) > len(paragraphs) and len(paras) > 1:
        paras[-1]._p.getparent().remove(paras[-1]._p)
        paras.pop()
    while len(paras) < len(paragraphs):
        paras[-1]._p.addnext(copy.deepcopy(paras[-1]._p))  # same formatting as the last paragraph
        paras = list(tf.paragraphs)
    for p, runs in zip(paras, paragraphs):
        _set_runs(p, runs)


def _number_format(chart) -> str:
    try:
        found = chart._chartSpace.xpath(".//c:val//c:formatCode")
        if found and found[0].text:
            return found[0].text
    except Exception:
        pass
    return "General"


def set_chart(shape, spec: dict):
    """Swap a chart's data; python-pptx keeps the series formatting (colours, labels, axes)."""
    cats, series = spec["categories"], spec["series"]
    if not cats or not series:
        raise ValueError("chart needs categories and series")
    existing = [_series_name(se) for plot in shape.chart.plots for se in plot.series]
    data = CategoryChartData(number_format=_number_format(shape.chart))
    data.categories = [str(c) for c in cats]
    for i, s in enumerate(series):
        vals = s["values"]
        if len(vals) != len(cats):
            raise ValueError(f"series '{s.get('name')}' has {len(vals)} values for {len(cats)} categories")
        name = str(s.get("name") or "") or (existing[i] if i < len(existing) else "")  # blank -> keep the legend name
        data.add_series(name, [None if v is None else float(v) for v in vals])
    shape.chart.replace_data(data)


def _set_cell(cell, text: str):
    tf = cell.text_frame
    paras = tf.paragraphs
    for p in paras[1:]:
        p._p.getparent().remove(p._p)
    p = paras[0]
    runs = p.runs
    text = _clean(text)
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        return
    run = p.add_run()
    run.text = text
    epr = p._p.find(qn("a:endParaRPr"))  # an empty cell keeps its look in endParaRPr: reuse it for the new run
    if epr is not None:
        rpr = copy.deepcopy(epr)
        rpr.tag = qn("a:rPr")
        old = run._r.find(qn("a:rPr"))
        if old is not None:
            run._r.remove(old)
        run._r.insert(0, rpr)


def set_table(shape, slide, rows: list[list[str]], slide_height: int, warnings: list, label: str):
    """Write cell text; add rows (copies of the last row) or drop trailing rows so the row count matches,
    as long as the table still fits above whatever sits below it on the slide."""
    tbl = shape.table
    want = len(rows)
    if want == 0:
        return
    capacity = table_capacity(slide, shape, slide_height)
    if want > capacity:
        warnings.append(f"{label}: only {capacity} of {want} rows fit on the slide without covering other content; "
                        "the rest were left out. Shorten or merge rows to keep them all.")
        rows, want = rows[:capacity], capacity
    while len(tbl._tbl.tr_lst) < want:
        last = tbl._tbl.tr_lst[-1]
        last.addnext(copy.deepcopy(last))
    while len(tbl._tbl.tr_lst) > want and len(tbl._tbl.tr_lst) > 1:
        tbl._tbl.remove(tbl._tbl.tr_lst[-1])
    shape.height = sum(int(r.height) for r in tbl.rows)
    for r_idx, vals in enumerate(rows):
        for cell, v in zip(tbl.rows[r_idx].cells, vals):
            _set_cell(cell, v)


def _shape_index(slide) -> dict:
    return {sh.shape_id: sh for sh in _walk(slide.shapes)}


def apply(prs, plan: dict) -> list[str]:
    """Apply a plan to an open presentation. Returns human-readable warnings (items that could not be applied)."""
    warnings: list[str] = []
    slides = list(prs.slides)
    cache: dict[int, dict] = {}

    def find(el_id: str):
        try:
            n, sid = el_id[1:].split(":")
            n, sid = int(n), int(sid)
            if n not in cache:
                cache[n] = _shape_index(slides[n - 1])
            return n, cache[n].get(sid)
        except (ValueError, IndexError):
            return None, None

    for kind in ("text", "chart", "table"):
        for el_id, value in (plan.get(kind) or {}).items():
            n, sh = find(el_id)
            if sh is None:
                warnings.append(f"{el_id}: shape not found in the template; skipped.")
                continue
            label = f"Slide {n} '{sh.name}'"
            try:
                if kind == "text":
                    set_paragraphs(sh, value)
                elif kind == "chart":
                    set_chart(sh, value)
                else:
                    set_table(sh, slides[n - 1], value, prs.slide_height, warnings, label)
            except Exception as e:  # keep going: one bad element must not lose the whole deck
                warnings.append(f"{label}: could not be updated ({e}); the template's original value was kept.")
    return warnings


PAGE_NUMBER_NAMES = {"page number", "slide number"}


def renumber_pages(prs):
    """Make shapes named 'Page number' / 'Slide number' (plain digits) count 1, 2, 3... in the final order."""
    for n, slide in enumerate(prs.slides, 1):
        for sh in _walk(slide.shapes):
            if sh.name.strip().lower() in PAGE_NUMBER_NAMES and sh.has_text_frame and sh.text_frame.text.strip().isdigit():
                for p in sh.text_frame.paragraphs:
                    if p.runs:
                        _set_runs(p, [str(n)])
                        break


def restructure(prs, removed: set[int], n_original: int, anchors: list):
    """Drop the slides numbered in `removed` and put the slides appended after the original `n_original` where the
    user wanted them. anchors[k] is the ORIGINAL slide number new slide k goes after, or None for the end."""
    ids = prs.slides._sldIdLst
    items = list(ids)
    seq = [("o", i) for i in range(1, n_original + 1)]
    tail = []
    for k, anchor in enumerate(anchors):
        if anchor is None or not 1 <= anchor <= n_original:
            tail.append(("n", k))
            continue
        # after the anchor slide and after any new slides already placed there, so they keep the user's order
        pos = max(j for j, (t, v) in enumerate(seq) if (t == "o" and v == anchor) or (t == "n" and anchors[v] == anchor))
        seq.insert(pos + 1, ("n", k))
    seq += tail
    keep = [(t, v) for t, v in seq if not (t == "o" and v in removed)]
    if not keep:
        raise ValueError("Every slide was removed. Keep at least one slide.")
    for el in items:
        ids.remove(el)
    for i in removed:
        if 1 <= i <= n_original:
            prs.part.drop_rel(items[i - 1].rId)     # the slide's parts are not saved once unreferenced
    for t, v in keep:
        ids.append(items[v - 1] if t == "o" else items[n_original + v])


def build(template_path: Path, plan: dict, structure: dict | None = None, day: str | None = None):
    """Open the template, apply the plan, then (optionally) drop slides and add new ones.

    structure = {"removed": [slide numbers], "added": [{"after": slide number|None, "slide": {title, headline,
    bullets, chart, images}}]}.  Returns (BytesIO of the new deck, warnings)."""
    import pptx_builder   # local import: pptx_builder pulls in the whole slide-building stack
    prs = Presentation(template_path)
    warnings = apply(prs, plan)
    if structure:
        removed = {int(i) for i in structure.get("removed") or []}
        added = structure.get("added") or []
        n_original = len(prs.slides)
        if added:
            pptx_builder.append_slides(prs, [a["slide"] for a in added], day or "")
        restructure(prs, removed, n_original, [a.get("after") for a in added])
        renumber_pages(prs)
    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out, warnings


def validate_plan(plan: dict, elements: dict) -> dict:
    """Keep only well-formed entries that point at elements of the right kind. Returns a clean plan."""
    clean = {"text": {}, "chart": {}, "table": {}}
    for el_id, paras in (plan.get("text") or {}).items():
        el = elements.get(el_id)
        if el and el["kind"] == "text" and isinstance(paras, list) and paras \
                and all(isinstance(p, list) and all(isinstance(r, str) for r in p) for p in paras):
            clean["text"][el_id] = paras
    for el_id, spec in (plan.get("chart") or {}).items():
        el = elements.get(el_id)
        if not (el and el["kind"] == "chart" and isinstance(spec, dict)):
            continue
        cats, series = spec.get("categories"), spec.get("series")
        if not (isinstance(cats, list) and cats and isinstance(series, list) and series):
            continue
        ok, out_series = True, []
        for s in series:
            vals = s.get("values") if isinstance(s, dict) else None
            if not isinstance(vals, list) or len(vals) != len(cats):
                ok = False
                break
            try:
                vals = [None if v is None else float(v) for v in vals]
            except (TypeError, ValueError):
                ok = False
                break
            if any(v is not None and not math.isfinite(v) for v in vals):
                ok = False
                break
            out_series.append({"name": str(s.get("name") or ""), "values": vals})  # blank: set_chart keeps the template's name
        if ok:
            clean["chart"][el_id] = {"categories": [str(c) for c in cats], "series": out_series}
    for el_id, rows in (plan.get("table") or {}).items():
        el = elements.get(el_id)
        if el and el["kind"] == "table" and isinstance(rows, list) and rows \
                and all(isinstance(r, list) and all(isinstance(c, str) for c in r) for r in rows):
            clean["table"][el_id] = rows
    return clean
