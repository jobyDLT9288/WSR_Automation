import io
import json
import shutil
import uuid
from datetime import date, datetime
from pathlib import Path

import anthropic
from dotenv import load_dotenv
from flask import Flask, abort, jsonify, render_template, request, send_file, send_from_directory
from PIL import Image
from pptx import Presentation
from werkzeug.utils import secure_filename

load_dotenv()

import charts  # noqa: E402
import claude_service  # noqa: E402  (after load_dotenv so env vars are set)
import data_profile  # noqa: E402
import pptx_builder  # noqa: E402
import tpl_engine  # noqa: E402
import storage  # noqa: E402
import style_spec  # noqa: E402

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 30 * 1024 * 1024
pptx_builder.ensure_default_template()

IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif", ".webp"}


# ---------- helpers ----------
def _day() -> str:
    d = request.args.get("date") or storage.today()
    try:
        date.fromisoformat(d)
    except ValueError:
        abort(400, "Invalid date")
    return d


def _slide(report, slide_id):
    i, s = storage.find_slide(report, slide_id)
    if s is None:
        abort(404, "Slide not found")
    return i, s


def _claude_error(e: Exception):
    """Turn a failed Claude call into a (json response, status) pair, or None if it isn't one of ours."""
    if isinstance(e, anthropic.AuthenticationError):
        return jsonify(error=f"The server at {claude_service.client().base_url} rejected the key (401). "
                             "Check ANTHROPIC_API_KEY / ANTHROPIC_BASE_URL in .env, then restart."), 401
    if isinstance(e, anthropic.RateLimitError):
        return jsonify(error="Rate limited by the Claude API. Wait a moment and retry."), 429
    if isinstance(e, anthropic.APIConnectionError):
        return jsonify(error="Could not reach the Claude API. Check your network."), 502
    if isinstance(e, anthropic.APIStatusError):
        return jsonify(error=f"Claude API error ({e.status_code}): {e.message}"), 502
    if isinstance(e, RuntimeError):
        return jsonify(error=str(e)), 502
    if isinstance(e, TypeError) and "authentication" in str(e).lower():  # SDK: no credentials configured at all
        return jsonify(error="No ANTHROPIC_API_KEY found. Put it in a .env file next to app.py and restart."), 401
    return None


def _save_image(day: str, f) -> str:
    """Validate an uploaded image and store it under uploads/<day>/. Returns the stored file name."""
    ext = Path(f.filename).suffix.lower()
    if ext not in IMAGE_EXT:
        abort(400, "Images must be png, jpg, gif or webp")
    data = f.read()
    try:
        Image.open(io.BytesIO(data)).verify()
    except Exception:
        abort(400, "That file is not a valid image")
    name = f"{uuid.uuid4().hex[:10]}{ext}"
    (storage.image_dir(day) / name).write_bytes(data)
    return name


def _extract_text(filename: str, data: bytes) -> str:
    ext = Path(filename).suffix.lower()
    if ext in {".txt", ".md", ".csv", ".json", ".log"}:
        return data.decode("utf-8-sig", errors="replace")  # -sig drops the BOM Excel adds to CSVs
    if ext == ".docx":
        import docx
        d = docx.Document(io.BytesIO(data))
        lines = [p.text for p in d.paragraphs if p.text.strip()]
        for t in d.tables:
            for row in t.rows:
                lines.append(" | ".join(c.text.strip() for c in row.cells))
        return "\n".join(lines)
    if ext == ".xlsx":
        import openpyxl
        # Not read_only: that mode trusts the sheet's declared size, and some exporters declare "A1",
        # which silently truncates the sheet to one cell.
        values = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
        formulas = openpyxl.load_workbook(io.BytesIO(data), data_only=False)  # for never-calculated formulas
        out = []
        for ws in values.worksheets:
            if ws.sheet_state != "visible":
                continue
            fws = formulas[ws.title]
            lines = []
            for row in ws.iter_rows():
                cells = []
                for c in row:
                    v = c.value
                    if v is None:  # formula with no cached result: show the formula instead of a blank
                        f = fws[c.coordinate].value
                        v = f if isinstance(f, str) and f.startswith("=") else None
                    cells.append("" if v is None else str(v))
                if any(cells):
                    lines.append(" | ".join(cells).rstrip(" |"))
            if lines:
                out.append(f"## Sheet: {ws.title}")
                out += lines
        return "\n".join(out)
    if ext == ".pdf":
        from pypdf import PdfReader
        return "\n".join((pg.extract_text() or "") for pg in PdfReader(io.BytesIO(data)).pages)
    abort(400, f"Unsupported file type: {ext or 'unknown'}")


# ---------- pages ----------
@app.get("/")
def index():
    return render_template("index.html")


@app.get("/uploads/<day>/<path:filename>")
def uploads(day, filename):
    try:
        date.fromisoformat(day)
    except ValueError:
        abort(404)
    return send_from_directory(storage.UPLOAD_DIR / day, filename)


# ---------- report / slides ----------
@app.get("/api/report")
def get_report():
    day = _day()
    report = storage.get_or_create(day)
    prev = storage.previous_report(day)
    return jsonify({"report": report, "previous_date": prev["date"] if prev else None,
                    "templates": pptx_builder.list_templates()})


@app.put("/api/report")
def update_report():
    day = _day()
    report = storage.get_or_create(day)
    body = request.json or {}
    report["title"] = body.get("title", report["title"])
    report["period"] = str(body.get("period", report.get("period", ""))).strip()
    storage.save(report)
    return jsonify(ok=True)


@app.post("/api/reset")
def reset_report():
    """Start the day's report over: one blank slide. The old report and its images are moved to a _trash
    folder (data/_trash, uploads/_trash), not deleted, so a mistaken click can be undone by hand.
    The report title and reporting period are kept."""
    day = _day()
    report = storage.get_or_create(day)
    stamp = f"{day}_{datetime.now().strftime('%H%M%S')}"
    trash = storage.DATA_DIR / "_trash"
    trash.mkdir(exist_ok=True)
    (trash / f"{stamp}.json").write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    images = storage.UPLOAD_DIR / day
    if images.exists():
        (storage.UPLOAD_DIR / "_trash").mkdir(exist_ok=True)
        shutil.move(str(images), str(storage.UPLOAD_DIR / "_trash" / stamp))
    report["slides"] = [storage.new_slide()]
    storage.save(report)
    return jsonify(report=report)


@app.post("/api/slides")
def add_slide():
    day = _day()
    report = storage.get_or_create(day)
    s = storage.new_slide()
    report["slides"].append(s)
    storage.save(report)
    return jsonify(s)


@app.delete("/api/slides/<sid>")
def delete_slide(sid):
    day = _day()
    report = storage.get_or_create(day)
    i, _ = _slide(report, sid)
    if len(report["slides"]) == 1:
        abort(400, "A report needs at least one slide")
    report["slides"].pop(i)
    storage.save(report)
    return jsonify(ok=True)


@app.put("/api/slides/<sid>")
def update_slide(sid):
    day = _day()
    report = storage.get_or_create(day)
    _, s = _slide(report, sid)
    body = request.json or {}
    if "title" in body:
        s["title"] = body["title"]
    if "raw_text" in body:
        s["raw_text"] = body["raw_text"]
    if "bullets" in body:
        s["bullets"] = [b for b in body["bullets"] if b.strip()]
    if "headline" in body:
        s["headline"] = str(body["headline"]).strip()
    if "history" in body:
        h = body["history"] or {}
        mode = h.get("mode") if h.get("mode") in {"off", "latest", "range"} else "latest"
        dates = {"from": h.get("from") or None, "to": h.get("to") or None}
        for k, v in dates.items():
            if v is not None:
                try:
                    date.fromisoformat(v)
                except ValueError:
                    abort(400, f"Invalid {k} date")
        s["history"] = {"mode": mode, **dates}
    if "style_spec" in body and s["style_ref"] and s["style_ref"]["spec"]:
        # the user adjusting what Claude read from the image (e.g. layout, bullet style)
        current = s["style_ref"]["spec"]
        s["style_ref"]["spec"] = style_spec.validate(body["style_spec"] or {}, base=current) or current
    if "image_descriptions" in body:  # {file: description}
        for im in s["images"]:
            if im["file"] in body["image_descriptions"]:
                im["description"] = body["image_descriptions"][im["file"]]
    storage.save(report)
    return jsonify(ok=True)


@app.post("/api/slides/<sid>/extract")
def extract(sid):
    """Upload a document; returns its text (client appends it to the data box)."""
    f = request.files.get("file")
    if not f:
        abort(400, "No file")
    text = _extract_text(f.filename, f.read())
    # lines that are not "## Sheet:" headings; if the file yields almost nothing, tell the user
    body = [l for l in text.splitlines() if l.strip() and not l.startswith("## Sheet:")]
    warning = None
    if len(body) < 2 and Path(f.filename).suffix.lower() in {".xlsx", ".csv"}:
        warning = (f"Only {len(body)} row(s) were read from {f.filename}. "
                   "Check the file has data on a visible sheet (not just a header).")
    elif not text.strip():
        warning = f"No text could be read from {f.filename}."
    return jsonify(text=text, warning=warning)


@app.post("/api/slides/<sid>/images")
def upload_image(sid):
    day = _day()
    report = storage.get_or_create(day)
    _, s = _slide(report, sid)
    f = request.files.get("file")
    if not f:
        abort(400, "No file")
    im = {"file": _save_image(day, f), "description": request.form.get("description", "")}
    s["images"].append(im)
    storage.save(report)
    return jsonify(im)


# ---------- style reference ----------
def _analyze_style_ref(report, s):
    """Run Claude's style analysis on the slide's reference image. Returns an error message or None."""
    try:
        s["style_ref"]["spec"] = claude_service.analyze_style(report["date"], s["style_ref"]["file"])
    except Exception as e:
        mapped = _claude_error(e)
        if mapped is None:
            raise
        s["style_ref"]["spec"] = None
        return mapped[0].get_json()["error"]
    return None


@app.post("/api/slides/<sid>/style-ref")
def upload_style_ref(sid):
    """Upload a reference image for this slide; Claude reads its style. The image is kept even if the
    analysis fails (the client shows the error and a Retry button)."""
    day = _day()
    report = storage.get_or_create(day)
    _, s = _slide(report, sid)
    f = request.files.get("file")
    if not f:
        abort(400, "No file")
    name = _save_image(day, f)
    if s["style_ref"]:
        (storage.image_dir(day) / Path(s["style_ref"]["file"]).name).unlink(missing_ok=True)
    s["style_ref"] = {"file": name, "spec": None}
    error = _analyze_style_ref(report, s)
    storage.save(report)
    return jsonify(style_ref=s["style_ref"], error=error)


@app.post("/api/slides/<sid>/style-ref/analyze")
def reanalyze_style_ref(sid):
    report = storage.get_or_create(_day())
    _, s = _slide(report, sid)
    if not s["style_ref"]:
        abort(400, "Upload a reference image first.")
    error = _analyze_style_ref(report, s)
    storage.save(report)
    return jsonify(style_ref=s["style_ref"], error=error)


@app.delete("/api/slides/<sid>/style-ref")
def delete_style_ref(sid):
    day = _day()
    report = storage.get_or_create(day)
    _, s = _slide(report, sid)
    if s["style_ref"]:
        (storage.image_dir(day) / Path(s["style_ref"]["file"]).name).unlink(missing_ok=True)
    s["style_ref"] = None
    storage.save(report)
    return jsonify(ok=True)


@app.delete("/api/slides/<sid>/images/<name>")
def delete_image(sid, name):
    day = _day()
    report = storage.get_or_create(day)
    _, s = _slide(report, sid)
    s["images"] = [im for im in s["images"] if im["file"] != name]
    (storage.image_dir(day) / Path(name).name).unlink(missing_ok=True)
    storage.save(report)
    return jsonify(ok=True)


# ---------- Claude ----------
@app.post("/api/slides/<sid>/chat")
def chat(sid):
    """Empty `message` = compile first draft; otherwise a live chat turn."""
    day = _day()
    report = storage.get_or_create(day)
    idx, s = _slide(report, sid)
    body = request.json or {}
    message = (body.get("message") or "").strip() or None
    if message is None and not (s["raw_text"].strip() or s["images"]):
        abort(400, "Enter some data or add an image first.")
    if message is None and s["chat"]:
        # Re-compiling a slide that already has a conversation: the request must still end with a user turn.
        message = "The slide data or settings may have changed. Please recompile the slide points from the current material."
    try:
        result = claude_service.chat(report, idx, s, message)
    except Exception as e:
        mapped = _claude_error(e)
        if mapped is None:
            raise
        return mapped

    reply = result["reply"]
    chart = charts.validate(result["chart"]) if s["chart_decision"] != "no" else None
    if result["chart"] and s["chart_decision"] != "no" and chart is None:
        reply += "\n(I tried to build a chart but the numbers weren't usable. Tell me which values to chart and I'll retry.)"
    if chart:
        s["chart"], s["chart_decision"], s["chart_suggestion"] = chart, "yes", ""
    elif s["chart_decision"] is None and not s["chart"]:
        s["chart_suggestion"] = result["chart_suggestion"]  # offer shown until the user decides
    # (an existing chart is kept if Claude returns none; the user removes it with the button)

    if message:
        s["chat"].append({"role": "user", "content": message, "raw": None})
    s["chat"].append({"role": "assistant", "content": reply, "raw": result["raw"]})
    s["bullets"] = result["bullets"]
    if result["headline"]:
        s["headline"] = result["headline"]
    s["accepted"] = False  # content changed; user must re-confirm
    storage.save(report)
    return jsonify(reply=reply, headline=s["headline"], bullets=s["bullets"], chart=s["chart"],
                   chart_suggestion=s["chart_suggestion"], chart_decision=s["chart_decision"])


@app.post("/api/slides/<sid>/clear")
def clear_responses(sid):
    """Wipe everything Claude produced for this slide; keep what the user entered."""
    report = storage.get_or_create(_day())
    _, s = _slide(report, sid)
    s.update(chat=[], bullets=[], headline="", accepted=False, chart=None, chart_decision=None, chart_suggestion="")
    storage.save(report)
    return jsonify(ok=True)


@app.post("/api/slides/<sid>/chart-decision")
def chart_decision(sid):
    """User answers Claude's 'include a visualization?' question. 'no' also clears any chart."""
    report = storage.get_or_create(_day())
    _, s = _slide(report, sid)
    decision = (request.json or {}).get("decision")
    if decision not in {"yes", "no"}:
        abort(400, "decision must be 'yes' or 'no'")
    s["chart_decision"], s["chart_suggestion"] = decision, ""
    if decision == "no":
        s["chart"] = None
    storage.save(report)
    return jsonify(ok=True)


@app.post("/api/slides/<sid>/accept")
def accept(sid):
    day = _day()
    report = storage.get_or_create(day)
    _, s = _slide(report, sid)
    bullets = (request.json or {}).get("bullets")
    if bullets is not None:
        s["bullets"] = [b for b in bullets if b.strip()]
    if not s["bullets"]:
        abort(400, "Nothing to accept yet - compile with Claude first.")
    s["accepted"] = True
    storage.save(report)
    return jsonify(ok=True)


@app.get("/api/slides/<sid>/history")
def history(sid):
    """Earlier days that have a matching slide, and which of them Claude will currently use."""
    report = storage.get_or_create(_day())
    idx, s = _slide(report, sid)
    entries = storage.history_entries(report, idx, s["title"])
    used = {d for d, _ in storage.select_history(entries, s["history"])}
    return jsonify(dates=[d for d, _ in entries], used=sorted(used), history=s["history"])


# ---------- template mode ----------
# A pre-built deck is analysed once (what data is on each slide). Each period the user uploads one data file; Claude
# supplies new values for the data-driven elements and tpl_engine writes them into the template in place.
def _template_path(name: str) -> Path:
    if name not in pptx_builder.list_templates():
        abort(404, "Template not found")
    return pptx_builder.TEMPLATE_DIR / name


def _analysis_path(name: str) -> Path:
    return pptx_builder.TEMPLATE_DIR / f"{name}.analysis.json"


def _load_analysis(name: str):
    p = _analysis_path(name)
    if not p.exists():
        return None
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except ValueError:
        return None


def _analysis_status(name: str) -> str:
    stored = _load_analysis(name)
    if not stored:
        return "none"
    return "ready" if stored.get("hash") == tpl_engine.file_hash(pptx_builder.TEMPLATE_DIR / name) else "stale"


@app.get("/api/templates")
def list_templates_api():
    out = []
    for name in pptx_builder.list_templates():
        stored = _load_analysis(name) if _analysis_status(name) != "none" else None
        out.append({"name": name, "analysis": _analysis_status(name),
                    "slides": len(stored["analysis"]["slides"]) if stored else None})
    return jsonify(templates=out)


@app.post("/api/templates")
def upload_template():
    f = request.files.get("file")
    if not f:
        abort(400, "No file")
    name = secure_filename(f.filename or "")
    if not name.lower().endswith(".pptx"):
        abort(400, "Templates must be .pptx files")
    dest = pptx_builder.TEMPLATE_DIR / name
    if dest.exists():
        abort(409, f"A template called {name} already exists. Rename your file, or remove the old one from ppt_templates/.")
    data = f.read()
    try:
        Presentation(io.BytesIO(data))
    except Exception:
        abort(400, "That file is not a valid .pptx")
    dest.write_bytes(data)
    return jsonify(name=name)


@app.get("/api/templates/<name>/analysis")
def get_template_analysis(name):
    _template_path(name)
    stored = _load_analysis(name)
    return jsonify(status=_analysis_status(name), analysis=stored["analysis"] if stored else None,
                   analyzed_at=stored.get("analyzed_at") if stored else None)


@app.post("/api/templates/<name>/analyze")
def analyze_template(name):
    """Have Claude read the template slide by slide and list the data each one holds."""
    path = _template_path(name)
    inv = tpl_engine.inventory(Presentation(path))
    try:
        analysis = claude_service.analyze_template(inv)
    except Exception as e:
        mapped = _claude_error(e)
        if mapped is None:
            raise
        return mapped
    stored = {"hash": tpl_engine.file_hash(path), "analyzed_at": datetime.now().isoformat(timespec="seconds"),
              "analysis": analysis}
    _analysis_path(name).write_text(json.dumps(stored, indent=2, ensure_ascii=False), encoding="utf-8")
    return jsonify(status="ready", analysis=analysis, analyzed_at=stored["analyzed_at"])


def _run_path(day: str) -> Path:
    d = storage.DATA_DIR / "_template_runs"   # underscore folder: never mistaken for a daily report
    d.mkdir(exist_ok=True)
    date.fromisoformat(day)
    return d / f"{day}.json"


def _load_run(day: str) -> dict:
    p = _run_path(day)
    if p.exists():
        return json.loads(p.read_text(encoding="utf-8"))
    return {"date": day, "template": None, "files": [], "period": "", "notes": "", "plan": None,
            "not_found": [], "summary": "", "warnings": []}


def _save_run(run: dict):
    _run_path(run["date"]).write_text(json.dumps(run, indent=2, ensure_ascii=False), encoding="utf-8")


def _old_value(el: dict):
    return {"text": el.get("paragraphs"), "table": el.get("rows"),
            "chart": {"categories": el.get("categories"), "series": el.get("series")}}[el["kind"]]


def _review(run: dict):
    """Old vs new for every element the plan changes, plus the items Claude had no data for."""
    if not run["template"] or run["plan"] is None or run["template"] not in pptx_builder.list_templates():
        return None
    inv = tpl_engine.inventory(Presentation(pptx_builder.TEMPLATE_DIR / run["template"]))
    stored = _load_analysis(run["template"])
    topics = {s["slide"]: s["topic"] for s in stored["analysis"]["slides"]} if stored else {}
    missing = {n["id"]: n["what"] for n in run["not_found"]}
    slides = []
    for s in inv:
        items = []
        for e in s["elements"]:
            new = (run["plan"].get(e["kind"]) or {}).get(e["id"])
            if new is not None:
                items.append({"id": e["id"], "kind": e["kind"], "name": e["name"], "state": "changed",
                              "old": _old_value(e), "new": new})
            elif e["id"] in missing:
                items.append({"id": e["id"], "kind": e["kind"], "name": e["name"], "state": "not_found",
                              "old": _old_value(e), "what": missing[e["id"]]})
        slides.append({"slide": s["slide"], "topic": topics.get(s["slide"]), "items": items})
    return slides


def _run_view(run: dict) -> dict:
    return {"template": run["template"], "period": run["period"], "notes": run["notes"],
            "files": [{k: f[k] for k in ("name", "chars", "warning")} for f in run["files"]],
            "has_plan": run["plan"] is not None, "summary": run["summary"], "warnings": run["warnings"],
            "review": _review(run)}


@app.get("/api/template-run")
def get_template_run():
    return jsonify(_run_view(_load_run(_day())))


@app.put("/api/template-run")
def update_template_run():
    run = _load_run(_day())
    body = request.json or {}
    if "template" in body and body["template"] != run["template"]:
        if body["template"]:
            _template_path(body["template"])
        run.update(template=body["template"] or None, plan=None, not_found=[], summary="", warnings=[])
    for key in ("period", "notes"):
        if key in body:
            run[key] = str(body[key]).strip() if key == "period" else str(body[key])
    _save_run(run)
    return jsonify(_run_view(run))


def _extract_with_warning(filename: str, data: bytes):
    text = _extract_text(filename, data)
    body = [l for l in text.splitlines() if l.strip() and not l.startswith("## Sheet:")]
    warning = None
    if len(body) < 2 and Path(filename).suffix.lower() in {".xlsx", ".csv"}:
        warning = (f"Only {len(body)} row(s) were read from {filename}. "
                   "Check the file has data on a visible sheet (not just a header).")
    elif not text.strip():
        warning = f"No text could be read from {filename}."
    return text, warning


@app.post("/api/template-run/files")
def add_run_files():
    run = _load_run(_day())
    uploads = request.files.getlist("files")
    if not uploads:
        abort(400, "No file")
    for f in uploads:
        data = f.read()
        text, warning = _extract_with_warning(f.filename, data)
        try:
            prof = data_profile.profile(f.filename, data)
        except Exception:  # statistics are a bonus; never block the upload on them
            prof = ""
        entry = {"name": secure_filename(f.filename) or "data", "chars": len(text), "warning": warning,
                 "text": text, "profile": prof}
        run["files"] = [x for x in run["files"] if x["name"] != entry["name"]] + [entry]
    run.update(plan=None, not_found=[], summary="", warnings=[])  # new data: any earlier fill is out of date
    _save_run(run)
    return jsonify(_run_view(run))


@app.delete("/api/template-run/files/<name>")
def remove_run_file(name):
    run = _load_run(_day())
    run["files"] = [f for f in run["files"] if f["name"] != name]
    run.update(plan=None, not_found=[], summary="", warnings=[])
    _save_run(run)
    return jsonify(_run_view(run))


def _plan_from_claude(raw: dict) -> dict:
    def pick(key, fields):
        out = {}
        for u in raw.get(key) or []:
            if isinstance(u, dict) and isinstance(u.get("id"), str):
                out[u["id"]] = u[fields] if isinstance(fields, str) else {k: u.get(k) for k in fields}
        return out
    return {"text": pick("text_updates", "paragraphs"),
            "chart": pick("chart_updates", ("categories", "series")),
            "table": pick("table_updates", "rows")}


@app.post("/api/template-run/fill")
def fill_run():
    day = _day()
    run = _load_run(day)
    if not run["template"]:
        abort(400, "Choose a template first.")
    if not run["files"]:
        abort(400, "Upload your data file first.")
    path = _template_path(run["template"])
    inv = tpl_engine.inventory(Presentation(path))
    elements = tpl_engine.element_map(inv)
    stored = _load_analysis(run["template"])
    data_text = "\n\n".join(f"=== File: {f['name']} ===\n{f['text']}" for f in run["files"])
    profile_text = "\n\n".join(f"[{f['name']}]\n{f['profile']}" for f in run["files"] if f["profile"])
    try:
        raw = claude_service.fill_template(inv, stored["analysis"] if stored else None, data_text, profile_text,
                                           run["period"], run["notes"], day)
    except Exception as e:
        mapped = _claude_error(e)
        if mapped is None:
            raise
        return mapped

    proposed = _plan_from_claude(raw)
    plan = tpl_engine.validate_plan(proposed, elements)
    ignored = sum(len(v) for v in proposed.values()) - sum(len(v) for v in plan.values())
    _, warnings = tpl_engine.build(path, plan)   # dry run: surfaces anything that can't be applied
    if ignored:
        warnings.insert(0, f"{ignored} update(s) from Claude were malformed or pointed at the wrong element and were ignored.")
    not_found = [{"id": n["id"], "what": str(n.get("what", ""))} for n in raw.get("not_found") or []
                 if isinstance(n, dict) and n.get("id") in elements and n["id"] not in
                 {i for kind in plan.values() for i in kind}]
    run.update(plan=plan, not_found=not_found, summary=str(raw.get("summary") or ""), warnings=warnings)
    _save_run(run)
    return jsonify(_run_view(run))


@app.put("/api/template-run/plan")
def edit_run_plan():
    """The user edits one proposed value, or sends value=null to keep the template's original for that element."""
    run = _load_run(_day())
    if run["plan"] is None:
        abort(400, "Nothing to edit yet.")
    body = request.json or {}
    kind, el_id = body.get("kind"), body.get("id")
    if kind not in {"text", "chart", "table"} or not isinstance(el_id, str):
        abort(400, "Bad request")
    if body.get("value") is None:
        run["plan"][kind].pop(el_id, None)
    else:
        elements = tpl_engine.element_map(tpl_engine.inventory(Presentation(pptx_builder.TEMPLATE_DIR / run["template"])))
        clean = tpl_engine.validate_plan({kind: {el_id: body["value"]}}, elements)
        if el_id not in clean[kind]:
            abort(400, "That value isn't valid for this element.")
        run["plan"][kind][el_id] = clean[kind][el_id]
    run["not_found"] = [n for n in run["not_found"] if n["id"] != el_id]
    _save_run(run)
    return jsonify(_run_view(run))


@app.post("/api/template-run/generate")
def generate_from_template():
    run = _load_run(_day())
    if not run["template"] or run["plan"] is None:
        abort(400, "Fill the template with your data first.")
    path = _template_path(run["template"])
    buf, warnings = tpl_engine.build(path, run["plan"])
    resp = send_file(buf, as_attachment=True, download_name=f"{Path(run['template']).stem}_refreshed_{run['date']}.pptx",
                     mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation")
    resp.headers["X-WSR-Warnings"] = json.dumps(warnings)  # ascii-safe JSON; the page shows them
    return resp


# ---------- export ----------
@app.post("/api/generate")
def generate():
    day = _day()
    report = storage.get_or_create(day)
    template = (request.json or {}).get("template", "")
    if template not in pptx_builder.list_templates():
        abort(400, "Choose a template from the list")
    if not any(s["accepted"] for s in report["slides"]):
        abort(400, "Accept at least one slide first.")
    # Only accepted slides go into the deck
    export = dict(report, slides=[s for s in report["slides"] if s["accepted"]])
    buf = pptx_builder.build(template, export)
    return send_file(buf, as_attachment=True, download_name=f"WSR_{day}.pptx",
                     mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation")


@app.errorhandler(400)
@app.errorhandler(404)
@app.errorhandler(409)
def err(e):
    return jsonify(error=getattr(e, "description", str(e))), e.code


if __name__ == "__main__":
    app.run(debug=True, port=5000)
