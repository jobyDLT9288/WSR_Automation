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
import data_index  # noqa: E402
import data_profile  # noqa: E402
import data_query  # noqa: E402
import pptx_builder  # noqa: E402
import tpl_engine  # noqa: E402
import storage  # noqa: E402
import style_spec  # noqa: E402

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 30 * 1024 * 1024
pptx_builder.ensure_default_template()

IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif", ".webp"}
FEED_DIR = Path(__file__).parent / "Data_Feed_Templates"   # the weekly data-feed workbook(s) people fill in and upload
FEED_DIR.mkdir(exist_ok=True)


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
            if ws.sheet_state != "visible" or ws.title.strip().lower() in data_profile.SKIP_SHEETS:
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


@app.get("/help")
def help_page():
    return render_template("help.html")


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


def _analysis_dir() -> Path:
    return pptx_builder.TEMPLATE_DIR / "_analysis"   # keeps the template folder itself tidy


def _analysis_path(name: str) -> Path:
    return _analysis_dir() / f"{name}.analysis.json"


def _migrate_analysis_files():
    """Earlier versions saved breakdowns next to the templates. Move them into _analysis/ (never overwrites)."""
    for old in pptx_builder.TEMPLATE_DIR.glob("*.analysis.json"):
        dest = _analysis_dir() / old.name
        if not dest.exists():
            _analysis_dir().mkdir(exist_ok=True)
            shutil.move(str(old), str(dest))


_migrate_analysis_files()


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


def _feed_files() -> list[Path]:
    return sorted(p for p in FEED_DIR.glob("*.xlsx") if not p.name.startswith("~$"))


@app.get("/api/data-feed-templates")
def list_feed_templates():
    return jsonify(files=[{"name": p.name, "size": p.stat().st_size} for p in _feed_files()])


@app.get("/api/data-feed-templates/<name>")
def download_feed_template(name):
    if name not in {p.name for p in _feed_files()}:   # only files that really are in the folder
        abort(404, "Not found")
    return send_from_directory(FEED_DIR, name, as_attachment=True)


@app.get("/api/templates/<name>/analysis")
def get_template_analysis(name):
    _template_path(name)
    stored = _load_analysis(name)
    return jsonify(status=_analysis_status(name), analysis=stored["analysis"] if stored else None,
                   analyzed_at=stored.get("analyzed_at") if stored else None)


@app.put("/api/templates/<name>/analysis/instruction")
def set_data_point_instruction(name):
    """The user's own instruction for one data point of the slide analysis (how that figure must be worked out).
    It is passed to Claude when the template is filled, and survives a re-analysis."""
    _template_path(name)
    stored = _load_analysis(name)
    if not stored:
        abort(400, "Analyse the template first.")
    body = request.json or {}
    text = str(body.get("instruction") or "").strip()[:1500]
    for s in stored["analysis"]["slides"]:
        if s["slide"] == body.get("slide"):
            for d in s["data_points"]:
                if d["label"] == body.get("label"):
                    if text:
                        d["instruction"] = text
                    else:
                        d.pop("instruction", None)
                    _analysis_path(name).write_text(json.dumps(stored, indent=2, ensure_ascii=False), encoding="utf-8")
                    return jsonify(ok=True)
    abort(404, "That data point isn't in the analysis.")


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
    # instructions the user wrote on data points survive a re-analysis (matched by slide and label)
    previous = _load_analysis(name)
    if previous:
        kept = {(s["slide"], d["label"].strip().lower()): d["instruction"]
                for s in previous["analysis"]["slides"] for d in s["data_points"] if d.get("instruction")}
        for s in analysis["slides"]:
            for d in s["data_points"]:
                if (s["slide"], d["label"].strip().lower()) in kept:
                    d["instruction"] = kept[(s["slide"], d["label"].strip().lower())]
    stored = {"hash": tpl_engine.file_hash(path), "analyzed_at": datetime.now().isoformat(timespec="seconds"),
              "analysis": analysis}
    _analysis_dir().mkdir(exist_ok=True)
    _analysis_path(name).write_text(json.dumps(stored, indent=2, ensure_ascii=False), encoding="utf-8")
    return jsonify(status="ready", analysis=analysis, analyzed_at=stored["analyzed_at"])


def _run_path(day: str) -> Path:
    d = storage.DATA_DIR / "_template_runs"   # underscore folder: never mistaken for a daily report
    d.mkdir(exist_ok=True)
    date.fromisoformat(day)
    return d / f"{day}.json"


def _run_files_dir(day: str) -> Path:
    """The original uploaded files (the query engine needs the real spreadsheets, not only their text)."""
    d = _run_path(day).parent / f"{day}_files"
    d.mkdir(exist_ok=True)
    return d


def _load_run(day: str) -> dict:
    p = _run_path(day)
    run = json.loads(p.read_text(encoding="utf-8")) if p.exists() else {
        "date": day, "template": None, "files": [], "period": "", "notes": "", "plan": None,
        "not_found": [], "summary": "", "warnings": []}
    run.setdefault("slides", {"removed": [], "added": []})   # slides the user deleted / asked to add
    run.setdefault("new_results", {})                        # built content for each added slide, by spec id
    return run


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
    removed = set(run["slides"]["removed"])
    slides = []
    for s in inv:
        if s["slide"] in removed:   # the user dropped this slide: nothing to review
            continue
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


def _data_notes(run: dict) -> list[str]:
    """Heads-ups about new slides the uploaded data doesn't fully cover. Shown to the user next to the review only;
    nothing about missing data is written on the slides themselves."""
    notes = []
    for spec in run["slides"]["added"]:
        res = run["new_results"].get(spec["id"])
        if not res or not res.get("ok") or res.get("data_status", "full") == "full":
            continue
        if res["data_status"] == "none":
            notes.append(f"“{spec['heading']}”: no data was available in the uploaded file. The slide is an outline "
                         f"with no numbers. {res.get('data_reason', '')}".strip())
        else:
            notes.append(f"“{spec['heading']}”: the uploaded data only partly covers it. {res.get('data_reason', '')}".strip())
    return notes


def _run_view(run: dict) -> dict:
    return {"template": run["template"], "period": run["period"], "notes": run["notes"], "data_notes": _data_notes(run),
            "files": [{**{k: f[k] for k in ("name", "chars", "warning")}, "index": f.get("index", []),
                       "index_warnings": f.get("index_warnings", []), "index_notes": f.get("index_notes", [])}
                      for f in run["files"]],
            "has_plan": run["plan"] is not None, "summary": run["summary"], "warnings": run["warnings"],
            "review": _review(run), "slides": run["slides"],
            "new_slides": [{"spec": s, "result": run["new_results"].get(s["id"])} for s in run["slides"]["added"]]}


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
        # a different template has different slides: the slide choices and everything built so far no longer apply
        run.update(template=body["template"] or None, plan=None, not_found=[], summary="", warnings=[],
                   slides={"removed": [], "added": []}, new_results={})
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
        fname = f.filename or "data"
        data = f.read()
        text, warning = _extract_with_warning(fname, data)
        try:
            prof = data_profile.profile(fname, data)
        except Exception:  # statistics are a bonus; never block the upload on them
            prof = ""
        # keep the extension even if the rest of the name is all unsafe characters: it decides how the file is read
        entry = {"name": secure_filename(fname) or "data" + Path(fname).suffix, "chars": len(text), "warning": warning,
                 "text": text, "profile": prof, "index": [], "index_warnings": [], "index_notes": [], "index_block": ""}
        if Path(fname).suffix.lower() == ".xlsx":
            try:
                idx = data_index.read_index(data)   # the workbook's own Index sheet: what each sheet holds
            except Exception:  # a malformed Index must never block the upload; the sheets are still read by name
                idx = None
            if idx:
                entry.update(index=idx["entries"], index_warnings=idx["warnings"], index_notes=idx["notes"],
                             index_block=idx["block"])
        (_run_files_dir(run["date"]) / entry["name"]).write_bytes(data)
        run["files"] = [x for x in run["files"] if x["name"] != entry["name"]] + [entry]
    run.update(plan=None, not_found=[], summary="", warnings=[], new_results={})  # new data: earlier results are stale
    _save_run(run)
    return jsonify(_run_view(run))


@app.delete("/api/template-run/files/<name>")
def remove_run_file(name):
    run = _load_run(_day())
    run["files"] = [f for f in run["files"] if f["name"] != name]
    (_run_files_dir(run["date"]) / Path(name).name).unlink(missing_ok=True)
    run.update(plan=None, not_found=[], summary="", warnings=[], new_results={})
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


def _run_texts(run: dict):
    # each workbook's Index (what every sheet holds) goes first, so Claude reads the data knowing what it is
    data_text = "\n\n".join(f"=== File: {f['name']} ===\n" + (f["index_block"] + "\n\n" if f.get("index_block") else "") + f["text"]
                            for f in run["files"])
    profile_text = "\n\n".join(f"[{f['name']}]\n{f['profile']}" for f in run["files"] if f["profile"])
    return data_text, profile_text


def _slide_count(run: dict) -> int:
    return len(Presentation(_template_path(run["template"])).slides)


def _style_examples(inv: list[dict]) -> list[str]:
    """The deck's own section labels and headlines, so new slides are worded the same way."""
    out = []
    for s in inv:
        for e in s["elements"]:
            if e["kind"] == "text" and e["name"].lower() in {"kicker", "title"} and e["paragraphs"]:
                text = "".join(e["paragraphs"][0]).strip()
                if text and text not in out:
                    out.append(text)
    return out


def _compose_new_slides(run: dict, specs: list[dict]) -> dict:
    """Build the content of the requested slides. Returns {spec id: result}. A result is
    {"ok": False, "reason": ...} or {"ok": True, kicker, headline, bullets, chart, chart_data, derivation, ...}.

    Claude plans the queries, the program runs them exactly, then Claude writes the text from the computed tables."""
    day = run["date"]
    data_text, profile_text = _run_texts(run)
    files = {}
    for f in run["files"]:
        p = _run_files_dir(day) / f["name"]
        if p.exists():
            try:
                files[f["name"]] = data_query.load_tables(p)
            except Exception:  # an unreadable workbook just means no queries against it
                files[f["name"]] = {}
    plans = {p["id"]: p for p in claude_service.plan_new_slides(specs, data_text, profile_text, run["period"], run["notes"])}

    results, staged, items = {}, {}, []
    for spec in specs:
        plan = plans.get(spec["id"])
        if plan is None:
            results[spec["id"]] = {"ok": False, "reason": "Claude didn't plan this slide. Try again."}
            continue
        # A slide is ALWAYS built. Missing data only changes what it says: from what the data does contain, plus a
        # plain statement of what is missing (or, with nothing usable, a slide that says no data was available).
        reason = (plan.get("reason") or "").strip()
        computed, problems = [], []
        if plan.get("status") != "no_data":
            for q in plan.get("queries") or []:
                try:
                    computed.append(data_query.run_query(files, q))
                except data_query.QueryError as e:
                    problems.append(f"The '{q.get('label') or 'query'}' table couldn't be computed: {e}")
        chart_table = next((t for t in computed if t["label"] == plan.get("chart_query")), None)
        unverified = False
        manual = plan.get("manual_table") or {}
        if (plan.get("status") != "no_data" and chart_table is None and plan.get("chart_type") != "none"
                and manual.get("categories") and manual.get("series")):
            chart_table = {"label": "table from text", "categories": manual["categories"], "series": manual["series"],
                           "rows_used": 0, "rows_skipped": 0,
                           "description": "Read from the text of the uploaded file (not computed by the program)"}
            computed.append(chart_table)
            unverified = True
        if not computed:
            data_status = "none"
            reason = reason or ("The numbers for this slide couldn't be calculated from the uploaded data."
                                if problems else "Nothing in the uploaded data relates to this slide.")
        elif plan.get("status") == "ok" and not problems:
            data_status = "full"
        else:
            data_status = "partial"
            reason = reason or " ".join(problems)
        staged[spec["id"]] = {"plan": plan, "chart_table": chart_table, "unverified": unverified, "problems": problems,
                              "computed": computed, "data_status": data_status, "reason": reason}
        items.append({"spec": spec, "tables": computed, "problems": problems,
                      "data_status": "complete" if data_status == "full" else data_status, "data_reason": reason})

    written = {w.get("id"): w for w in claude_service.write_new_slides(items, _style_examples(_current_inventory(run)), run["period"])} if items else {}
    for spec in specs:
        st = staged.get(spec["id"])
        if st is None:
            continue
        w = written.get(spec["id"])
        if w is None:
            results[spec["id"]] = {"ok": False, "reason": "Claude didn't write this slide. Try again."}
            continue
        plan, table, problems = st["plan"], st["chart_table"], list(st["problems"])
        chart = chart_data = None
        if table is not None:
            chart_data = {"categories": table["categories"], "series": table["series"]}
            if plan.get("chart_type") != "none":
                chart = charts.validate({"type": plan["chart_type"], "title": plan.get("chart_title") or spec["heading"],
                                         "y_label": plan.get("y_label", ""), **chart_data})
                if chart is None:
                    problems.append(f"The data couldn't be drawn as a {plan['chart_type']} chart "
                                    "(for example too many categories); the slide has no chart.")
        results[spec["id"]] = {
            "ok": True, "reason": "", "kicker": str(w.get("kicker") or spec["heading"]),
            "headline": str(w.get("headline") or spec["heading"]),
            "bullets": [str(b) for b in (w.get("bullets") or []) if str(b).strip()],
            "chart": chart, "chart_data": chart_data, "chart_title": plan.get("chart_title") or spec["heading"],
            "y_label": plan.get("y_label", ""), "derivation": str(w.get("derivation") or ""),
            "data_status": st["data_status"], "data_reason": st["reason"],   # full | partial | none
            "unverified": st["unverified"], "problems": problems,
            "computed": [{k: t[k] for k in ("label", "description", "rows_used", "rows_skipped")} for t in st["computed"]],
        }
    return results


def _current_inventory(run: dict) -> list[dict]:
    return tpl_engine.inventory(Presentation(_template_path(run["template"])))


def _compose_safely(run: dict, specs: list[dict]):
    """_compose_new_slides, but a Claude failure becomes a per-slide 'couldn't build' result plus a warning."""
    try:
        return _compose_new_slides(run, specs), None
    except Exception as e:
        mapped = _claude_error(e)
        if mapped is None:
            raise
        msg = mapped[0].get_json()["error"]
        return {s["id"]: {"ok": False, "reason": msg} for s in specs}, f"The new slides couldn't be built: {msg}"


@app.post("/api/template-run/fill")
def fill_run():
    day = _day()
    run = _load_run(day)
    if not run["template"]:
        abort(400, "Choose a template first.")
    if not run["files"]:
        abort(400, "Upload your data file first.")
    path = _template_path(run["template"])
    inv_all = tpl_engine.inventory(Presentation(path))
    removed = set(run["slides"]["removed"])
    inv = [s for s in inv_all if s["slide"] not in removed]      # slides the user dropped aren't worth refreshing
    elements = tpl_engine.element_map(inv)
    stored = _load_analysis(run["template"])
    data_text, profile_text = _run_texts(run)
    raw = {}
    if inv:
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

    specs = run["slides"]["added"]
    if specs:   # the slides the user asked for are (re)built from this period's data as part of the same run
        results, warn = _compose_safely(run, specs)
        run["new_results"] = results
        if warn:
            run["warnings"].insert(0, warn)
    _save_run(run)
    return jsonify(_run_view(run))


# ---- the user's slide choices: delete slides from the template, add new ones
CHART_CHOICES = {"auto", *claude_service.CHART_TYPES}


def _clean_slide_plan(body: dict, n: int, previous_added: list, results: dict):
    """Validate the slide plan from the page. Returns (plan, results kept). A new slide's built result is kept
    only if what the user asked for (heading, description, chart type) hasn't changed."""
    removed = sorted({i for i in (body.get("removed") or []) if isinstance(i, int) and not isinstance(i, bool) and 1 <= i <= n})
    old = {s["id"]: s for s in previous_added}
    added, kept = [], {}
    for raw in body.get("added") or []:
        heading = str(raw.get("heading") or "").strip()[:120]
        description = str(raw.get("description") or "").strip()[:2000]
        if not heading:
            abort(400, "Each new slide needs a heading.")
        if not description:
            abort(400, f"Say what the slide “{heading}” should show and what you expect from it.")
        chart_type = raw.get("chart_type") or "auto"
        if chart_type not in CHART_CHOICES:
            abort(400, f"Unknown chart type '{chart_type}'.")
        after = raw.get("after")
        after = after if isinstance(after, int) and not isinstance(after, bool) and 1 <= after <= n else None
        sid = raw["id"] if isinstance(raw.get("id"), str) and raw["id"] else uuid.uuid4().hex[:8]
        spec = {"id": sid, "heading": heading, "description": description, "chart_type": chart_type, "after": after}
        before = old.get(sid)
        if before and all(before[k] == spec[k] for k in ("heading", "description", "chart_type")) and sid in results:
            kept[sid] = results[sid]
        added.append(spec)
    if n - len(removed) + len(added) < 1:
        abort(400, "Keep at least one slide.")
    return {"removed": removed, "added": added}, kept


@app.put("/api/template-run/slides")
def update_slide_plan():
    """Delete slides from the template and/or describe new ones. Deleting never needs Claude; a new slide is built on
    the next fill (or with its Build button)."""
    run = _load_run(_day())
    if not run["template"]:
        abort(400, "Choose a template first.")
    plan, kept = _clean_slide_plan(request.json or {}, _slide_count(run), run["slides"]["added"], run["new_results"])
    run["slides"], run["new_results"] = plan, kept
    _save_run(run)
    return jsonify(_run_view(run))


@app.post("/api/template-run/new-slides/<sid>/build")
def build_one_new_slide(sid):
    """(Re)build a single added slide from the uploaded data."""
    run = _load_run(_day())
    spec = next((s for s in run["slides"]["added"] if s["id"] == sid), None)
    if spec is None:
        abort(404, "Slide not found")
    if not run["files"]:
        abort(400, "Upload your data file first.")
    results, warn = _compose_safely(run, [spec])
    run["new_results"][sid] = results[sid]
    if warn:
        abort(502, warn)
    _save_run(run)
    return jsonify(_run_view(run))


@app.put("/api/template-run/new-slides/<sid>")
def edit_new_slide(sid):
    """The user edits a built slide's text, or switches its chart type (re-drawn from the same computed data)."""
    run = _load_run(_day())
    res = run["new_results"].get(sid)
    if not res or not res.get("ok"):
        abort(400, "Build the slide first.")
    body = request.json or {}
    for key in ("kicker", "headline"):
        if key in body:
            res[key] = str(body[key]).strip()
    if "bullets" in body:
        res["bullets"] = [str(b).strip() for b in body["bullets"] if str(b).strip()]
    if "chart_type" in body:
        if body["chart_type"] == "none":
            res["chart"] = None
        elif body["chart_type"] in charts.TYPES and res.get("chart_data"):
            chart = charts.validate({"type": body["chart_type"], "title": res.get("chart_title", ""),
                                     "y_label": res.get("y_label", ""), **res["chart_data"]})
            if chart is None:
                abort(400, f"This data can't be drawn as a {body['chart_type']} chart (too many categories, or negative "
                           "values for a pie).")
            res["chart"] = chart
        else:
            abort(400, "That chart type isn't available for this slide.")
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
    added, pending = [], []
    for spec in run["slides"]["added"]:
        res = run["new_results"].get(spec["id"])
        if res and res.get("ok") and res["bullets"]:
            added.append({"after": spec["after"], "slide": {"title": res["kicker"], "headline": res["headline"],
                                                            "bullets": res["bullets"], "chart": res["chart"], "images": []}})
        else:
            pending.append(spec["heading"])
    structure = {"removed": run["slides"]["removed"], "added": added}
    try:
        buf, warnings = tpl_engine.build(path, run["plan"], structure, run["date"])
    except ValueError as e:   # nothing left to show, or the template can't be imitated for new slides
        abort(400, str(e))
    warnings += [f"The new slide “{h}” has no content yet, so it was left out." for h in pending]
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
@app.errorhandler(502)
def err(e):
    return jsonify(error=getattr(e, "description", str(e))), e.code


if __name__ == "__main__":
    app.run(debug=True, port=5000)
