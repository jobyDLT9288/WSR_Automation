import io
import uuid
from datetime import date
from pathlib import Path

import anthropic
from dotenv import load_dotenv
from flask import Flask, abort, jsonify, render_template, request, send_file, send_from_directory
from PIL import Image

load_dotenv()

import charts  # noqa: E402
import claude_service  # noqa: E402  (after load_dotenv so env vars are set)
import pptx_builder  # noqa: E402
import storage  # noqa: E402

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
    im = {"file": name, "description": request.form.get("description", "")}
    s["images"].append(im)
    storage.save(report)
    return jsonify(im)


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
    except anthropic.AuthenticationError:
        return jsonify(error=f"The server at {claude_service.client().base_url} rejected the key (401). "
                             "Check ANTHROPIC_API_KEY / ANTHROPIC_BASE_URL in .env, then restart."), 401
    except anthropic.RateLimitError:
        return jsonify(error="Rate limited by the Claude API. Wait a moment and retry."), 429
    except anthropic.APIConnectionError:
        return jsonify(error="Could not reach the Claude API. Check your network."), 502
    except anthropic.APIStatusError as e:
        return jsonify(error=f"Claude API error ({e.status_code}): {e.message}"), 502
    except RuntimeError as e:
        return jsonify(error=str(e)), 502
    except TypeError as e:  # SDK raises this when no credentials are configured at all
        if "authentication" in str(e).lower():
            return jsonify(error="No ANTHROPIC_API_KEY found. Put it in a .env file next to app.py and restart."), 401
        raise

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
def err(e):
    return jsonify(error=getattr(e, "description", str(e))), e.code


if __name__ == "__main__":
    app.run(debug=True, port=5000)
