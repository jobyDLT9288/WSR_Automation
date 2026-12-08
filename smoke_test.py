"""Offline smoke test: python smoke_test.py

Uses a temporary data directory (never touches data/ or uploads/) and a stubbed Claude client,
so it needs no API key and makes no network calls.
"""
import io
import json
import tempfile
from pathlib import Path
from types import SimpleNamespace as NS

import storage

tmp = Path(tempfile.mkdtemp(prefix="wsr_test_"))
storage.DATA_DIR = tmp / "data"; storage.DATA_DIR.mkdir()
storage.UPLOAD_DIR = tmp / "uploads"; storage.UPLOAD_DIR.mkdir()

import app  # noqa: E402
import claude_service as cs  # noqa: E402
from PIL import Image  # noqa: E402
from pptx import Presentation  # noqa: E402

# --- earlier reports for the same slide ---
today = storage.today()
for d, done in (("2020-01-01", 1), ("2020-01-08", 2), ("2020-01-15", 4)):
    s = storage.new_slide(); s.update(title="Milestones", raw_text=f"Done: {done}", bullets=[f"{done} done"])
    storage.save({"date": d, "title": "WSR", "slides": [s]})

# --- stub Claude: records what it was sent, replies from a script ---
sent, script = [], []
def fake_create(**kw):
    sent.append(kw)
    item = script.pop(0)
    if isinstance(item, Exception):  # simulate a failing Claude call
        raise item
    return NS(stop_reason="end_turn", content=[NS(type="text", text=json.dumps(item))])
cs._client = NS(messages=NS(create=fake_create), beta=NS(messages=NS(create=fake_create)))

c = app.app.test_client()
sid = c.get("/api/report").get_json()["report"]["slides"][0]["id"]
c.put(f"/api/slides/{sid}", json={"title": "Milestones", "raw_text": "Done: 5\nOpen: 3"})

# history availability + range selection
h = c.get(f"/api/slides/{sid}/history").get_json()
print("dates:", h["dates"], "| used (default latest):", h["used"])
assert h["used"] == ["2020-01-15"]
c.put(f"/api/slides/{sid}", json={"history": {"mode": "range", "from": "2020-01-01", "to": "2020-01-08"}})
h = c.get(f"/api/slides/{sid}/history").get_json(); print("used (range):", h["used"]); assert h["used"] == ["2020-01-01", "2020-01-08"]

# 1) compile: Claude offers a chart, does not create one
script.append({"reply": "Draft ready. Want a chart?", "bullets": ["5 done"], "chart_suggestion": "Line of done count over time", "chart": None})
r = c.post(f"/api/slides/{sid}/chat", json={"message": ""}).get_json()
text = json.dumps(sent[-1]["messages"][0]["content"])
print("offer:", r["chart_suggestion"], "| chart:", r["chart"])
assert r["chart_suggestion"] and r["chart"] is None and r["chart_decision"] is None
assert "2020-01-01" in text and "2020-01-08" in text and "2020-01-15" not in text, "only the selected range is sent"
assert "not asked yet" in text

# 1b) clicking Compile again on a slide that already has a draft: request must END with a user turn
script.append({"reply": "Redone. Want a chart?", "bullets": ["5 done"], "chart_suggestion": "Line of done count over time", "chart": None})
c.post(f"/api/slides/{sid}/chat", json={"message": ""})
roles = [m["role"] for m in sent[-1]["messages"]]
print("roles on re-compile:", roles)
assert roles[-1] == "user" and all(a != b for a, b in zip(roles, roles[1:])), "must end on user and alternate"

# 2) user says yes -> chart returned and stored
c.post(f"/api/slides/{sid}/chart-decision", json={"decision": "yes"})
chart = {"type": "line", "title": "Done over time", "y_label": "Count", "categories": ["2020-01-01", "2020-01-08", today],
         "series": [{"name": "Done", "values": [1, 2, 5]}]}
script.append({"reply": "Added. Good?", "bullets": ["5 done, up from 2"], "chart_suggestion": "", "chart": chart})
r = c.post(f"/api/slides/{sid}/chat", json={"message": "Yes, please add that chart."}).get_json()
assert r["chart"]["series"][0]["values"] == [1, 2, 5] and r["chart_decision"] == "yes"
assert '"yes"' in json.dumps(sent[-1]["messages"][0]["content"]) or "preference: yes" in json.dumps(sent[-1]["messages"][0]["content"])
print("chart stored:", r["chart"]["type"], r["chart"]["categories"])

# 3) malformed chart is rejected, existing one kept
script.append({"reply": "x", "bullets": ["b"], "chart_suggestion": "", "chart": {"type": "bar", "title": "", "y_label": "",
               "categories": ["a", "b"], "series": [{"name": "s", "values": [1]}]}})
r = c.post(f"/api/slides/{sid}/chat", json={"message": "again"}).get_json()
assert r["chart"]["type"] == "line" and "weren't usable" in r["reply"]; print("bad chart rejected, old kept")

# 4) accept + export with native chart and an image
buf = io.BytesIO(); Image.new("RGB", (400, 300), "red").save(buf, "PNG"); buf.seek(0)
c.post(f"/api/slides/{sid}/images", data={"file": (buf, "a.png")}, content_type="multipart/form-data")
c.post(f"/api/slides/{sid}/accept", json={"bullets": ["5 done, up from 2"]})
g = c.post("/api/generate", json={"template": "default.pptx"})
out = tmp / "out.pptx"; out.write_bytes(g.data)
slides = list(Presentation(out).slides)
kinds = [sh.shape_type for sh in slides[1].shapes]
print("export:", g.status_code, "| shapes on slide 2:", [str(k).split(".")[-1] for k in kinds])
assert any(getattr(sh, "has_chart", False) and sh.has_chart for sh in slides[1].shapes), "native chart missing"
pw, ph = Presentation(out).slide_width, Presentation(out).slide_height
for sh in slides[1].shapes:  # every shape must have a real size and sit inside the slide
    assert sh.width > 0 and sh.height > 0, f"{sh.name} has zero size ({sh.width}x{sh.height})"
    assert sh.left >= 0 and sh.top >= 0 and sh.left + sh.width <= pw and sh.top + sh.height <= ph, f"{sh.name} is off-slide"
    print(f"   {sh.name:<24} L={sh.left/914400:.2f}in T={sh.top/914400:.2f}in W={sh.width/914400:.2f}in H={sh.height/914400:.2f}in")

# 5) saying no removes the chart and Claude is never offered one again
c.post(f"/api/slides/{sid}/chart-decision", json={"decision": "no"})
script.append({"reply": "ok", "bullets": ["b"], "chart_suggestion": "Pie of things", "chart": chart})
r = c.post(f"/api/slides/{sid}/chat", json={"message": "hi"}).get_json()
assert r["chart"] is None and r["chart_suggestion"] == "" and "preference: no" in json.dumps(sent[-1]["messages"][0]["content"])
print("decision 'no' respected")

# 6) old-format reports (no chart/history keys) still load
old = {"date": "2019-01-01", "title": "t", "slides": [{"id": "x", "title": "T", "raw_text": "", "images": [], "chat": [], "bullets": ["b"], "accepted": True}]}
(storage.DATA_DIR / "2019-01-01.json").write_text(json.dumps(old))
assert storage.load("2019-01-01")["slides"][0]["history"]["mode"] == "latest"
# 6b) clear responses: Claude's side is wiped, the user's own input is kept
before = c.get("/api/report").get_json()["report"]["slides"][0]
assert before["chat"] and before["bullets"] and before["raw_text"]
assert c.post(f"/api/slides/{sid}/clear").status_code == 200
after = c.get("/api/report").get_json()["report"]["slides"][0]
assert (after["chat"], after["bullets"], after["chart"], after["accepted"], after["chart_decision"]) == ([], [], None, False, None)
assert after["raw_text"] == before["raw_text"] and after["title"] == before["title"] and after["images"] == before["images"]
print("clear responses ok (input kept)")

# 7) Excel import: sheet whose declared size is wrong ("A1") must still be read in full
import re, zipfile  # noqa: E402
import openpyxl  # noqa: E402
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Page 1"
ws.append(["Number", "Priority", "State"]); ws.append(["INC001", "P1", "Open"]); ws.append(["INC002", "P2", "Closed"])
ws["E1"] = "=1+1"  # formula that was never calculated (no cached value)
raw = io.BytesIO(); wb.save(raw)
bad = io.BytesIO()
with zipfile.ZipFile(io.BytesIO(raw.getvalue())) as zin, zipfile.ZipFile(bad, "w") as zout:
    for item in zin.infolist():
        d = zin.read(item.filename)
        if item.filename == "xl/worksheets/sheet1.xml":
            d = re.sub(rb'<dimension ref="[^"]*"/>', b'<dimension ref="A1"/>', d)
        zout.writestr(item, d)
x = c.post(f"/api/slides/{sid}/extract", data={"file": (io.BytesIO(bad.getvalue()), "inc.xlsx")}, content_type="multipart/form-data").get_json()
assert "INC002 | P2 | Closed" in x["text"] and "=1+1" in x["text"] and x["warning"] is None, x
hdr = c.post(f"/api/slides/{sid}/extract", data={"file": (io.BytesIO(b"Number\n"), "h.csv")}, content_type="multipart/form-data").get_json()
assert hdr["warning"] and "Only" in hdr["warning"]
print("excel import ok (bad dimension + uncached formula), header-only warning ok")

# 8) designed-deck template (no placeholders): cover kept, header/footer copied, content placed in between
import pptx_builder  # noqa: E402
deck_tpl = next((t for t in pptx_builder.list_templates() if t.startswith("WTA_")), None)
if deck_tpl:
    day = "2099-01-01"
    Image.new("RGB", (600, 400), "teal").save(storage.image_dir(day) / "p.png")
    line = {"type": "line", "title": "Tickets per week", "y_label": "Tickets", "categories": ["W1", "W2", "W3"],
            "series": [{"name": "Open", "values": [3, 5, 4]}]}
    def sl(**kw):
        s = storage.new_slide(); s.update(bullets=["One point", "Another point that is a bit longer than the first"], **kw); return s
    rep = {"date": day, "title": "Weekly Status Report", "period": "23 – 29 November 2026", "slides": [
        sl(title="Incident breakdown", headline="45 of 86 incidents are false positives"),
        sl(title="Trend", headline="Open tickets peaked in week 2 at five", chart=line),
        sl(title="Evidence", chart=line, images=[{"file": "p.png", "description": ""}]),
        storage.new_slide()]}  # no bullets -> skipped
    outp = tmp / "deck.pptx"; outp.write_bytes(pptx_builder.build(deck_tpl, rep).read())
    prs2 = Presentation(outp); sl2 = list(prs2.slides)
    assert len(sl2) == 4, f"cover + 3 content slides expected, got {len(sl2)}"
    texts = lambda s: {sh.name: sh.text_frame.text for sh in s.shapes if sh.has_text_frame}
    assert texts(sl2[0])["Date"] == "23 – 29 November 2026", texts(sl2[0])
    t1 = texts(sl2[1])
    assert t1["Kicker"] == "INCIDENT BREAKDOWN" and t1["Title"].startswith("45 of 86") and t1["Page number"] == "2"
    assert "23 – 29 November 2026" in t1["Footer"] and "16 – 22" not in t1["Footer"], t1["Footer"]
    assert texts(sl2[3])["Title"] == "Evidence" and texts(sl2[3])["Page number"] == "4"  # no headline -> title
    assert any(sh.has_chart for sh in sl2[2].shapes) and any(sh.shape_type == 13 for sh in sl2[3].shapes)
    for n, s in enumerate(sl2[1:], 2):
        for shp in s.shapes:
            assert shp.width > 0 and shp.height > 0, (n, shp.name)
            assert shp.left >= 0 and shp.top >= 0 and shp.left + shp.width <= prs2.slide_width + 10 \
                and shp.top + shp.height <= prs2.slide_height + 10, (n, shp.name, "off-slide")
    print("designed deck ok:", len(sl2), "slides, period replaced, chrome copied, charts/images placed")
else:
    print("designed deck test skipped (no WTA_* template)")
# 9) style reference: upload -> Claude reads it -> validated spec stored; failure keeps the image; overrides; delete
def png():
    b = io.BytesIO(); Image.new("RGB", (320, 180), "navy").save(b, "PNG"); b.seek(0); return b
claude_style = {"layout": "visual_left_text_right", "background": "#0B1F3A", "title_color": "FFFFFF", "accent_color": "f28c28",
                "text_color": "E8EEF7", "palette": ["f28c28", "4FC3F7", "bad", "81C784"], "title_align": "center",
                "title_size": "large", "bullet_style": "cards", "uppercase_label": False, "notes": "Dark navy, centred title, cards."}
script.append(claude_style)
r = c.post(f"/api/slides/{sid}/style-ref", data={"file": (png(), "ref.png")}, content_type="multipart/form-data").get_json()
spec = r["style_ref"]["spec"]
assert r["error"] is None and spec["background"] == "0B1F3A" and spec["accent_color"] == "F28C28", spec
assert spec["palette"] == ["F28C28", "4FC3F7", "81C784"], "invalid palette colour dropped, valid ones normalised"
assert any(b["type"] == "image" for b in sent[-1]["messages"][0]["content"]), "reference image must be sent to Claude"
assert (storage.image_dir(today) / r["style_ref"]["file"]).exists()
print("style analysed:", spec["layout"], spec["bullet_style"], spec["background"])

c.put(f"/api/slides/{sid}", json={"style_spec": {"layout": "text_only", "bullet_style": "numbers", "background": "zzzzzz"}})
spec = c.get("/api/report").get_json()["report"]["slides"][0]["style_ref"]["spec"]
assert spec["layout"] == "text_only" and spec["bullet_style"] == "numbers" and spec["background"] == "0B1F3A"
print("manual layout/bullet override ok; invalid colour ignored")

old_file = c.get("/api/report").get_json()["report"]["slides"][0]["style_ref"]["file"]
script.append(RuntimeError("Claude returned an unreadable style description; please try again."))
r = c.post(f"/api/slides/{sid}/style-ref", data={"file": (png(), "ref2.png")}, content_type="multipart/form-data").get_json()
assert r["style_ref"]["spec"] is None and "unreadable" in r["error"] and r["style_ref"]["file"] != old_file
assert not (storage.image_dir(today) / old_file).exists() and (storage.image_dir(today) / r["style_ref"]["file"]).exists()
script.append(claude_style)
r = c.post(f"/api/slides/{sid}/style-ref/analyze").get_json()
assert r["error"] is None and r["style_ref"]["spec"]["layout"] == "visual_left_text_right"
print("failed analysis keeps image, retry works, old image replaced")

# build with every layout x bullet style, in a designed deck and in a normal layout template
from pptx.util import Emu as _E  # noqa: E402
day = "2099-01-01"
Image.new("RGB", (600, 400), "teal").save(storage.image_dir(day) / "p.png")
chart2 = {"type": "bar", "title": "Tickets by state", "y_label": "n", "categories": ["Open", "Held", "Done"],
          "series": [{"name": "Now", "values": [3, 2, 8]}, {"name": "Before", "values": [4, 3, 6]}]}
def styled(layout, bullets, with_chart, with_img):
    s = storage.new_slide()
    s.update(title="Styled", headline="Eight tickets closed, three still open",
             bullets=["First point about progress", "Second point with a number: 8 closed", "Third: 3 open items remain",
                      "Fourth point that is a little longer so it wraps onto a second line in narrow columns"],
             chart=chart2 if with_chart else None, images=[{"file": "p.png", "description": ""}] if with_img else [],
             style_ref={"file": "x.png", "spec": dict(claude_style, layout=layout, bullet_style=bullets)})
    return s
combos = [(l, b, vc, vi) for l in style_spec_layouts for b in ("dots", "numbers", "cards", "none")
          for vc, vi in ((False, False), (True, False), (True, True))] if (style_spec_layouts := list(__import__("style_spec").LAYOUTS)) else []
for tpl in ("default.pptx", deck_tpl) if deck_tpl else ("default.pptx",):
    rep = {"date": day, "title": "WSR", "period": "1 – 7 December 2026", "slides": [styled(*cb) for cb in combos]}
    outp = tmp / f"styled_{tpl}"; outp.write_bytes(pptx_builder.build(tpl, rep).read())
    p3 = Presentation(outp); slides3 = list(p3.slides)
    assert len(slides3) == 1 + len(combos), (tpl, len(slides3))
    for k, s3 in enumerate(slides3[1:]):
        for shp in s3.shapes:
            assert shp.width > 0 and shp.height > 0, (tpl, combos[k], shp.name, "zero size")
            assert shp.left >= 0 and shp.top >= 0 and shp.left + shp.width <= p3.slide_width + 10 and \
                shp.top + shp.height <= p3.slide_height + 10, (tpl, combos[k], shp.name, "off-slide")
        assert str(s3.background.fill.fore_color.rgb) == "0B1F3A", (tpl, "background not applied")
        names = [shp.name for shp in s3.shapes]
        if combos[k][1] == "cards":
            assert names.count("Card") >= 4, (tpl, combos[k], names)
    print(f"styled build ok on {tpl}: {len(combos)} layout/bullet/visual combinations")

# 10) reset: back to one blank slide, title/period kept, old report + images moved to _trash (not deleted)
c.put("/api/report", json={"title": "My WSR", "period": "1 – 7 Dec 2026"})
c.put(f"/api/slides/{sid}", json={"title": "To be wiped", "raw_text": "old data"})
c.post(f"/api/slides/{sid}/images", data={"file": (png(), "keep.png")}, content_type="multipart/form-data")
imgs_before = list((storage.UPLOAD_DIR / today).glob("*"))
assert imgs_before
r = c.post("/api/reset").get_json()["report"]
assert len(r["slides"]) == 1 and r["slides"][0]["title"] == "" and r["slides"][0]["raw_text"] == "" and r["slides"][0]["id"] != sid
assert r["title"] == "My WSR" and r["period"] == "1 – 7 Dec 2026"
saved = [p for p in (storage.DATA_DIR / "_trash").glob(f"{today}_*.json")]
assert saved and "old data" in saved[0].read_text(encoding="utf-8"), "old report must be backed up"
moved = list((storage.UPLOAD_DIR / "_trash").glob(f"{today}_*/*"))
assert len(moved) == len(imgs_before) and not list((storage.UPLOAD_DIR / today).glob("*")), "images moved, not deleted"
assert not any(p.stem.startswith("_") for p in storage.DATA_DIR.glob("*.json")), "trash must not count as history"
print("reset ok: blank slide, title/period kept, backup in _trash")
sid = r["slides"][0]["id"]

assert c.delete(f"/api/slides/{sid}/style-ref").status_code == 200
assert c.get("/api/report").get_json()["report"]["slides"][0]["style_ref"] is None
print("style reference removed")

# 11) template mode: analyse a template, upload data, fill (stubbed Claude), review/edit, generate in place
import shutil  # noqa: E402
import tpl_engine, data_profile  # noqa: E402
if deck_tpl:
    # work on a COPY of the template folder so no analysis file lands in the real ppt_templates/
    real_dir = pptx_builder.TEMPLATE_DIR
    pptx_builder.TEMPLATE_DIR = tmp / "tpl_lib"; pptx_builder.TEMPLATE_DIR.mkdir()
    shutil.copy(real_dir / deck_tpl, pptx_builder.TEMPLATE_DIR / deck_tpl)
    T = deck_tpl
    tpath = pptx_builder.TEMPLATE_DIR / T

    # upload: bad file, good file, duplicate
    assert c.post("/api/templates", data={"file": (io.BytesIO(b"nope"), "bad.pptx")}, content_type="multipart/form-data").status_code == 400
    assert c.post("/api/templates", data={"file": (io.BytesIO(b"x"), "bad.txt")}, content_type="multipart/form-data").status_code == 400
    mini = io.BytesIO(); Presentation().save(mini)
    assert c.post("/api/templates", data={"file": (io.BytesIO(mini.getvalue()), "mini.pptx")}, content_type="multipart/form-data").status_code == 200
    assert c.post("/api/templates", data={"file": (io.BytesIO(mini.getvalue()), "mini.pptx")}, content_type="multipart/form-data").status_code == 409
    assert {t["name"] for t in c.get("/api/templates").get_json()["templates"]} == {T, "mini.pptx"}

    inv0 = tpl_engine.inventory(Presentation(tpath)); els0 = tpl_engine.element_map(inv0)
    def by_name(slide, name):
        return next(e for e in inv0[slide - 1]["elements"] if e["name"] == name)
    kpi, callout, footer = by_name(2, "KPI 1"), by_name(2, "Callout SLA"), by_name(2, "Footer")
    chart_el = next(e for e in inv0[1]["elements"] if e["kind"] == "chart")
    table_el = next(e for e in inv0[3]["elements"] if e["kind"] == "table")
    miss_el = next(e for e in inv0[8]["elements"] if e["kind"] == "text")

    # analysis: Claude's breakdown is stored next to the template and flagged stale if the file changes
    analysis = {"deck_summary": "Weekly ops report.", "slides": [
        {"slide": n, "topic": f"Topic {n}", "summary": "s", "static_elements": ["Kroger footer"],
         "data_points": [{"label": "Incidents received", "kind": "kpi", "element_ids": [kpi["id"]], "example": "86", "data_needed": "count"}]}
        for n in range(1, len(inv0) + 1)]}
    script.append(analysis)
    r = c.post(f"/api/templates/{T}/analyze").get_json()
    assert r["status"] == "ready" and len(r["analysis"]["slides"]) == len(inv0)
    assert kpi["id"] in json.dumps(sent[-1]["messages"][0]["content"]), "element ids must be sent so Claude can reference them"
    assert next(t for t in c.get("/api/templates").get_json()["templates"] if t["name"] == T)["analysis"] == "ready"
    script.append(RuntimeError("Claude returned an unreadable breakdown of the template; please try again."))
    r2 = c.post(f"/api/templates/{T}/analyze"); assert r2.status_code == 502 and "unreadable" in r2.get_json()["error"]
    assert c.get(f"/api/templates/{T}/analysis").get_json()["status"] == "ready", "a failed re-analysis must not wipe the good one"
    lib = pptx_builder.TEMPLATE_DIR
    assert (lib / "_analysis" / f"{T}.analysis.json").exists() and not list(lib.glob("*.analysis.json")), "analysis lives in _analysis/"
    assert pptx_builder.list_templates() == sorted([T, "mini.pptx"]), "the _analysis folder must not show up as a template"
    # an analysis saved by an earlier version (next to the template) is moved into _analysis/, not lost or overwritten
    (lib / "mini.pptx.analysis.json").write_text('{"legacy": true}', encoding="utf-8")
    (lib / "_analysis" / f"{T}.analysis.json").rename(lib / f"{T}.analysis.json")
    app._migrate_analysis_files()
    assert not list(lib.glob("*.analysis.json")) and len(list((lib / "_analysis").glob("*.analysis.json"))) == 2
    assert c.get(f"/api/templates/{T}/analysis").get_json()["status"] == "ready", "migrated analysis is still recognised"
    (lib / "_analysis" / "mini.pptx.analysis.json").unlink()   # test housekeeping (temp folder)
    print("template upload ok (bad/duplicate rejected); analysis stored in _analysis/, legacy files migrated")

    # run: template + data file (exact statistics are computed in code, not by Claude)
    assert c.put("/api/template-run", json={"template": T, "period": "23 – 29 November 2026", "notes": "WTA = Web Tech Admin"}).status_code == 200
    wbk = openpyxl.Workbook(); w = wbk.active; w.title = "Incidents"
    w.append(["Number", "Priority", "State", "Opened"])
    for i, (p_, s_) in enumerate([("2 - High", "Resolved"), ("2 - High", "Resolved"), ("3 - Moderate", "On Hold"), ("4 - Low", "Closed")]):
        w.append([f"INC{i:03d}", p_, s_, f"2026-11-2{3 + i}"])
    xb = io.BytesIO(); wbk.save(xb)
    stats = data_profile.profile("inc.xlsx", xb.getvalue())
    assert "4 data rows" in stats and "2 - High: 2" in stats and "dates from 2026-11-23 to 2026-11-26" in stats, stats
    v = c.post("/api/template-run/files", data={"files": (io.BytesIO(xb.getvalue()), "inc.xlsx")}, content_type="multipart/form-data").get_json()
    assert v["files"][0]["name"] == "inc.xlsx" and v["files"][0]["chars"] > 20 and not v["has_plan"]
    print("data upload ok; exact stats:", stats.splitlines()[1][:70])

    # fill: valid + malformed + wrong-kind updates, one not_found
    new_cats = ["Nov-23", "Nov-24", "Nov-25", "Nov-26", "Nov-27", "Nov-28", "Nov-29"]
    fill = {"text_updates": [
                {"id": kpi["id"], "paragraphs": [["90"], ["Incidents received"]]},
                {"id": callout["id"], "paragraphs": [["No SLA breaches this period: ", "WTA met every SLA, 23–29 November."]]},
                {"id": footer["id"], "paragraphs": [["Kroger  |  WTA Weekly Status Report  |  23 – 29 November 2026"]]},
                {"id": "s2:99999", "paragraphs": [["ghost"]]},           # no such shape
                {"id": chart_el["id"], "paragraphs": [["wrong kind"]]}],  # chart id used as text
            "chart_updates": [{"id": chart_el["id"], "categories": new_cats, "series": [
                # the first series name is sent blank on purpose: the template's legend name must be kept
                {"name": "" if k == 0 else s["name"], "values": [float(i + k) for i in range(7)]} for k, s in enumerate(chart_el["series"])]},
                {"id": chart_el["id"] + "x", "categories": ["a"], "series": [{"name": "s", "values": [1, 2]}]}],  # bad id
            "table_updates": [{"id": table_el["id"], "rows": [["Same day (0)", "No tickets."], ["1-3 days", "INC1"], ["4-7 days", "INC2"],
                                                              ["8-14 days", "INC3"], ["15+ days", "INC4"]]}],
            "not_found": [{"id": miss_el["id"], "what": "No vulnerability data in the file."}],
            "summary": "Refreshed slides 2 and 4."}
    script.append(fill)
    v = c.post("/api/template-run/fill").get_json()
    assert v["has_plan"] and v["summary"].startswith("Refreshed")
    sent_text = json.dumps(sent[-1]["messages"][0]["content"], ensure_ascii=False)
    assert "2 - High: 2" in sent_text and "Exact statistics" in sent_text and "WTA = Web Tech Admin" in sent_text and "23 – 29 November 2026" in sent_text
    assert any("2 update(s)" in wmsg or "ignored" in wmsg for wmsg in v["warnings"]), v["warnings"]
    rv = {s["slide"]: s for s in v["review"]}
    assert {i["id"] for i in rv[2]["items"] if i["state"] == "changed"} == {kpi["id"], callout["id"], footer["id"], chart_el["id"]}
    assert any(i["state"] == "not_found" and i["id"] == miss_el["id"] for i in rv[9]["items"])
    assert rv[1]["items"] == [] and rv[2]["topic"] == "Topic 2"
    print("fill ok: review has old/new per element; malformed updates ignored; not_found flagged")

    # user edits: change a value, revert one, reject an invalid one
    e = c.put("/api/template-run/plan", json={"id": kpi["id"], "kind": "text", "value": [["91"], ["Incidents received"]]})
    assert e.status_code == 200
    assert c.put("/api/template-run/plan", json={"id": kpi["id"], "kind": "text", "value": "not a list"}).status_code == 400
    assert c.put("/api/template-run/plan", json={"id": footer["id"], "kind": "text", "value": None}).status_code == 200
    # typing a value for a not-found item resolves it
    assert c.put("/api/template-run/plan", json={"id": miss_el["id"], "kind": "text", "value": [["typed by user"]]}).status_code == 200
    v = c.get("/api/template-run").get_json()
    assert not any(i["state"] == "not_found" for s in v["review"] for i in s["items"])
    print("review edits ok")

    # generate: only the plan changed; everything else in the template is byte-for-byte the same content
    g = c.post("/api/template-run/generate")
    assert g.status_code == 200 and "refreshed" in g.headers["Content-Disposition"]
    outp = tmp / "refreshed.pptx"; outp.write_bytes(g.data)
    after = tpl_engine.inventory(Presentation(outp)); els1 = tpl_engine.element_map(after)
    assert els1[kpi["id"]]["paragraphs"] == [["91"], ["Incidents received"]]
    assert els1[callout["id"]]["paragraphs"][0][1] == "WTA met every SLA, 23–29 November."
    assert els1[footer["id"]]["paragraphs"] == els0[footer["id"]]["paragraphs"], "reverted element keeps the template's value"
    assert els1[chart_el["id"]]["categories"] == new_cats
    assert els1[miss_el["id"]]["paragraphs"] == [["typed by user"]]
    changed = {kpi["id"], callout["id"], chart_el["id"], table_el["id"], miss_el["id"]}
    for el_id, el in els0.items():
        if el_id not in changed:
            assert els1[el_id] == el, f"{el_id} ({el['name']}) changed but was not in the plan"
    # formatting survives: same runs, same fonts/colours/sizes, same geometry, same chart styling
    p0, p1 = Presentation(tpath), Presentation(outp)
    def run_fmt(shape):
        return [[(r.font.size, r.font.bold, str(r.font.color.rgb) if r.font.color and r.font.color.type is not None and r.font.color.rgb is not None else None)
                 for r in para.runs] for para in shape.text_frame.paragraphs]
    def shapes_by_id(prs, n):
        return {sh.shape_id: sh for sh in tpl_engine._walk(prs.slides[n - 1].shapes)}
    for el_id in (kpi["id"], callout["id"], miss_el["id"]):
        n, sid = int(el_id[1:].split(":")[0]), int(el_id.split(":")[1])
        a, b = shapes_by_id(p0, n)[sid], shapes_by_id(p1, n)[sid]
        assert run_fmt(a) == run_fmt(b), (el_id, "text formatting changed")
        assert (a.left, a.top, a.width, a.height) == (b.left, b.top, b.width, b.height)
    n, sid = int(chart_el["id"][1:].split(":")[0]), int(chart_el["id"].split(":")[1])
    c0, c1 = shapes_by_id(p0, n)[sid].chart, shapes_by_id(p1, n)[sid].chart
    fills = lambda ch: [str(se.format.fill.fore_color.rgb) if se.format.fill.type is not None else None for se in ch.plots[0].series]
    assert fills(c0) == fills(c1) and c0.chart_type == c1.chart_type, "chart styling must survive replace_data"
    tn, ts = int(table_el["id"][1:].split(":")[0]), int(table_el["id"].split(":")[1])
    t1 = shapes_by_id(p1, tn)[ts]
    rows_after, cap = len(t1.table.rows), table_el["max_rows"]
    assert cap >= len(table_el["rows"]) and "max_rows" in json.dumps(inv0), "Claude is told how many rows fit"
    assert rows_after == min(5, cap), (rows_after, cap)
    assert tpl_engine.table_capacity(p1.slides[tn - 1], t1, p1.slide_height) >= rows_after, "table must not cover shapes below it"
    if cap < 5:
        assert any("fit" in w for w in v["warnings"]), "truncation must be reported to the user"
    names0 = [s["name"] for s in els0[chart_el["id"]]["series"]]
    assert all(names0), "template legend names must be readable (they are stored as literal text)"
    assert [s["name"] for s in els1[chart_el["id"]]["series"]] == names0, "blank series name must fall back to the template's"
    print(f"generate ok: only planned elements changed; formatting, geometry and chart styling intact "
          f"(table rows {len(table_el['rows'])}->{rows_after}, capacity {cap}; legend names kept: {names0})")
    # ------------------------------------------------------------------ 12) delete slides / add new slides
    import data_query  # noqa: E402
    # 12a) the query engine: exact numbers computed in code
    qwb = openpyxl.Workbook(); qw = qwb.active; qw.title = "Incidents"
    qw.append(["Number", "Created", "Priority", "State", "Hours"])
    rows_q = [("INC1", "2026-11-23 08:00:00", "2 - High", "Resolved", 2), ("INC2", "2026-11-23 09:30:00", "2 - High", "Closed", 4),
              ("INC3", "2026-11-24 10:00:00", "3 - Moderate", "Resolved", 6), ("INC4", "2026-11-25 11:00:00", "2 - High", "On Hold", 8),
              ("INC5", "2026-11-30 12:00:00", "4 - Low", "Resolved", 10), ("INC6", "not a date", "4 - Low", "Resolved", 12)]
    for r_ in rows_q: qw.append(list(r_))
    qb = io.BytesIO(); qwb.save(qb)
    qpath = tmp / "q.xlsx"; qpath.write_bytes(qb.getvalue())
    ft = {"q.xlsx": data_query.load_tables(qpath)}
    r1 = data_query.run_query(ft, {"x": "priority", "measure": "count"})
    assert r1["categories"] == ["2 - High", "3 - Moderate", "4 - Low"] and r1["series"][0]["values"] == [3, 1, 2], r1
    r2 = data_query.run_query(ft, {"x": "Created", "x_bucket": "day", "series": "Priority", "measure": "count"})
    assert r2["categories"] == ["Nov-23", "Nov-24", "Nov-25", "Nov-30"] and r2["rows_skipped"] == 1
    assert {s["name"]: s["values"] for s in r2["series"]}["2 - High"] == [2, 0, 1, 0]
    r3 = data_query.run_query(ft, {"x": "Created", "x_bucket": "week", "measure": "count"})
    assert r3["categories"] == ["Wk of Nov-23", "Wk of Nov-30"] and r3["series"][0]["values"] == [4, 1]
    r4 = data_query.run_query(ft, {"x": "State", "measure": "sum", "value": "Hours", "sort": "value_desc", "top_n": 2,
                                   "filters": [{"column": "Priority", "op": "ne", "value": "4 - Low"}]})
    assert r4["categories"] == ["Resolved", "On Hold"] and r4["series"][0]["values"] == [8, 8]   # Closed (4) is cut by top_n
    r5 = data_query.run_query(ft, {"x": "Priority", "measure": "mean", "value": "Hours", "filters": [{"column": "Created", "op": "gte", "value": "2026-11-24"}]})
    # the row whose date can't be parsed is excluded by a date filter, so 4 - Low is just INC5 (10h)
    assert dict(zip(r5["categories"], r5["series"][0]["values"])) == {"3 - Moderate": 6.0, "2 - High": 8.0, "4 - Low": 10.0}
    for bad in ({"x": "Nope", "measure": "count"}, {"x": "Priority", "measure": "sum"},
                {"x": "Priority", "measure": "count", "filters": [{"column": "State", "op": "eq", "value": "zzz"}]}):
        try:
            data_query.run_query(ft, bad); raise AssertionError("query should have failed")
        except data_query.QueryError:
            pass
    print("query engine ok: counts, day/week buckets, series split, sum/mean, filters, top_n, clear errors")

    # 12b) the slide plan: remove slides, describe new ones, validation, template change resets
    n_slides = len(inv0)
    assert c.put("/api/template-run/slides", json={"removed": [3, 99, True], "added": []}).get_json()["slides"]["removed"] == [3]
    assert c.put("/api/template-run/slides", json={"removed": list(range(1, n_slides + 1)), "added": []}).status_code == 400
    assert c.put("/api/template-run/slides", json={"added": [{"heading": "", "description": "x"}]}).status_code == 400
    assert c.put("/api/template-run/slides", json={"added": [{"heading": "H", "description": ""}]}).status_code == 400
    assert c.put("/api/template-run/slides", json={"added": [{"heading": "H", "description": "d", "chart_type": "radar"}]}).status_code == 400
    v = c.put("/api/template-run/slides", json={"removed": [3, 5], "added": [
        {"heading": "Incidents by priority", "description": "How many incidents per priority? Call out the biggest share.", "chart_type": "pie", "after": 2},
        {"heading": "Daily volume", "description": "Incidents opened per day, split by priority.", "chart_type": "auto", "after": 2},
        {"heading": "Oddities", "description": "Show customer satisfaction scores.", "chart_type": "bar"}]}).get_json()
    A1, A2, A3 = (s["spec"]["id"] for s in v["new_slides"])
    assert v["slides"]["removed"] == [3, 5] and v["new_slides"][0]["spec"]["after"] == 2 and v["new_slides"][2]["spec"]["after"] is None
    print("slide plan ok: removal + added specs validated")

    # 12c) build the new slides: Claude plans queries, the program runs them, Claude writes from the computed tables
    c.post("/api/template-run/files", data={"files": (io.BytesIO(qb.getvalue()), "q.xlsx")}, content_type="multipart/form-data")
    assert (tmp / "data" / "_template_runs").exists() and (storage.DATA_DIR / "_template_runs" / f"{today}_files" / "q.xlsx").exists()
    def q_(label, **kw):
        base = {"label": label, "source": "q.xlsx", "sheet": "Incidents", "x": "Priority", "x_bucket": "none", "series": "",
                "measure": "count", "value": "", "filters": [], "sort": "x", "top_n": 0}
        return {**base, **kw}
    plans = {"slides": [
        {"id": A1, "status": "ok", "reason": "", "chart_type": "pie", "chart_title": "Incidents by priority", "y_label": "Incidents",
         "queries": [q_("by priority")], "chart_query": "by priority", "manual_table": {"categories": [], "series": []}},
        {"id": A2, "status": "ok", "reason": "", "chart_type": "stacked", "chart_title": "Incidents per day", "y_label": "Incidents",
         "queries": [q_("per day", x="Created", x_bucket="day", series="Priority"), q_("broken", x="Nope")], "chart_query": "per day",
         "manual_table": {"categories": [], "series": []}},
        {"id": A3, "status": "no_data", "reason": "The file has no satisfaction scores.", "chart_type": "bar", "chart_title": "",
         "y_label": "", "queries": [], "chart_query": "", "manual_table": {"categories": [], "series": []}}]}
    # with no data the slide is a clean topic outline: labels only, no numbers, nothing about data being missing
    a3_text = {"id": A3, "kicker": "Customer satisfaction", "headline": "Customer satisfaction",
               "bullets": ["Satisfaction score by team", "Change on the previous period"],
               "derivation": "No relevant data in the uploaded file."}
    writes = {"slides": [
        {"id": A1, "kicker": "Priority mix", "headline": "High priority made up half of all incidents", "bullets": ["3 of 6 incidents were P2.", "2 were P4."], "derivation": "Count of incidents by priority."},
        {"id": A2, "kicker": "Daily volume", "headline": "Monday was the busiest day", "bullets": ["2 incidents on 23 Nov."], "derivation": "Incidents per day by priority."},
        a3_text]}
    fill2 = {"text_updates": [], "chart_updates": [], "table_updates": [], "not_found": [], "summary": "Nothing else changed."}
    script += [fill2, plans, writes]
    v = c.post("/api/template-run/fill").get_json()
    sent_all = json.dumps(sent[-3:], ensure_ascii=False, default=str)
    assert "Slides to plan" in sent_all and "per priority" in sent_all and "Table 'by priority'" in sent_all
    assert all(f"s{n}:" not in json.dumps(sent[-3]["messages"][0]["content"], default=str) for n in (3, 5)), "removed slides are not sent for filling"
    res = {s["spec"]["id"]: s["result"] for s in v["new_slides"]}
    assert res[A1]["ok"] and res[A1]["chart"]["type"] == "pie" and res[A1]["chart"]["series"][0]["values"] == [3.0, 1.0, 2.0], res[A1]
    assert res[A2]["ok"] and res[A2]["chart"]["type"] == "stacked" and any("couldn't be computed" in p for p in res[A2]["problems"])
    assert res[A2]["chart"]["categories"] == ["Nov-23", "Nov-24", "Nov-25", "Nov-30"]
    # a slide is ALWAYS built; missing data changes what it says, and the data status says how much it is backed
    assert res[A1]["data_status"] == "full" and not res[A1]["data_reason"]
    assert res[A2]["data_status"] == "partial" and res[A2]["data_reason"], "one query failed: built from the rest, flagged partial"
    assert res[A3]["ok"] and res[A3]["data_status"] == "none" and res[A3]["chart"] is None and res[A3]["chart_data"] is None
    assert "satisfaction" in res[A3]["data_reason"] and res[A3]["bullets"] == a3_text["bullets"], "no-data slide is built, not refused"
    write_prompt = json.dumps(sent[-1]["messages"][0]["content"], ensure_ascii=False)
    assert "DATA STATUS: NONE - The file has no satisfaction scores." in write_prompt and "DATA STATUS: PARTIAL" in write_prompt \
        and "DATA STATUS: COMPLETE" in write_prompt, "Claude is told how complete each slide's data is"
    assert "must never mention missing" in sent[-1]["system"], "Claude is told the slide itself must not mention missing data"
    # the gap is reported to the user OUTSIDE the slides, in the review's 'please check' list
    notes_ = v["data_notes"]
    assert len(notes_) == 2, notes_       # the full-data slide (A1) produces no note
    assert any("Oddities" in n and "no data was available" in n and "satisfaction scores" in n for n in notes_), notes_
    assert any("Daily volume" in n and "only partly" in n and "couldn't be computed" in n for n in notes_), notes_
    assert [s["slide"] for s in v["review"]] == [n for n in range(1, n_slides + 1) if n not in (3, 5)], "removed slides are not reviewed"
    print("new slides ok: queries run in code; full / partial / no-data slides are all built and labelled")

    # 12d) edits: switch chart type with no Claude call, edit text, rebuild one slide
    calls_before = len(sent)
    e = c.put(f"/api/template-run/new-slides/{A1}", json={"chart_type": "doughnut", "headline": "My own headline", "bullets": ["one", "two", "three"]}).get_json()
    r_ = next(s["result"] for s in e["new_slides"] if s["spec"]["id"] == A1)
    assert r_["chart"]["type"] == "doughnut" and r_["headline"] == "My own headline" and r_["bullets"] == ["one", "two", "three"]
    assert c.put(f"/api/template-run/new-slides/{A1}", json={"chart_type": "radar"}).status_code == 400
    assert c.put("/api/template-run/new-slides/nope", json={"headline": "x"}).status_code == 400, "can't edit a slide that isn't built"
    assert len(sent) == calls_before, "changing the chart type must not call Claude"
    # rebuild one slide whose only query fails although Claude said 'ok': still built, as a no-data slide, with the reason
    script += [{"slides": [{"id": A3, "status": "ok", "reason": "", "chart_type": "bar", "chart_title": "By priority", "y_label": "n",
                            "queries": [q_("p", x="Nope")], "chart_query": "p", "manual_table": {"categories": [], "series": []}}]},
               {"slides": [a3_text]}]
    e = c.post(f"/api/template-run/new-slides/{A3}/build").get_json()
    r3 = next(s["result"] for s in e["new_slides"] if s["spec"]["id"] == A3)
    assert r3["ok"] and r3["data_status"] == "none" and r3["chart"] is None and r3["problems"] and r3["data_reason"] and r3["bullets"], r3
    assert c.put(f"/api/template-run/new-slides/{A3}", json={"chart_type": "bar"}).status_code == 400, "no data -> no chart to switch to"
    assert c.put(f"/api/template-run/new-slides/{A3}", json={"bullets": ["Satisfaction score by team"]}).status_code == 200
    # changing what the user asked for drops that slide's built result; other results survive
    spec_list = [s["spec"] for s in e["new_slides"]]
    spec_list[1] = dict(spec_list[1], description="something else entirely")
    e = c.put("/api/template-run/slides", json={"removed": [3, 5], "added": spec_list}).get_json()
    got = {s["spec"]["id"]: s["result"] for s in e["new_slides"]}
    assert got[A2] is None and got[A1] is not None and got[A3] is not None
    script += [{"slides": [plans["slides"][1]]}, {"slides": [writes["slides"][1]]}]
    c.post(f"/api/template-run/new-slides/{A2}/build")
    print("edits ok: chart type switch is free, text editable, single-slide rebuild, stale results dropped")

    # 12e) generate: removed slides gone, new slides at the right place, pages renumbered, rest untouched
    n_before = len(Presentation(tpath).slides)
    g = c.post("/api/template-run/generate")
    assert g.status_code == 200
    outp2 = tmp / "structured.pptx"; outp2.write_bytes(g.data)
    p2 = Presentation(outp2); slides2 = list(p2.slides)
    assert len(slides2) == n_before - 2 + 3, (len(slides2), n_before)          # -2 removed, +3 added (incl. the no-data slide)
    def stext(slide, name):
        return next((sh.text_frame.text for sh in tpl_engine._walk(slide.shapes) if sh.name == name and sh.has_text_frame), None)
    kick = [stext(s, "Kicker") for s in slides2]
    # original slides 1,2 | new after 2 (A1 then A2, in the order asked) | 4,6,7,8,9,10,11 | A3 at the end
    assert kick[2] == "PRIORITY MIX" and kick[3] == "DAILY VOLUME" and kick[-1] == "CUSTOMER SATISFACTION", kick
    assert stext(slides2[2], "Title") == "My own headline"
    # the slide without data is in the deck as a clean outline: no chart, no numbers, no talk of missing data
    last = slides2[-1]
    on_slide = (stext(last, "Title") + " " + stext(last, "Key points")).lower()
    assert stext(last, "Title") == "Customer satisfaction" and "satisfaction score by team" in on_slide
    assert not any(getattr(sh, "has_chart", False) and sh.has_chart for sh in last.shapes)
    assert not any(ch.isdigit() for ch in on_slide), "a no-data slide must not show numbers"
    assert not any(w in on_slide for w in ("no data", "unavailable", "not available", "missing")), "the slide must not mention missing data"
    pages = [stext(s, "Page number") for s in slides2]
    assert [p for p in pages if p] == [str(i + 1) for i, p in enumerate(pages) if p], f"page numbers must count 1..n: {pages}"
    new_chart = next(sh for sh in slides2[2].shapes if getattr(sh, "has_chart", False) and sh.has_chart)
    assert "DOUGHNUT" in str(new_chart.chart.chart_type), new_chart.chart.chart_type
    stacked = next(sh for sh in slides2[3].shapes if getattr(sh, "has_chart", False) and sh.has_chart)
    assert "COLUMN_STACKED" in str(stacked.chart.chart_type)
    assert "Kroger" in (stext(slides2[2], "Footer") or ""), "new slides carry the template's footer"
    for s in slides2:
        for shp in s.shapes:
            # a template's divider lines are legitimately zero-thick in one direction; everything else needs a real size
            assert shp.width >= 0 and shp.height >= 0 and (shp.width > 0 or shp.height > 0) and shp.left >= 0 and shp.top >= 0, (shp.name, "bad geometry")
            assert shp.left + shp.width <= p2.slide_width + 10 and shp.top + shp.height <= p2.slide_height + 10, (shp.name, "off-slide")
    kept_text = [stext(slides2[i], "Title") for i in (0, 1)]
    assert kept_text == [stext(Presentation(tpath).slides[i], "Title") for i in (0, 1)], "kept slides keep their content"
    print(f"structured generate ok: {n_before} -> {len(slides2)} slides, order {kick[:5]}…, pages renumbered, new charts native")

    # 12f) guard rails at generate time
    c.put("/api/template-run/slides", json={"removed": [], "added": [{"heading": "Never built", "description": "needs data", "chart_type": "bar"}]})
    g2 = c.post("/api/template-run/generate")
    assert g2.status_code == 200 and "never built" in g2.headers["X-WSR-Warnings"].lower() and len(Presentation(io.BytesIO(g2.data)).slides) == n_before
    print("unbuilt new slide is left out with a warning")
    c.put("/api/template-run", json={"template": "mini.pptx"})
    assert c.get("/api/template-run").get_json()["slides"] == {"removed": [], "added": []}, "changing template resets slide choices"
    pptx_builder.TEMPLATE_DIR = real_dir
else:
    print("template mode test skipped (no WTA_* template)")

# 13) the weekly data-feed workbook: one paste-zone sheet per data source; a new source is just a new sheet
import datetime as _dt  # noqa: E402
import make_data_feed_template as mft  # noqa: E402
feed_path = mft.build(tmp / "feed_build" / mft.FILE_NAME)
fwb = openpyxl.load_workbook(feed_path)
SOURCES_ = ["Incidents", "Change Requests", "Service Requests", "Vulnerabilities"]
assert fwb.sheetnames == ["Index"] + SOURCES_ + ["Report_Info", "Notes", "README"], fwb.sheetnames
for fws in fwb.worksheets:
    assert not fws.merged_cells.ranges and not fws.tables, "plain sheets only: no merged cells or Excel tables to fight a paste"
    assert not any(c.data_type == "f" for row in fws.iter_rows() for c in row), "formulas have no stored value"
for name in SOURCES_:
    cells = [c.value for row in fwb[name].iter_rows() for c in row if c.value not in (None, "")]
    assert len(cells) == 1 and str(cells[0]).startswith("Paste "), f"{name}: just a paste hint, no fixed columns"

# an unfilled workbook reads as 'no data': README skipped, source sheets hold only a hint, Notes only a header
empty_tables = data_query.load_tables(feed_path)
assert set(empty_tables) == {"Report_Info"}, set(empty_tables)
assert "README" not in app._extract_text("t.xlsx", feed_path.read_bytes())
assert "## Sheet: Index" not in app._extract_text("t.xlsx", feed_path.read_bytes()), "the Index describes the data; it is not data"
assert "README" not in data_profile.profile("t.xlsx", feed_path.read_bytes())

# a filled copy. Incidents: export pasted AT A1 (replaces the hint). Change Requests: pasted BELOW the hint (A2).
# Patching: a brand-new sheet the team added themselves, with columns nobody predicted.
fill = openpyxl.load_workbook(feed_path)
inc = fill["Incidents"]
inc_head = ["Number", "Created", "Short description", "Priority", "State", "Category", "Resolved"]
for col, h_ in enumerate(inc_head, 1):
    inc.cell(1, col, h_)
for i, (prio, st, cat, day_) in enumerate([("2 - High", "Resolved", "Technical", 23), ("2 - High", "Closed", "Technical", 23),
                                           ("3 - Moderate", "Resolved", "Assistance", 24), ("2 - High", "On Hold", "Technical", 25),
                                           ("4 - Low", "Resolved", "Assistance", 26)], 2):
    for col, v in enumerate([f"INC{i:04d}", _dt.datetime(2026, 11, day_, 9, 30), "Alert " + str(i), prio, st, cat,
                           _dt.datetime(2026, 11, day_ + 1, 9, 0) if st != "On Hold" else None], 1):
        inc.cell(i, col, v)
chg = fill["Change Requests"]
for col, h_ in enumerate(["Change number", "Type", "State", "Planned start"], 1):
    chg.cell(2, col, h_)
for r, row in enumerate([("CHG1", "Normal", "Closed", "2026-11-24"), ("CHG2", "Standard", "Scheduled", "2026-11-30"),
                         ("CHG3", "Normal", "Closed", "2026-11-25")], 3):
    for col, v in enumerate(row, 1):
        chg.cell(r, col, v)
pat = fill.create_sheet("Patching")
for col, h_ in enumerate(["Host", "Stream", "Patched", "Blocker"], 1):
    pat.cell(1, col, h_)
for r, row in enumerate([("h1", "WAS", "Yes", None), ("h2", "WAS", "No", "vendor patch"), ("h3", "IHS", "No", "vendor patch")], 2):
    for col, v in enumerate(row, 1):
        pat.cell(r, col, v)
fill["Report_Info"]["B5"] = "23 – 29 November 2026"
fill["Notes"].append(["Change restriction", "No changes performed this week due to restrictions."])
filled_path = tmp / "feed_filled.xlsx"; fill.save(filled_path)

# the workbook's own Index: sheet 1 lists what every sheet holds, in tab order, and agrees with the real tabs
import data_index  # noqa: E402
ix = fwb["Index"]
assert [c.value for c in ix[1]][:4] == ["Sheet no.", "Sheet name", "What it contains", "Notes for the generator"]
listed = [(ix.cell(r, 1).value, ix.cell(r, 2).value) for r in range(2, 2 + len(fwb.sheetnames))]
assert listed == list(enumerate(fwb.sheetnames, 1)), "Index rows must match the tab order (sheet 1 = Index)"
assert all(ix.cell(r, 3).value for r in range(2, 2 + len(fwb.sheetnames))), "every sheet is described"
rd = data_index.read_index(filled_path.read_bytes())
by_name = {e["name"]: e for e in rd["entries"]}
assert [e["name"] for e in rd["entries"]][:4] == SOURCES_ and {"Report_Info", "Notes", "Patching"} <= set(by_name)
assert by_name["Incidents"]["rows"] == 5 and by_name["Change Requests"]["rows"] == 3, "row counts come from the data, header-aware"
assert by_name["Service Requests"]["rows"] == 0 and any("Service Requests" in n and "empty" in n for n in rd["notes"])
assert by_name["Patching"].get("unlisted") and len(rd["warnings"]) == 1 and "Patching" in rd["warnings"][0], rd["warnings"]
assert "Sheet 2 “Incidents” (5 data rows): Incident export" in rd["block"] and "NOT LISTED" in rd["block"]
assert "README" not in rd["block"] and "Sheet 1" not in rd["block"], "the Index and README don't describe themselves to Claude"
# the user adds Patching to the Index with a note, plus a row for a sheet that doesn't exist
fx = openpyxl.load_workbook(filled_path)
fx["Index"].append([9, "Patching", "Patching tracker, one row per host", "Patched = Yes when the host is fully updated."])
fx["Index"].append([10, "Ghost", "A sheet nobody created", ""])
fxb = io.BytesIO(); fx.save(fxb)
rd2 = data_index.read_index(fxb.getvalue())
assert not any("isn't in the Index" in w for w in rd2["warnings"]) and any("“Ghost”" in w and "no sheet" in w for w in rd2["warnings"])
assert "NOTES FROM THE OWNER: Patched = Yes when the host is fully updated." in rd2["block"]
# a workbook without an Index is fine; a differently laid-out Index is still understood
plain = openpyxl.Workbook(); plain.active.title = "Data"; plain.active.append(["a", "b"]); plain.active.append([1, 2])
pb = io.BytesIO(); plain.save(pb); assert data_index.read_index(pb.getvalue()) is None
alt = openpyxl.Workbook(); alt.active.title = "index"; alt.active.append(["Sheet name", "Description"]); alt.active.append(["Data", "Some data"])
alt.create_sheet("Data").append(["a", "b"]); alt["Data"].append([1, 2]); ab = io.BytesIO(); alt.save(ab)
ra = data_index.read_index(ab.getvalue())
assert [(e["name"], e["about"], e["rows"]) for e in ra["entries"]] == [("Data", "Some data", 1)] and not ra["warnings"]
ft2 = {"feed.xlsx": data_query.load_tables(filled_path)}
assert set(ft2["feed.xlsx"]) == {"Report_Info", "Notes", "Incidents", "Change Requests", "Patching"}, set(ft2["feed.xlsx"])
assert ft2["feed.xlsx"]["Change Requests"]["columns"] == ["Change number", "Type", "State", "Planned start"], "hint row above the header is ignored"
by_prio = data_query.run_query(ft2, {"sheet": "Incidents", "x": "Priority", "measure": "count"})
assert dict(zip(by_prio["categories"], by_prio["series"][0]["values"])) == {"2 - High": 3.0, "3 - Moderate": 1.0, "4 - Low": 1.0}
daily = data_query.run_query(ft2, {"sheet": "Incidents", "x": "Created", "x_bucket": "day", "measure": "count"})
assert daily["categories"] == ["Nov-23", "Nov-24", "Nov-25", "Nov-26"] and daily["series"][0]["values"] == [2, 1, 1, 1]
resolved_daily = data_query.run_query(ft2, {"sheet": "Incidents", "x": "Resolved", "x_bucket": "day", "measure": "count"})
assert resolved_daily["categories"] == ["Nov-24", "Nov-25", "Nov-27"] and resolved_daily["series"][0]["values"] == [2, 1, 1]
chg_state = data_query.run_query(ft2, {"sheet": "Change Requests", "x": "State", "measure": "count"})
assert dict(zip(chg_state["categories"], chg_state["series"][0]["values"])) == {"Closed": 2.0, "Scheduled": 1.0}
pat_status = data_query.run_query(ft2, {"sheet": "Patching", "x": "Patched", "measure": "count"})
assert dict(zip(pat_status["categories"], pat_status["series"][0]["values"])) == {"No": 2.0, "Yes": 1.0}, "a sheet nobody planned for is queryable"

prof = data_profile.profile("feed.xlsx", filled_path.read_bytes())
assert "Sheet 'Incidents': 5 data rows" in prof and "2 - High: 3" in prof, prof[:300]
assert "Per day -> 2026-11-23: 2; 2026-11-24: 1; 2026-11-25: 1; 2026-11-26: 1" in prof, "exact per-day counts for trends"
assert "Sheet 'Change Requests': 3 data rows" in prof and "Sheet 'Patching': 3 data rows" in prof
assert "Paste" not in prof and "README" not in prof, "the hint row is never taken for a header"
txt2 = app._extract_text("feed.xlsx", filled_path.read_bytes())
assert "## Sheet: Patching" in txt2 and "## Sheet: Notes" in txt2 and "README" not in txt2
up = c.post("/api/template-run/files", data={"files": (io.BytesIO(filled_path.read_bytes()), "WSR_Data_Feed_filled.xlsx")},
            content_type="multipart/form-data").get_json()
assert up["files"][-1]["chars"] > 300 and up["files"][-1]["warning"] is None
f_ = up["files"][-1]
assert len(f_["index"]) == 7 and any("Patching" in w for w in f_["index_warnings"]) and f_["index_notes"], f_
assert "INDEX of this workbook" in app._run_texts(app._load_run(today))[0] and "“Incidents” (5 data rows)" in app._run_texts(app._load_run(today))[0]
print("data feed workbook ok: one paste sheet per source; paste at A1 or below the hint; a brand-new sheet is read; "
      "trends come from exact per-day counts")

# 14) the workbook folder is exposed for download, and the shipped workbook is current
real_feed = app.FEED_DIR
app.FEED_DIR = tmp / "feed_build"
listing = c.get("/api/data-feed-templates").get_json()["files"]
assert [f["name"] for f in listing] == [mft.FILE_NAME]
dl = c.get(f"/api/data-feed-templates/{mft.FILE_NAME}")
assert dl.status_code == 200 and dl.data == feed_path.read_bytes() and "attachment" in dl.headers["Content-Disposition"]
assert c.get("/api/data-feed-templates/nope.xlsx").status_code == 404
assert c.get("/api/data-feed-templates/..%2Fapp.py").status_code == 404
app.FEED_DIR = real_feed
shipped = openpyxl.load_workbook(real_feed / mft.FILE_NAME)
assert shipped.sheetnames == fwb.sheetnames, \
    "Data_Feed_Templates/ holds an out-of-date workbook: close it in Excel and run: python make_data_feed_template.py"
print("data feed download ok; the shipped workbook is current")

# 15) the fill follows the slide analysis (including the user's own instructions) and the workbook's Index
if deck_tpl:
    pptx_builder.TEMPLATE_DIR = tmp / "tpl_lib"          # the temp library from section 11 still holds the analysed template
    T = deck_tpl
    inst_text = "Count incidents whose State is Resolved and whose Assignment Group contains WTA."
    path_i = f"/api/templates/{T}/analysis/instruction"
    assert c.put(path_i, json={"slide": 2, "label": "Incidents received", "instruction": inst_text}).status_code == 200
    assert c.put(path_i, json={"slide": 2, "label": "No such figure", "instruction": "x"}).status_code == 404
    got_ = c.get(f"/api/templates/{T}/analysis").get_json()
    assert next(d for d in got_["analysis"]["slides"][1]["data_points"] if d["label"] == "Incidents received")["instruction"] == inst_text
    assert got_["status"] == "ready", "an instruction edit must not make the analysis look out of date"
    c.put("/api/template-run", json={"template": T})
    for f_ in c.get("/api/template-run").get_json()["files"]:
        if f_["name"] != "WSR_Data_Feed_filled.xlsx":
            c.delete(f"/api/template-run/files/{f_['name']}")
    script.append({"text_updates": [], "chart_updates": [], "table_updates": [], "not_found": [], "summary": "ok"})
    c.post("/api/template-run/fill")
    prompt = json.dumps(sent[-1]["messages"][0]["content"], ensure_ascii=False)
    assert f"OWNER'S INSTRUCTION (follow it exactly): {inst_text}" in prompt, "the user's instruction reaches Claude"
    assert "needs: count" in prompt, "the analysis' own 'needs' text is sent, not just the labels"
    assert "INDEX of this workbook" in prompt and "“Incidents” (5 data rows)" in prompt and "NOT LISTED" in prompt
    assert "OWNER'S INSTRUCTION" in sent[-1]["system"] and "INDEX block" in sent[-1]["system"]
    # re-analysing keeps the instruction (matched by slide and label)
    script.append(analysis)
    c.post(f"/api/templates/{T}/analyze")
    again = c.get(f"/api/templates/{T}/analysis").get_json()["analysis"]
    assert next(d for d in again["slides"][1]["data_points"] if d["label"] == "Incidents received")["instruction"] == inst_text
    assert c.put(path_i, json={"slide": 2, "label": "Incidents received", "instruction": ""}).status_code == 200
    cleared = c.get(f"/api/templates/{T}/analysis").get_json()["analysis"]
    assert "instruction" not in next(d for d in cleared["slides"][1]["data_points"] if d["label"] == "Incidents received")
    pptx_builder.TEMPLATE_DIR = real_dir
    print("fill ok: slide-analysis needs + the user's instructions + the workbook Index all reach Claude; instructions survive re-analysis")

# 16) help page: served, linked from the app's header, and its anchors/links all resolve
hp = c.get("/help"); assert hp.status_code == 200
body_ = hp.data.decode("utf-8")
import re as _re
ids_ = set(_re.findall(r'<section id="([^"]+)"', body_))
links_ = set(_re.findall(r'href="#([^"]+)"', body_))
assert links_ and links_ <= ids_, f"broken contents links: {links_ - ids_}"
assert 'href="/"' in body_ and "ANTHROPIC_API_KEY" in body_ and "Data_Feed_Templates" in body_
home = c.get("/").data.decode("utf-8")
assert 'id="helpLink"' in home and 'href="/help"' in home and 'target="_blank"' in home
assert c.get("/static/help.css").status_code == 200
assert "realapp" in ids_ and (__import__("pathlib").Path("Start WSR.bat").exists()) and (__import__("pathlib").Path("run_app.py").exists())
assert c.get("/static/icon.png").status_code == 200 and b'rel="icon"' in c.get("/").data
print("help page ok: served, header link opens it in a new tab, contents anchors resolve")

# 17) first-run setup: .env prompts, package sync, connection-test messages, desktop shortcut (all in temp locations)
import sys  # noqa: E402
import setup_app as su  # noqa: E402
from types import SimpleNamespace as _NS  # noqa: E402
envdir = tmp / "envtest"; envdir.mkdir()
def scripted(inputs, secrets):
    it, sc = iter(inputs), iter(secrets)
    su._input = lambda prompt="": next(it)
    su._getpass = lambda prompt="": next(sc)
envp = envdir / ".env"
scripted(["1", ""], ['  "sk-ant-api03-abc"  '])                       # direct, default model, pasted with quotes/spaces
assert su.ensure_env(path=envp) is True
assert [l for l in envp.read_text().splitlines() if not l.startswith("#")] == ["ANTHROPIC_API_KEY=sk-ant-api03-abc"]
scripted([], [])
assert su.ensure_env(path=envp) is False, "an existing .env is kept without asking anything"
envp.write_text("ANTHROPIC_API_KEY=old\nWSR_EXTRA=1\n")               # gateway; URL cleaned; hand-added settings survive
scripted(["2", " https://gw.example.com/v1/messages/ ", "claude-sonnet-5-5"], ["sk-gateway-key"])
assert su.ensure_env(reconfigure=True, path=envp) is True
assert su.read_env(envp) == {"ANTHROPIC_API_KEY": "sk-gateway-key", "WSR_EXTRA": "1",
                             "ANTHROPIC_BASE_URL": "https://gw.example.com", "CLAUDE_MODEL": "claude-sonnet-5-5"}
scripted(["", ""], [""])                                              # reconfigure, Enter everywhere: keeps key, url, model
envp2 = envdir / ".env2"; envp2.write_text(envp.read_text())
scripted(["", "", ""], [""])
su.ensure_env(reconfigure=True, path=envp2)
assert su.read_env(envp2)["ANTHROPIC_API_KEY"] == "sk-gateway-key" and su.read_env(envp2)["ANTHROPIC_BASE_URL"] == "https://gw.example.com"
envp3 = envdir / ".env3"                                              # option 1 with a non-sk-ant key: 'use anyway? n' asks again
scripted(["1", "n", ""], ["gw-key-not-ant", "sk-ant-real"])
su.ensure_env(path=envp3)
assert su.read_env(envp3) == {"ANTHROPIC_API_KEY": "sk-ant-real"}
envp4 = envdir / ".env4"                                              # key with a space and a bad address are re-asked
scripted(["2", "gateway.example.com", "https://gw2.example.com", ""], ["bad key", "k2"])
su.ensure_env(path=envp4)
assert su.read_env(envp4) == {"ANTHROPIC_API_KEY": "k2", "ANTHROPIC_BASE_URL": "https://gw2.example.com", "CLAUDE_MODEL": "claude-sonnet-5-5"}
assert su.clean_url('"https://x.y/v1"/') == "https://x.y" and su.clean_key(" 'abc' ") == "abc"
print("setup .env ok: both modes, quotes/spaces/URL cleaned, saved values kept, bad input re-asked")

# packages are installed only when requirements.txt changed (so a git pull that adds one is picked up on next start)
calls = []
real_call = su.subprocess.call
su.subprocess.call = lambda cmd, *a, **k: (calls.append(cmd), 0)[1]
fake_py = tmp / "fakevenv" / "Scripts" / "python.exe"
req_ = tmp / "req.txt"; req_.write_text("flask\n")
assert su.sync_requirements(fake_py, req_) and len(calls) == 1 and (tmp / "fakevenv" / ".requirements.sha256").exists()
assert su.sync_requirements(fake_py, req_) and len(calls) == 1, "unchanged requirements: no reinstall"
req_.write_text("flask\nwaitress\n")
assert su.sync_requirements(fake_py, req_) and len(calls) == 2, "changed requirements: reinstall"
su.subprocess.call = lambda cmd, *a, **k: 1
req_.write_text("flask\nwaitress\nnewpkg\n")
assert su.sync_requirements(fake_py, req_) is False, "a failed install is reported"
su.subprocess.call = real_call
print("setup packages ok: installs only when requirements.txt changed; failure reported")

# connection-test messages
real_run = su.subprocess.run
for out, ok_, word in (("OK\n", True, "Connected"), ("AUTH\n", False, "rejected the key"), ("CONNECT\n", False, "Could not reach"),
                       ("MODEL\n", False, "model name"), ("STATUS 400 bad thing\n", False, "bad thing"), ("", False, "no answer")):
    su.subprocess.run = lambda *a, _o=out, **k: _NS(stdout=_o)
    got = su.test_connection(python_exe="x", env=envp)
    assert got[0] is ok_ and word in got[1], (out, got)
su.subprocess.run = real_run
print("setup connection test ok: OK / bad key / unreachable / bad model / other errors give plain messages")

# desktop shortcut (into a temp 'desktop', never the real one)
if sys.platform == "win32":
    desk = tmp / "desk"; desk.mkdir()
    su._input = lambda prompt="": "y"
    assert su.ensure_shortcut(desktop=desk) == "created" and (desk / su.SHORTCUT_NAME).exists()
    target_ = su._powershell("(New-Object -ComObject WScript.Shell).CreateShortcut($env:WSR_LNK).TargetPath",
                             WSR_LNK=str(desk / su.SHORTCUT_NAME))
    assert Path(target_).name == "Start WSR.bat"
    assert su.ensure_shortcut(desktop=desk) == "exists", "running setup again doesn't duplicate or ask"
    print("setup shortcut ok: created with the right target; second run leaves it alone")
su._input, su._getpass = input, __import__("getpass").getpass

bat_ = Path("Start WSR.bat").read_text(); set_ = Path("Change WSR settings.bat").read_text()
assert "setup_app.py" in bat_ and ".env" in bat_ and "py -3" in bat_ and "run_app.py" in bat_ and "--reconfigure" in set_
print("launcher files ok")

print("ALL OK")
