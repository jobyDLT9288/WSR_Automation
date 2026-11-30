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
    print("template upload ok (bad/duplicate rejected); analysis stored")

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
    pptx_builder.TEMPLATE_DIR = real_dir
else:
    print("template mode test skipped (no WTA_* template)")

print("ALL OK")
