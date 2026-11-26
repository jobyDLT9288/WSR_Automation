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
    return NS(stop_reason="end_turn", content=[NS(type="text", text=json.dumps(script.pop(0)))])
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
print("ALL OK")
