"""All Claude API calls live here."""
import base64
import io
import json
import os

import anthropic
from PIL import Image

import storage

MODEL = os.environ.get("CLAUDE_MODEL", "claude-opus-5-5")

SYSTEM = """You help a project team prepare ONE slide of their Weekly Status Report (WSR).

You receive the slide title, the raw data the user entered, any images with the user's description of them, \
today's date, the user's chart preference, and (when the user allowed it) the same slide from one or more \
earlier reports, each labelled with its date.

Your job:
- Turn the material into concise, factual slide bullet points (typically 3-7 bullets, each under ~25 words).
- Only use facts present in the provided data or images. Never invent numbers, names or dates. If something is \
unclear or missing, ask about it in your reply instead of guessing.
- When earlier-report data is provided, include comparison bullets (what improved, worsened, is new, or is \
closed), quoting both values where numeric. With several earlier dates, describe the trend.
- Keep neutral, professional status-report tone.

Charts:
- The chart preference line says "not asked yet", "yes" or "no".
- If it is "not asked yet" and the data contains numbers that would read better as a chart (counts, percentages, \
budgets, durations, ...), set `chart_suggestion` to ONE sentence describing the chart you would make (type, what \
is on each axis, and whether it uses earlier-report data), phrased so it can be shown to the user as an offer. \
In `reply`, also ask whether they want that visualization. Leave `chart` null until they agree. If nothing \
is worth charting, leave `chart_suggestion` empty.
- If the preference is "yes" (or the user asks for a chart in the conversation), return the chart in `chart`. \
When earlier-report data is available, use it for comparison: e.g. a line chart across the earlier dates plus \
today, or a clustered bar comparing the same items then vs. now. Take values ONLY from the supplied data; if a \
needed value is missing for some date, leave that date out rather than inventing it.
- If the preference is "no", set `chart` null and `chart_suggestion` empty. Never mention charts again.
- `chart` fields: type is "bar", "line" or "pie"; `categories` are the x-axis labels (dates written as \
YYYY-MM-DD, or item names); each series has `name` and `values` with exactly one number per category; at most \
15 categories and 6 series; a pie has one series. When the slide already has a chart, return the COMPLETE \
current chart (with any change the user asked for), not a delta.

Headline: `headline` is ONE sentence (at most 70 characters) stating the slide's main takeaway with its key \
number, e.g. "83 of 86 incidents resolved; 3 P2s routed out". It must follow from the data. If the user already \
edited the headline (see "Current headline"), keep their wording unless they ask you to change it.

Always respond with JSON. `bullets` is the COMPLETE current list of slide bullets (apply any change the user \
asked for; never return only a delta). `reply` is a short message to the user (1-3 sentences) summarising what \
you did or asking your question. When you produce a first draft or a revision, end the reply by asking whether \
the points look good."""

CHART_SCHEMA = {
    "type": "object",
    "properties": {
        "type": {"type": "string", "enum": ["bar", "line", "pie"]},
        "title": {"type": "string"},
        "y_label": {"type": "string"},
        "categories": {"type": "array", "items": {"type": "string"}},
        "series": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {"name": {"type": "string"}, "values": {"type": "array", "items": {"type": "number"}}},
                "required": ["name", "values"],
                "additionalProperties": False,
            },
        },
    },
    "required": ["type", "title", "y_label", "categories", "series"],
    "additionalProperties": False,
}

SCHEMA = {
    "type": "object",
    "properties": {
        "reply": {"type": "string"},
        "headline": {"type": "string"},
        "bullets": {"type": "array", "items": {"type": "string"}},
        "chart_suggestion": {"type": "string"},
        "chart": {"anyOf": [{"type": "null"}, CHART_SCHEMA]},
    },
    "required": ["reply", "headline", "bullets", "chart_suggestion", "chart"],
    "additionalProperties": False,
}

_client = None


# A custom ANTHROPIC_BASE_URL means we're behind a gateway (LiteLLM, Vertex, Bedrock, ...).
# Those often reject the `anthropic-version` header and the newer beta features, so keep
# requests minimal there.
GATEWAY = bool(os.environ.get("ANTHROPIC_BASE_URL"))

JSON_SUFFIX = (
    "\n\nRespond with ONLY a JSON object, no markdown fences, in exactly this shape: "
    '{"reply": "<short message>", "headline": "<one sentence, max 70 chars>", "bullets": ["<bullet>", ...], "chart_suggestion": "<sentence or empty string>", '
    '"chart": null or {"type": "bar|line|pie", "title": "...", "y_label": "...", "categories": ["..."], '
    '"series": [{"name": "...", "values": [1, 2]}]}}'
)


def client() -> anthropic.Anthropic:
    global _client
    if _client is None:
        # reads ANTHROPIC_API_KEY / ANTHROPIC_AUTH_TOKEN and ANTHROPIC_BASE_URL
        if GATEWAY:
            _client = anthropic.Anthropic(default_headers={"anthropic-version": anthropic.Omit()})
        else:
            _client = anthropic.Anthropic()
    return _client


def _parse_json(text: str) -> dict:
    start, end = text.find("{"), text.rfind("}")
    if start == -1 or end <= start:
        raise json.JSONDecodeError("no object", text, 0)
    return json.loads(text[start : end + 1])


def _image_block(day: str, filename: str) -> dict:
    img = Image.open(storage.image_dir(day) / filename)
    img.thumbnail((1568, 1568))
    buf = io.BytesIO()
    img.convert("RGB").save(buf, "JPEG", quality=85)
    return {
        "type": "image",
        "source": {
            "type": "base64",
            "media_type": "image/jpeg",
            "data": base64.standard_b64encode(buf.getvalue()).decode(),
        },
    }


def _context_message(report: dict, index: int, slide: dict) -> dict:
    entries = storage.history_entries(report, index, slide["title"])
    used = storage.select_history(entries, slide["history"])
    decision = {"yes": "yes", "no": "no"}.get(slide["chart_decision"], "not asked yet")

    parts = [
        f"Today's date: {report['date']}",
        f"Slide {index + 1} title: {slide['title'] or '(untitled)'}",
        f"Chart preference: {decision}",
        f"Current headline: {slide.get('headline') or '(none yet)'}",
        "",
        "Raw data entered by the user (today):",
        slide["raw_text"].strip() or "(none)",
    ]
    if slide["chart"]:
        parts += ["", "Chart currently on the slide:", json.dumps(slide["chart"])]

    if used:
        parts += ["", f"Earlier reports the user allowed you to use ({len(used)}), oldest first:"]
        for d, h in used:
            parts += [
                "",
                f"=== Report dated {d} ===",
                f"Title: {h['title']}",
                "Bullets accepted then:",
                *[f"- {b}" for b in h["bullets"]],
                "Raw data then:",
                h["raw_text"].strip() or "(none)",
            ]
    elif entries and slide["history"].get("mode") != "off":
        parts += ["", "Earlier reports exist but none fall in the date range the user selected, so there is no comparison data."]
    elif entries:
        parts += ["", "The user chose not to use earlier reports for this slide. Do not compare or chart history."]
    else:
        parts += ["", "No earlier report exists for this slide, so no comparison is possible."]

    content = [{"type": "text", "text": "\n".join(parts)}]
    for im in slide["images"]:
        content.append(_image_block(report["date"], im["file"]))
        content.append({"type": "text", "text": f"(Description of the image above: {im['description'] or 'none given'})"})
    content.append({"type": "text", "text": "Compile the slide bullet points." if not slide["chat"] else "Here is the slide material again, followed by our conversation so far."})
    return {"role": "user", "content": content}


def _call(system: str, json_suffix: str, schema: dict, messages: list, max_tokens: int = 6000) -> str:
    """One Claude request that must answer in JSON. Returns the response text; raises on refusal."""
    if GATEWAY:
        # gateways (LiteLLM/Vertex/...) get a plain request; JSON is requested in the prompt instead
        resp = client().messages.create(
            model=MODEL, max_tokens=max_tokens, system=system + json_suffix, messages=messages,
        )
    else:
        resp = client().beta.messages.create(
            model=MODEL,
            max_tokens=max_tokens,
            system=system,
            messages=messages,
            output_config={"effort": "low", "format": {"type": "json_schema", "schema": schema}},
            # If a safety classifier declines, retry on a fallback model automatically.
            betas=["server-side-fallback-2026-07-01"],
            fallbacks="default",
        )
    if resp.stop_reason == "refusal":
        raise RuntimeError("Claude declined to process this content. Try rewording the input.")
    if resp.stop_reason == "max_tokens":
        raise RuntimeError("Claude's answer was cut off because it was too long. Try a smaller data file "
                           "or fewer slides, or split the work.")
    return next((b.text for b in resp.content if b.type == "text"), "")


STYLE_SYSTEM = """You look at an image of a presentation slide (or a design mock-up) and describe its visual style \
so a program can recreate that STYLE for a different slide, using a limited toolkit. Describe how it looks, not \
what it says.

- `layout`: the closest match for how content is arranged: "text_left_visual_right" (text/bullets on the left, \
chart or picture on the right), "visual_left_text_right", "text_top_visual_bottom", "text_only" (no chart or \
picture, text spans the width), or "two_column_text" (text split into two columns).
- Colours are 6-digit hex without '#', sampled from the image: `background` (slide background), `title_color`, \
`accent_color` (small labels, bullets, highlights, card edges), `text_color` (body text), and `palette` (3-6 colours \
used for charts or the main graphic elements, most prominent first). Make sure `text_color` and `title_color` \
contrast with `background`.
- `title_align`: "left" or "center". `title_size`: "small", "medium" or "large" relative to the slide.
- `bullet_style`: "dots", "numbers", "cards" (each point in its own box or tile), or "none" (plain lines).
- `uppercase_label`: true if a small all-caps label sits above the title.
- `notes`: one short sentence summarising the look (e.g. "Dark navy background, centred title, orange accent, \
points in cards"). Mention anything important you could not reproduce, such as a special font or illustration."""

STYLE_SCHEMA = {
    "type": "object",
    "properties": {
        "layout": {"type": "string", "enum": ["text_left_visual_right", "visual_left_text_right",
                                              "text_top_visual_bottom", "text_only", "two_column_text"]},
        "background": {"type": "string"},
        "title_color": {"type": "string"},
        "accent_color": {"type": "string"},
        "text_color": {"type": "string"},
        "palette": {"type": "array", "items": {"type": "string"}},
        "title_align": {"type": "string", "enum": ["left", "center"]},
        "title_size": {"type": "string", "enum": ["small", "medium", "large"]},
        "bullet_style": {"type": "string", "enum": ["dots", "numbers", "cards", "none"]},
        "uppercase_label": {"type": "boolean"},
        "notes": {"type": "string"},
    },
    "required": ["layout", "background", "title_color", "accent_color", "text_color", "palette", "title_align",
                 "title_size", "bullet_style", "uppercase_label", "notes"],
    "additionalProperties": False,
}

STYLE_JSON_SUFFIX = (
    "\n\nRespond with ONLY a JSON object, no markdown fences, in exactly this shape: "
    '{"layout": "...", "background": "RRGGBB", "title_color": "RRGGBB", "accent_color": "RRGGBB", '
    '"text_color": "RRGGBB", "palette": ["RRGGBB", ...], "title_align": "left|center", '
    '"title_size": "small|medium|large", "bullet_style": "dots|numbers|cards|none", '
    '"uppercase_label": true, "notes": "..."}'
)


def analyze_style(day: str, filename: str) -> dict:
    """Read a reference image and return a validated style spec (see style_spec.py)."""
    import style_spec
    messages = [{"role": "user", "content": [
        _image_block(day, filename),
        {"type": "text", "text": "Describe the visual style of this slide."},
    ]}]
    text = _call(STYLE_SYSTEM, STYLE_JSON_SUFFIX, STYLE_SCHEMA, messages)
    try:
        spec = style_spec.validate(_parse_json(text))
    except json.JSONDecodeError:
        spec = None
    if spec is None:
        raise RuntimeError("Claude returned an unreadable style description; please try again.")
    return spec


def chat(report: dict, index: int, slide: dict, user_message: str | None) -> dict:
    """Run one turn. Returns reply, bullets, chart_suggestion, chart (unvalidated) and raw JSON."""
    messages = [_context_message(report, index, slide)]
    for turn in slide["chat"]:
        messages.append({"role": turn["role"], "content": turn.get("raw") or turn["content"]})
    if user_message:
        messages.append({"role": "user", "content": user_message})
    if messages[-1]["role"] != "user":
        # Newer models reject a conversation that ends on an assistant turn (no prefill).
        messages.append({"role": "user", "content": "Please continue and return the current slide points."})

    text = _call(SYSTEM, JSON_SUFFIX, SCHEMA, messages)
    try:
        data = _parse_json(text)
        reply, bullets = str(data["reply"]), [str(b) for b in data["bullets"]]
    except (json.JSONDecodeError, KeyError, TypeError):
        raise RuntimeError("Claude returned an unreadable response; please try again.")
    suggestion = str(data.get("chart_suggestion") or "")
    headline = str(data.get("headline") or "").strip()
    chart = data.get("chart")
    return {
        "reply": reply, "headline": headline, "bullets": bullets, "chart_suggestion": suggestion, "chart": chart,
        "raw": json.dumps({"reply": reply, "headline": headline, "bullets": bullets,
                           "chart_suggestion": suggestion, "chart": chart}, ensure_ascii=False),
    }


# ============================================================ template mode
ANALYZE_SYSTEM = """You are shown the structure of an existing PowerPoint report deck. For every slide you get its \
editable elements, each with an id: text boxes (as paragraphs, each a list of runs), charts (type, categories, \
series with their current values) and tables (rows of cell text). Pictures and decorative shapes are omitted.

Explain, slide by slide, what DATA this deck holds, so its owner knows exactly what information must be supplied \
to refresh the deck for a new period. Be concrete and use the deck's own wording and figures as examples.

For each slide give:
- `topic`: a short name for what the slide covers, e.g. "Incident data" or "Backlog by age".
- `summary`: one sentence on what the slide says.
- `data_points`: every distinct piece of data on the slide, as `label` (e.g. "Incidents received"), `kind` ("kpi" for a \
headline number, "text" for a data-driven sentence or heading, "chart", "table", or "period" for dates / reporting \
period), `element_ids` (the ids that carry it), `example` (the current value, brief) and `data_needed` (what raw \
information is needed to recompute it, e.g. "Count of incidents opened in the period").
- `static_elements`: short descriptions of text that does not depend on the data and would stay the same \
(section labels, confidentiality notices, branding, axis captions). Do not list ids here.

Also give `deck_summary`: two sentences on what the whole deck is and the reporting rhythm it implies. Cover every \
slide, in order, and mention nothing that is not in the structure you were given."""

ANALYZE_SCHEMA = {
    "type": "object",
    "properties": {
        "deck_summary": {"type": "string"},
        "slides": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "slide": {"type": "integer"},
                    "topic": {"type": "string"},
                    "summary": {"type": "string"},
                    "data_points": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "label": {"type": "string"},
                                "kind": {"type": "string", "enum": ["kpi", "text", "chart", "table", "period"]},
                                "element_ids": {"type": "array", "items": {"type": "string"}},
                                "example": {"type": "string"},
                                "data_needed": {"type": "string"},
                            },
                            "required": ["label", "kind", "element_ids", "example", "data_needed"],
                            "additionalProperties": False,
                        },
                    },
                    "static_elements": {"type": "array", "items": {"type": "string"}},
                },
                "required": ["slide", "topic", "summary", "data_points", "static_elements"],
                "additionalProperties": False,
            },
        },
    },
    "required": ["deck_summary", "slides"],
    "additionalProperties": False,
}

ANALYZE_SUFFIX = (
    "\n\nRespond with ONLY a JSON object, no markdown fences, in exactly this shape: "
    '{"deck_summary": "...", "slides": [{"slide": 1, "topic": "...", "summary": "...", "data_points": '
    '[{"label": "...", "kind": "kpi|text|chart|table|period", "element_ids": ["s1:3"], "example": "...", '
    '"data_needed": "..."}], "static_elements": ["..."]}]}'
)


def analyze_template(inv: list[dict]) -> dict:
    """Ask Claude what data each slide of an existing deck holds."""
    messages = [{"role": "user", "content": [{"type": "text", "text":
        "Structure of the deck:\n" + json.dumps(inv, ensure_ascii=False)}]}]
    text = _call(ANALYZE_SYSTEM, ANALYZE_SUFFIX, ANALYZE_SCHEMA, messages, max_tokens=16000)
    try:
        data = _parse_json(text)
        slides = [{
            "slide": int(s["slide"]), "topic": str(s["topic"]), "summary": str(s["summary"]),
            "static_elements": [str(x) for x in s.get("static_elements", [])],
            "data_points": [{
                "label": str(d["label"]), "kind": str(d.get("kind", "text")),
                "element_ids": [str(i) for i in d.get("element_ids", [])],
                "example": str(d.get("example", "")), "data_needed": str(d.get("data_needed", "")),
            } for d in s.get("data_points", [])],
        } for s in data["slides"]]
        return {"deck_summary": str(data.get("deck_summary", "")), "slides": slides}
    except (json.JSONDecodeError, KeyError, TypeError, ValueError):
        raise RuntimeError("Claude returned an unreadable breakdown of the template; please try again.")


FILL_SYSTEM = """You refresh an existing PowerPoint report deck with NEW data. The deck's design must not change: \
you only supply new values for the elements whose content depends on the data. You are given:
- the deck's elements per slide (id, text as paragraphs of runs, charts with categories and series, tables as rows) \
holding LAST period's values;
- a short breakdown of what each slide covers (topics and data points);
- the new data: exact statistics computed by a program, followed by the raw file contents;
- the new reporting period and optional notes from the user.

The new data is usually RAW EXPORTS, one per sheet, named for what they hold (Incidents, Change Requests, Service \
Requests, Vulnerabilities, ... and any others the team adds), plus a Report_Info sheet (period, preparer) and a Notes \
sheet (context nobody exports: change restrictions, KT status, next steps). Most figures in the deck, such as KPIs, \
daily or weekly trends, breakdowns by category or priority, ageing buckets and totals, are NOT typed anywhere: derive \
them from the raw rows, using the program-computed statistics for every count (they include per-day and per-week \
counts of date columns). A sheet's name tells you what its rows are.

Each Excel file begins with an INDEX block written by the data owner: for every sheet its number, name, what it \
contains, how many data rows it has and any notes on how to read it. Treat the index as authoritative for what a \
sheet is and what its columns mean. A sheet marked NOT LISTED is known only by its name; an empty sheet means no \
data this time. The template analysis tells you what each figure needs. Where a data point carries an OWNER'S \
INSTRUCTION, follow it exactly: it defines how that figure must be worked out, and it overrides your own reading \
of what the figure means.

Rules:
- Everything in the deck that the new data covers is STALE and must be replaced. Never leave last period's number, \
date or claim in place for something the data speaks to.
- Use ONLY facts in the new data or the user's notes. Never invent or estimate figures. For counts and totals use \
the program-computed statistics, do not recount rows yourself. If an item needs data you were not given, do not \
update it; list it in `not_found` with what is missing.
- Headlines and sentences that state a finding (e.g. "WTA resolved 83 of 86 incidents; 3 P2s routed out") must be \
rewritten so they are TRUE for the new figures, in the same style and about the same length. If the story changed \
(a trend reversed, a target was missed), say so.
- Keep text that does not depend on the data exactly as it is: labels, section names, branding, notices, units, \
axis captions, tone. Dates and the reporting period must be updated to the new period, in the same format as the \
original (for example the same dash style).
- Text updates must keep the structure: the same number of paragraphs and, in each paragraph, the same number of \
runs as the original. Put the new words into the runs that held the corresponding old words; repeat a run unchanged \
if nothing in it changes. Keep number formats (thousands separators, percent signs, decimals).
- Charts: give the complete new categories and series (names and one number per category per series). Keep the same \
kind of categories (e.g. weekly buckets stay weekly; roll the window forward). Keep series names unless the data \
renamed them. Tables: give all rows including the header row, with the same columns, most important first. Each \
table has `max_rows`, the most rows that fit on its slide without covering other content: never exceed it. If the \
data has more rows than that, merge or summarise rows (e.g. group small items) and say so in `summary`.
- Only include elements that actually change. Leave out unchanged ones.
- `summary`: two or three sentences telling the user what you refreshed and anything they should double check."""

FILL_SCHEMA = {
    "type": "object",
    "properties": {
        "text_updates": {"type": "array", "items": {
            "type": "object",
            "properties": {"id": {"type": "string"},
                           "paragraphs": {"type": "array", "items": {"type": "array", "items": {"type": "string"}}}},
            "required": ["id", "paragraphs"], "additionalProperties": False}},
        "chart_updates": {"type": "array", "items": {
            "type": "object",
            "properties": {"id": {"type": "string"},
                           "categories": {"type": "array", "items": {"type": "string"}},
                           "series": {"type": "array", "items": {
                               "type": "object",
                               "properties": {"name": {"type": "string"},
                                              "values": {"type": "array", "items": {"type": "number"}}},
                               "required": ["name", "values"], "additionalProperties": False}}},
            "required": ["id", "categories", "series"], "additionalProperties": False}},
        "table_updates": {"type": "array", "items": {
            "type": "object",
            "properties": {"id": {"type": "string"},
                           "rows": {"type": "array", "items": {"type": "array", "items": {"type": "string"}}}},
            "required": ["id", "rows"], "additionalProperties": False}},
        "not_found": {"type": "array", "items": {
            "type": "object",
            "properties": {"id": {"type": "string"}, "what": {"type": "string"}},
            "required": ["id", "what"], "additionalProperties": False}},
        "summary": {"type": "string"},
    },
    "required": ["text_updates", "chart_updates", "table_updates", "not_found", "summary"],
    "additionalProperties": False,
}

FILL_SUFFIX = (
    "\n\nRespond with ONLY a JSON object, no markdown fences, in exactly this shape: "
    '{"text_updates": [{"id": "s2:5", "paragraphs": [["run", "run"], ["run"]]}], '
    '"chart_updates": [{"id": "s2:9", "categories": ["..."], "series": [{"name": "...", "values": [1, 2]}]}], '
    '"table_updates": [{"id": "s4:11", "rows": [["header", "header"], ["cell", "cell"]]}], '
    '"not_found": [{"id": "s5:3", "what": "..."}], "summary": "..."}'
)


def fill_template(inv: list[dict], analysis: dict | None, data_text: str, profile_text: str,
                  period: str, notes: str, today: str) -> dict:
    """Ask Claude for new values for a deck's data-driven elements. Returns the raw (unvalidated) plan pieces."""
    parts = [f"Today's date: {today}", f"New reporting period: {period or '(not given - infer it from the data)'}"]
    if notes.strip():
        parts += ["", "Notes from the user:", notes.strip()]
    if analysis:
        parts += ["", "What each slide covers and what data each figure needs (from the template analysis):"]
        for s in analysis["slides"]:
            parts.append(f"- Slide {s['slide']} ({s['topic']}): {s['summary']}")
            for d in s["data_points"]:
                line = f"    * {d['label']} [{', '.join(d['element_ids'])}] needs: {d['data_needed']}"
                if d.get("instruction"):
                    line += f"  || OWNER'S INSTRUCTION (follow it exactly): {d['instruction']}"
                parts.append(line)
    parts += ["", "Deck elements holding last period's values:", json.dumps(inv, ensure_ascii=False), ""]
    if profile_text.strip():
        parts += ["Exact statistics computed by the program from the uploaded spreadsheets (use these for counts "
                  "and totals):", profile_text.strip(), ""]
    parts += ["New data, raw file contents:", data_text]
    messages = [{"role": "user", "content": [{"type": "text", "text": "\n".join(parts)}]}]
    text = _call(FILL_SYSTEM, FILL_SUFFIX, FILL_SCHEMA, messages, max_tokens=16000)
    try:
        data = _parse_json(text)
    except json.JSONDecodeError:
        raise RuntimeError("Claude returned an unreadable result; please try again.")
    return data


# ------------------------------------------------------------ new slides in template mode
# Two steps so the slide can never disagree with its chart:
#   1. plan_new_slides: Claude decides HOW to build each slide's numbers (a query the program runs exactly).
#   2. write_new_slides: Claude writes the headline and bullets from the tables the program computed.
CHART_TYPES = ["bar", "barh", "stacked", "line", "area", "pie", "doughnut", "none"]
CHART_TYPE_HELP = {"bar": "vertical columns", "barh": "horizontal bars", "stacked": "stacked columns",
                   "line": "line", "area": "area", "pie": "pie", "doughnut": "doughnut", "none": "no chart",
                   "auto": "you choose"}

PLAN_SYSTEM = """You plan NEW slides for an existing report deck. For each slide the owner gives a heading, a \
description of what the slide should show and what they expect from it, and a chart type. You also get the data \
files (exact program-computed statistics, then the raw contents).

Each Excel file begins with an INDEX block saying what every sheet holds (and any notes on its columns): use it to \
choose the right sheet and columns.

You do NOT calculate the numbers. You write queries, and the program runs them exactly on the spreadsheet. A query \
groups the rows of one sheet:
- `source` (file name) and `sheet` (sheet name), exactly as in the statistics;
- `x`: the column to group by (the chart's categories), with `x_bucket` "day", "week" or "month" when x is a date and \
you want a time series, otherwise "none";
- `series`: an optional second column to split by ("" for none);
- `measure`: "count" (number of rows), or "sum" / "mean" of a numeric `value` column ("" for count);
- `filters`: rows to keep, each {column, op, value} with op one of eq, ne, in (comma separated values), contains, \
gte, lte, not_empty, is_empty (dates as YYYY-MM-DD);
- `sort`: "x" or "value_desc"; `top_n`: keep only the first N groups (0 = all). Use top_n for rankings and to keep \
pie charts to about six slices.
Use column names exactly as listed. Give each query a short `label`.

Every requested slide WILL be built, so plan the best slide you can from whatever the data does contain, even when \
it is thin. For each slide return:
- `status`: "ok" when the data fully covers what was asked; "partial" when only some of it is in the data (plan \
queries for the part that is there, and say in `reason` exactly what is missing); "no_data" only when nothing in the \
files relates to the request (say in `reason` what you looked for and did not find). Never invent data, and never \
stretch an unrelated column to fit. Leave `reason` empty when status is ok.
- `chart_type`: if the owner picked one, use EXACTLY that. If they chose "auto", pick the best: a time series -> \
line or bar; shares of a whole in up to six parts -> pie; rankings or long names -> barh; a split of each category \
-> stacked. "none" means no chart (you may still write queries for numbers to quote). Pie and doughnut use one \
series.
- `chart_title` (short) and `y_label` (what the numbers are, e.g. "Incidents").
- `queries` (at most three) and `chart_query`: the label of the query that feeds the chart ("" if no chart).
- `manual_table`: ONLY when the numbers must come from non-spreadsheet text (a Word/PDF/text file). Then give the \
categories and series values you read from the text; otherwise leave `categories` and `series` empty."""

_QUERY_SCHEMA = {
    "type": "object",
    "properties": {
        "label": {"type": "string"}, "source": {"type": "string"}, "sheet": {"type": "string"},
        "x": {"type": "string"}, "x_bucket": {"type": "string", "enum": ["none", "day", "week", "month"]},
        "series": {"type": "string"}, "measure": {"type": "string", "enum": ["count", "sum", "mean"]},
        "value": {"type": "string"},
        "filters": {"type": "array", "items": {
            "type": "object",
            "properties": {"column": {"type": "string"},
                           "op": {"type": "string", "enum": ["eq", "ne", "in", "contains", "gte", "lte", "not_empty", "is_empty"]},
                           "value": {"type": "string"}},
            "required": ["column", "op", "value"], "additionalProperties": False}},
        "sort": {"type": "string", "enum": ["x", "value_desc"]}, "top_n": {"type": "integer"},
    },
    "required": ["label", "source", "sheet", "x", "x_bucket", "series", "measure", "value", "filters", "sort", "top_n"],
    "additionalProperties": False,
}

PLAN_SCHEMA = {
    "type": "object",
    "properties": {"slides": {"type": "array", "items": {
        "type": "object",
        "properties": {
            "id": {"type": "string"}, "status": {"type": "string", "enum": ["ok", "partial", "no_data"]}, "reason": {"type": "string"},
            "chart_type": {"type": "string", "enum": CHART_TYPES}, "chart_title": {"type": "string"},
            "y_label": {"type": "string"}, "queries": {"type": "array", "items": _QUERY_SCHEMA},
            "chart_query": {"type": "string"},
            "manual_table": {"type": "object", "properties": {
                "categories": {"type": "array", "items": {"type": "string"}},
                "series": {"type": "array", "items": {
                    "type": "object",
                    "properties": {"name": {"type": "string"}, "values": {"type": "array", "items": {"type": "number"}}},
                    "required": ["name", "values"], "additionalProperties": False}}},
                "required": ["categories", "series"], "additionalProperties": False},
        },
        "required": ["id", "status", "reason", "chart_type", "chart_title", "y_label", "queries", "chart_query", "manual_table"],
        "additionalProperties": False}}},
    "required": ["slides"], "additionalProperties": False,
}

PLAN_SUFFIX = (
    "\n\nRespond with ONLY a JSON object, no markdown fences, in exactly this shape: "
    '{"slides": [{"id": "...", "status": "ok|partial|no_data", "reason": "", "chart_type": "bar|barh|stacked|line|area|pie|doughnut|none", '
    '"chart_title": "...", "y_label": "...", "queries": [{"label": "...", "source": "file.xlsx", "sheet": "Sheet", '
    '"x": "Column", "x_bucket": "none|day|week|month", "series": "", "measure": "count|sum|mean", "value": "", '
    '"filters": [{"column": "...", "op": "eq", "value": "..."}], "sort": "x|value_desc", "top_n": 0}], '
    '"chart_query": "label", "manual_table": {"categories": [], "series": []}}]}'
)


def _slide_requests(specs: list[dict]) -> str:
    lines = []
    for s in specs:
        want = s.get("chart_type", "auto")
        lines.append(f"- id {s['id']}: heading \"{s['heading']}\"\n  what the owner wants: {s['description']}\n"
                     f"  chart type chosen: {want} ({CHART_TYPE_HELP.get(want, want)})")
    return "\n".join(lines)


def plan_new_slides(specs: list[dict], data_text: str, profile_text: str, period: str, notes: str) -> list[dict]:
    """Step 1: how to build the data for each requested slide. Returns one plan dict per spec (same ids)."""
    parts = [f"Reporting period: {period or '(not given)'}"]
    if notes.strip():
        parts += ["Notes from the user:", notes.strip()]
    parts += ["", "Slides to plan:", _slide_requests(specs), ""]
    if profile_text.strip():
        parts += ["Exact statistics computed by the program from the spreadsheets:", profile_text.strip(), ""]
    parts += ["Raw file contents:", data_text]
    messages = [{"role": "user", "content": [{"type": "text", "text": "\n".join(parts)}]}]
    text = _call(PLAN_SYSTEM, PLAN_SUFFIX, PLAN_SCHEMA, messages, max_tokens=12000)
    try:
        slides = _parse_json(text)["slides"]
        return [s for s in slides if isinstance(s, dict) and s.get("id") in {sp["id"] for sp in specs}]
    except (json.JSONDecodeError, KeyError, TypeError):
        raise RuntimeError("Claude returned an unreadable plan for the new slides; please try again.")


WRITE_SYSTEM = """You write the text of NEW slides for an existing report deck. For each slide you get the owner's \
heading and description, and the exact tables the program computed from their data. Use ONLY the numbers in those \
tables; never recompute or estimate. You also get examples of the deck's existing labels and headlines, so match \
their tone and length.

For each slide return:
- `kicker`: a short section label (at most 40 characters) based on the heading.
- `headline`: ONE sentence, at most 70 characters, that states the main finding with its key number, e.g. \
"High-priority incidents made up 81% of the week's tickets". It must be true for the tables.
- `bullets`: 3 to 5 points, each at most 25 words, with the facts the owner asked for (peaks, shares, comparisons, \
changes, outliers), quoting figures from the tables.
- `derivation`: one sentence on how the numbers were obtained, e.g. "Count of incidents per day from the Incident \
sheet, split by priority." If a table failed to compute or the tables don't show what the owner asked for, say so \
here plainly instead of filling the gap. (`derivation` is shown to the owner next to the slide, never on it.)

Every slide is built, even when the data is incomplete. Each slide has a DATA STATUS. The status is reported to the \
owner separately, OUTSIDE the slide, so the slide itself must never mention missing or unavailable data, a data \
gap, or anything to be added later: no bullet, headline or label about it. Write it as an ordinary slide.
- COMPLETE: write it normally.
- PARTIAL: write the slide from what the tables DO show, as if that were the whole brief. Say nothing about the part \
that is missing and do not estimate it.
- NONE: there are no tables. Write a clean outline slide: the headline is simply the topic taken from the heading \
(a label, not a finding), and 2 or 3 bullets are short topic labels for what the slide is meant to cover (e.g. \
"Satisfaction score by team", "Change on the previous period"), taken from the owner's description. They must be \
labels, not statements of fact: no numbers, no results, no claims. Never write that data is unavailable.
Neutral, professional status-report tone."""

WRITE_SCHEMA = {
    "type": "object",
    "properties": {"slides": {"type": "array", "items": {
        "type": "object",
        "properties": {"id": {"type": "string"}, "kicker": {"type": "string"}, "headline": {"type": "string"},
                       "bullets": {"type": "array", "items": {"type": "string"}}, "derivation": {"type": "string"}},
        "required": ["id", "kicker", "headline", "bullets", "derivation"], "additionalProperties": False}}},
    "required": ["slides"], "additionalProperties": False,
}

WRITE_SUFFIX = (
    "\n\nRespond with ONLY a JSON object, no markdown fences, in exactly this shape: "
    '{"slides": [{"id": "...", "kicker": "...", "headline": "...", "bullets": ["..."], "derivation": "..."}]}'
)


def write_new_slides(items: list[dict], style_examples: list[str], period: str) -> list[dict]:
    """Step 2: headline/bullets from computed tables. items: [{"spec": spec, "tables": [table, ...], "problems": [str]}]"""
    parts = [f"Reporting period: {period or '(not given)'}", "",
             "Examples of the deck's existing labels and headlines:", *[f"- {e}" for e in style_examples[:10]], ""]
    for it in items:
        sp = it["spec"]
        parts += [f"=== Slide id {sp['id']} ===", f"Heading: {sp['heading']}", f"What the owner wants: {sp['description']}",
                  f"DATA STATUS: {it.get('data_status', 'complete').upper()}"
                  + (f" - {it['data_reason']}" if it.get("data_reason") else "")]
        for t in it["tables"]:
            parts += [f"Table '{t['label']}': {t['description']} ({t['rows_used']} rows used)",
                      "  categories: " + json.dumps(t["categories"], ensure_ascii=False)]
            parts += [f"  series '{s['name']}': " + json.dumps(s["values"]) for s in t["series"]]
        for p in it["problems"]:
            parts.append("PROBLEM: " + p)
        parts.append("")
    messages = [{"role": "user", "content": [{"type": "text", "text": "\n".join(parts)}]}]
    text = _call(WRITE_SYSTEM, WRITE_SUFFIX, WRITE_SCHEMA, messages, max_tokens=8000)
    try:
        return [s for s in _parse_json(text)["slides"] if isinstance(s, dict)]
    except (json.JSONDecodeError, KeyError, TypeError):
        raise RuntimeError("Claude returned unreadable slide text; please try again.")
