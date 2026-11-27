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

    if GATEWAY:
        resp = client().messages.create(
            model=MODEL, max_tokens=6000, system=SYSTEM + JSON_SUFFIX, messages=messages,
        )
    else:
        resp = client().beta.messages.create(
            model=MODEL,
            max_tokens=6000,
            system=SYSTEM,
            messages=messages,
            output_config={"effort": "low", "format": {"type": "json_schema", "schema": SCHEMA}},
            # If a safety classifier declines, retry on a fallback model automatically.
            betas=["server-side-fallback-2026-07-01"],
            fallbacks="default",
        )

    if resp.stop_reason == "refusal":
        raise RuntimeError("Claude declined to process this content. Try rewording the input.")
    text = next((b.text for b in resp.content if b.type == "text"), "")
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
