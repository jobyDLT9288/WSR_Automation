"""Build the final deck from a stored .pptx template + accepted slides.

Two kinds of template are supported:

* layout templates   - real slide layouts with title/body placeholders (normal PowerPoint templates).
* designed decks     - a finished report whose slides are made of positioned shapes on a blank layout
                       (no placeholders). We keep its cover slide, copy the header/footer shapes
                       (Kicker, Title, Footer rule, Footer, Page number) from one of its content slides
                       onto every new slide, and put our content in the space between them.
"""
import copy
import io
import math
from datetime import date
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

import storage

TEMPLATE_DIR = Path(__file__).parent / "ppt_templates"
TEMPLATE_DIR.mkdir(exist_ok=True)

IN = 914400
DEFAULT_REPORT_TITLE = "Weekly Status Report"
CHROME = ["Kicker", "Title", "Footer rule", "Footer", "Page number"]  # shapes copied from a content slide


def list_templates() -> list[str]:
    return sorted(p.name for p in TEMPLATE_DIR.glob("*.pptx") if not p.name.startswith("~$"))


def _make_default() -> Presentation:
    """python-pptx's built-in template is 4:3; make it 16:9 and stretch the placeholders to match."""
    prs = Presentation()
    k = 12192000 / prs.slide_width
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    shapes = list(prs.slide_master.shapes)
    for layout in prs.slide_layouts:
        shapes += list(layout.shapes)
    for sh in shapes:
        # only shapes with their own position; scaling inherited ones would zero their height
        if sh._element.spPr.xfrm is not None:
            sh.left, sh.width = int(sh.left * k), int(sh.width * k)
    return prs


def _is_legacy_default(path: Path) -> bool:
    """The first version of default.pptx: 16:9 slide but unscaled 4:3 placeholders (title 8229600 wide)."""
    prs = Presentation(path)
    return prs.slide_width == 12192000 and any(
        sh.is_placeholder and sh.width == 8229600 for sh in prs.slide_master.shapes)


def ensure_default_template() -> None:
    """Create a plain default template if the folder has none (and repair our own early default)."""
    path = TEMPLATE_DIR / "default.pptx"
    if path.exists() and _is_legacy_default(path):
        _make_default().save(path)
        return
    if not list_templates():
        _make_default().save(path)


# ---------------------------------------------------------------- shared helpers
def _drop_slides(prs, keep: int = 0):
    """Remove all slides after the first `keep` ones (their parts are not saved once unreferenced)."""
    ids = prs.slides._sldIdLst
    for sld in list(ids)[keep:]:
        prs.part.drop_rel(sld.rId)
        ids.remove(sld)


def _has_placeholder_layout(prs) -> bool:
    for layout in prs.slide_layouts:
        idxs = {ph.placeholder_format.idx for ph in layout.placeholders}
        if 0 in idxs and 1 in idxs:
            return True
    return False


def _long_date(iso: str) -> str:
    d = date.fromisoformat(iso)
    return f"{d.day} {d.strftime('%B %Y')}"


def _period_text(report: dict) -> str:
    return (report.get("period") or "").strip() or _long_date(report["date"])


def build(template_name: str, report: dict) -> io.BytesIO:
    path = TEMPLATE_DIR / Path(template_name).name  # strip any directory parts
    if not path.exists():
        raise FileNotFoundError(f"Template not found: {template_name}")
    prs = Presentation(path)
    if not _has_placeholder_layout(prs) and len(prs.slides) >= 2:
        _build_designed_deck(prs, report)
    else:
        _build_with_layouts(prs, report)
    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out


# ---------------------------------------------------------------- layout templates
def _layout(prs):
    """Pick a 'title + body' layout; fall back to layout 1 / 0."""
    for layout in prs.slide_layouts:
        if layout.name.lower() == "title and content":
            return layout
    return prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else prs.slide_layouts[0]


def _body_placeholder(slide):
    for ph in slide.placeholders:
        if ph.placeholder_format.idx != 0 and ph.has_text_frame:
            return ph
    return None


def _build_with_layouts(prs, report):
    _drop_slides(prs)

    # Title slide
    s = prs.slides.add_slide(prs.slide_layouts[0])
    if s.shapes.title is not None:
        s.shapes.title.text = report.get("title") or DEFAULT_REPORT_TITLE
    for ph in s.placeholders:
        if ph.placeholder_format.idx == 1 and ph.has_text_frame:
            ph.text = _period_text(report)

    content_layout = _layout(prs)
    sw, sh = prs.slide_width, prs.slide_height

    for slide_data in report["slides"]:
        if not slide_data["bullets"]:
            continue
        s = prs.slides.add_slide(content_layout)
        if s.shapes.title is not None:
            s.shapes.title.text = slide_data["title"] or "Update"
        body = _body_placeholder(s)
        images = slide_data["images"]
        chart = slide_data.get("chart")

        if body is not None:
            # A placeholder inherits its position from the layout. Setting only `width` makes python-pptx
            # create an xfrm with height 0, so read the inherited box first and write all four values back.
            left, top, width, height = body.left, body.top, body.width, body.height
            if not height:
                height = int(sh * 0.65)
            if images or chart:  # leave the right ~40% free for the chart / pictures
                width = min(width, int(sw * 0.52))
            body.left, body.top, body.width, body.height = left, top, width, height
            tf = body.text_frame
            tf.clear()
            tf.word_wrap = True
            for i, b in enumerate(slide_data["bullets"]):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.text = b
                p.font.size = Pt(18 if len(slide_data["bullets"]) <= 6 else 15)

        if images or chart:
            _place_right_column(s, report["date"], chart, images, body, sw, sh)


def _place_right_column(slide, day, chart, images, body, sw, sh):
    """Stack the chart (taller) and the images down the right-hand side of a layout-template slide."""
    left = (body.left + body.width + int(sw * 0.02)) if body is not None else int(sw * 0.55)
    top = body.top if body is not None else int(sh * 0.25)
    box_w = sw - left - int(sw * 0.05)
    if box_w < sw * 0.2:  # template body is too wide to leave room: use a fixed right-hand column
        left, box_w = int(sw * 0.55), int(sw * 0.40)
    total_h = body.height if body is not None else int(sh * 0.65)
    _place_stack(slide, day, chart, images, left, top, box_w, total_h, gap=int(sh * 0.02))


# ---------------------------------------------------------------- designed decks
def _by_name(slide) -> dict:
    out = {}
    for sh in slide.shapes:
        out.setdefault(sh.name, sh)  # names like "Label"/"Chart" repeat; first one wins
    return out


def _set_text(shape, text: str):
    """Replace a text box's text but keep the first run's formatting (font, size, colour)."""
    tf = shape.text_frame
    paras = tf.paragraphs
    for p in paras[1:]:
        p._p.getparent().remove(p._p)
    runs = paras[0].runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        paras[0].text = text


def _first_run_rgb(shape):
    try:
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                if r.font.color is not None and r.font.color.type is not None and r.font.color.rgb is not None:
                    return r.font.color.rgb
    except Exception:
        pass
    return None


def _fit_size(bullets, width_emu, height_emu) -> int:
    """Largest font size (pt) at which the bullets fit the box, estimated from average glyph width."""
    width_pt, height_pt = width_emu / 12700 - 20, height_emu / 12700
    for size in (16, 14, 12, 11, 10):
        chars_per_line = max(8, width_pt / (size * 0.52))
        lines = sum(math.ceil(max(len(b), 1) / chars_per_line) for b in bullets)
        needed = lines * size * 1.22 + len(bullets) * 8
        if needed <= height_pt:
            return size
    return 10


def _add_bullets(slide, bullets, left, top, width, height, color):
    box = slide.shapes.add_textbox(left, top, width, height)
    box.name = "Key points"
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP
    size = _fit_size(bullets, width, height)
    for i, b in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        run = p.add_run()
        run.text = b
        run.font.size = Pt(size)  # on the run, not the paragraph default: PowerPoint honours this reliably
        if color is not None:
            run.font.color.rgb = color
        p.space_after = Pt(8)
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", "228600")
        pPr.set("indent", "-228600")
        # schema order matters: the bullet element must come before tabLst/defRPr/extLst or PowerPoint drops it
        pPr.insert_element_before(pPr.makeelement(qn("a:buChar"), {"char": "•"}), "a:tabLst", "a:defRPr", "a:extLst")


def _build_designed_deck(prs, report):
    slides = list(prs.slides)
    cover = slides[0]
    ref = next((s for s in slides[1:] if set(CHROME) <= set(_by_name(s))), None)
    if ref is None:
        raise ValueError("This template has no content slide containing the shapes "
                         + ", ".join(CHROME) + ", so new slides can't be styled from it.")
    ref_shapes = _by_name(ref)
    chrome = [copy.deepcopy(ref_shapes[n]._element) for n in CHROME]

    # content area = between the headline and the footer rule, inside the headline's left/right edges
    t, rule = ref_shapes["Title"], ref_shapes["Footer rule"]
    area_left, area_w = t.left, t.width
    area_top = t.top + t.height + int(0.22 * IN)
    area_h = rule.top - int(0.12 * IN) - area_top

    body_color = _first_run_rgb(_by_name(cover).get("Title", ref_shapes["Title"])) or RGBColor.from_string("1B2B33")
    brand = [c for c in (_first_run_rgb(ref_shapes["Title"]), _first_run_rgb(ref_shapes["Kicker"]),
                         _first_run_rgb(ref_shapes["Footer"])) if c is not None]
    palette = brand + [RGBColor.from_string(h) for h in ("B4B8C0", "1F4E79", "7F9BA6")]
    label_color = brand[2] if len(brand) > 2 else body_color

    # the template's own period text ("16 – 22 November 2026" on its cover) is replaced everywhere
    cover_shapes = _by_name(cover)
    old_period = cover_shapes["Date"].text_frame.text.strip() if "Date" in cover_shapes else ""
    period = _period_text(report)
    if "Date" in cover_shapes:
        _set_text(cover_shapes["Date"], period)
    title = (report.get("title") or "").strip()
    if "Title" in cover_shapes and title and title != DEFAULT_REPORT_TITLE:
        _set_text(cover_shapes["Title"], title)

    footer_text = ref_shapes["Footer"].text_frame.text
    if old_period and old_period in footer_text:
        footer_text = footer_text.replace(old_period, period)
    elif "|" in footer_text:
        footer_text = footer_text.rsplit("|", 1)[0] + "|  " + period

    _drop_slides(prs, keep=1)  # keep only the cover
    layout = cover.slide_layout
    page = 2
    for sd in report["slides"]:
        if not sd["bullets"]:
            continue
        s = prs.slides.add_slide(layout)
        for el in chrome:
            s.shapes._spTree.insert_element_before(copy.deepcopy(el), "p:extLst")
        sh = _by_name(s)
        _set_text(sh["Kicker"], (sd["title"] or "Update").upper())
        headline = (sd.get("headline") or sd["title"] or "Update").strip()
        _set_text(sh["Title"], headline)
        if len(headline) > 68:  # the template's headline box is one line at 22pt
            for r in sh["Title"].text_frame.paragraphs[0].runs:
                r.font.size = Pt(18 if len(headline) <= 82 else 16)
        _set_text(sh["Footer"], footer_text)
        _set_text(sh["Page number"], str(page))
        page += 1

        chart, images = sd.get("chart"), sd["images"]
        if chart or images:
            gap = int(0.3 * IN)
            bw = int(area_w * 0.46)
            _add_bullets(s, sd["bullets"], area_left, area_top, bw, area_h, body_color)
            _place_stack(s, report["date"], chart, images, area_left + bw + gap, area_top,
                         area_w - bw - gap, area_h, gap=int(0.1 * IN), palette=palette,
                         label_color=label_color, caption=True)
        else:
            _add_bullets(s, sd["bullets"], area_left, area_top, area_w, area_h, body_color)


# ---------------------------------------------------------------- charts and pictures
_CHART_TYPES = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS, "pie": XL_CHART_TYPE.PIE}


def _add_chart(slide, spec, x, y, w, h, palette=None, show_title=True):
    data = CategoryChartData()
    data.categories = spec["categories"]
    for s in spec["series"]:
        data.add_series(s["name"], s["values"])
    chart = slide.shapes.add_chart(_CHART_TYPES[spec["type"]], x, y, w, h, data).chart
    if spec["title"] and show_title:
        chart.has_title = True
        chart.chart_title.text_frame.text = spec["title"]
        chart.chart_title.text_frame.paragraphs[0].font.size = Pt(14)
    else:
        chart.has_title = False
    chart.has_legend = spec["type"] == "pie" or len(spec["series"]) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(11)
    if spec["type"] == "pie":
        plot = chart.plots[0]
        plot.has_data_labels = True
        plot.data_labels.font.size = Pt(11)
        plot.data_labels.show_percentage = True
        plot.data_labels.show_value = False
    else:
        chart.category_axis.tick_labels.font.size = Pt(10)
        chart.value_axis.tick_labels.font.size = Pt(10)
        chart.value_axis.has_major_gridlines = True
        if spec["y_label"]:
            chart.value_axis.has_title = True
            chart.value_axis.axis_title.text_frame.text = spec["y_label"]
            chart.value_axis.axis_title.text_frame.paragraphs[0].font.size = Pt(10)
    if palette:
        _apply_palette(chart, spec, palette)


def _apply_palette(chart, spec, palette):
    plot = chart.plots[0]
    if spec["type"] == "pie":
        series = plot.series[0]
        for i in range(len(spec["categories"])):
            fill = series.points[i].format.fill
            fill.solid()
            fill.fore_color.rgb = palette[i % len(palette)]
        return
    for i, se in enumerate(plot.series):
        color = palette[i % len(palette)]
        if spec["type"] == "line":
            se.format.line.color.rgb = color
            se.format.line.width = Pt(2.5)
            se.marker.format.fill.solid()
            se.marker.format.fill.fore_color.rgb = color
            se.marker.format.line.color.rgb = color
        else:
            se.format.fill.solid()
            se.format.fill.fore_color.rgb = color


def _place_stack(slide, day, chart, images, left, top, box_w, total_h, gap, palette=None,
                 label_color=None, caption=False):
    """Stack the chart (taller) and the images in a box. With `caption`, the chart title becomes a small
    caps label above the chart (the style the designed deck uses) instead of a title inside it."""
    weights = ([1.6] if chart else []) + [1.0] * len(images)
    usable = total_h - gap * (len(weights) - 1)
    heights = [int(usable * w / sum(weights)) for w in weights]

    y = top
    if chart:
        h = heights[0]
        use_caption = caption and chart.get("title")
        if use_caption:
            label_h = int(0.26 * IN)
            tb = slide.shapes.add_textbox(left, y, box_w, label_h)
            tb.name = "Label"
            tb.text_frame.margin_left = 0
            tb.text_frame.word_wrap = True
            run = tb.text_frame.paragraphs[0].add_run()
            run.text = chart["title"].upper()
            run.font.size = Pt(11)
            run.font.bold = True
            if label_color is not None:
                run.font.color.rgb = label_color
            _add_chart(slide, chart, left, y + label_h, box_w, h - label_h, palette, show_title=False)
        else:
            _add_chart(slide, chart, left, y, box_w, h, palette)
        y += h + gap
        heights = heights[1:]
    for im, box_h in zip(images, heights):
        file = storage.image_dir(day) / im["file"]
        with Image.open(file) as pil:
            w, h = pil.size
        scale = min(box_w / w, box_h / h)
        pw, ph = int(w * scale), int(h * scale)
        slide.shapes.add_picture(str(file), left + (box_w - pw) // 2, y, pw, ph)
        y += box_h + gap
