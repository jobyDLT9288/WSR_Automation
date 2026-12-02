"""Build the final deck from a stored .pptx template + accepted slides.

Two kinds of template are supported:

* layout templates   - real slide layouts with title/body placeholders (normal PowerPoint templates).
* designed decks     - a finished report whose slides are made of positioned shapes on a blank layout
                       (no placeholders). We keep its cover slide, copy the header/footer shapes
                       (Kicker, Title, Footer rule, Footer, Page number) from one of its content slides
                       onto every new slide, and put our content in the space between them.

A slide that has a *style reference* (an image Claude has read, see style_spec.py) is composed in that style
instead: its layout, colours, bullet style and title alignment replace the template's defaults for that slide.
The template's footer, page number and logo/branding shapes are kept.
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
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

import storage
import style_spec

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


def _rgb(hex6: str) -> RGBColor:
    return RGBColor.from_string(hex6)


def _mix(base_hex: str, other_hex: str, amount: float) -> RGBColor:
    """base + (other - base) * amount, per channel. Card fills are the slide background nudged towards the
    accent colour, so the style's text colour keeps its contrast on both light and dark slides."""
    b = [int(base_hex[i : i + 2], 16) for i in (0, 2, 4)]
    o = [int(other_hex[i : i + 2], 16) for i in (0, 2, 4)]
    return RGBColor(*(int(x + (y - x) * amount) for x, y in zip(b, o)))


def _slide_style(sd: dict):
    """The validated style for a slide that has an analysed reference image, else None."""
    spec = (sd.get("style_ref") or {}).get("spec")
    return style_spec.validate(spec) if spec else None


def _color_runs(shape, color: RGBColor):
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            r.font.color.rgb = color


def _align(shape, align: str):
    for p in shape.text_frame.paragraphs:
        p.alignment = PP_ALIGN.CENTER if align == "center" else PP_ALIGN.LEFT


def _title_pt(size: str, headline: str) -> int:
    """Font size for the headline: the style's size, shrunk so it still fits on one line."""
    base = {"small": 18, "medium": 22, "large": 26}[size]
    n = len(headline)
    allowed = 26 if n <= 52 else 22 if n <= 68 else 18 if n <= 82 else 16
    return min(base, allowed)


def _set_background(slide, hex6: str):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(hex6)


def build(template_name: str, report: dict) -> io.BytesIO:
    path = TEMPLATE_DIR / Path(template_name).name  # strip any directory parts
    if not path.exists():
        raise FileNotFoundError(f"Template not found: {template_name}")
    prs = Presentation(path)
    if is_designed_deck(prs):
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
    for slide_data in report["slides"]:
        if not slide_data["bullets"]:
            continue
        _add_layout_slide(prs, slide_data, report["date"], content_layout)


def _add_layout_slide(prs, slide_data, day, content_layout):
    """Add one content slide built on a 'title + body' layout (bullets left, chart/images right)."""
    sw, sh = prs.slide_width, prs.slide_height
    s = prs.slides.add_slide(content_layout)
    headline = (slide_data.get("headline") or "").strip()
    style = _slide_style(slide_data)
    # with a style reference the slide shows the headline when there is one (it is the designed title)
    title_text = (headline if style and headline else slide_data["title"]) or "Update"
    if s.shapes.title is not None:
        s.shapes.title.text = title_text
    body = _body_placeholder(s)
    images = slide_data["images"]
    chart = slide_data.get("chart")

    if style:
        # remember where the template wants the body, then replace the placeholder with our own layout
        if body is not None:
            area = (body.left, body.top, body.width, body.height or int(sh * 0.65))
            body._element.getparent().remove(body._element)
        else:
            area = (int(sw * 0.07), int(sh * 0.28), int(sw * 0.86), int(sh * 0.62))
        _set_background(s, style["background"])
        if s.shapes.title is not None:
            _color_runs(s.shapes.title, _rgb(style["title_color"]))
            _align(s.shapes.title, style["title_align"])
        _compose(s, day, slide_data, area, style)
        return s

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
        _place_right_column(s, day, chart, images, body, sw, sh)
    return s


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


_BULLET_SUCCESSORS = ("a:buSzTx", "a:buSzPct", "a:buSzPts", "a:buFontTx", "a:buFont", "a:buNone",
                      "a:buAutoNum", "a:buChar", "a:buBlip", "a:tabLst", "a:defRPr", "a:extLst")


def _add_bullets(slide, bullets, left, top, width, height, color, bullet_style="dots", accent=None, background="FFFFFF"):
    if bullet_style == "cards":
        return _add_cards(slide, bullets, left, top, width, height, color, accent, background)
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
        if bullet_style == "none":
            pPr.set("marL", "0")
            pPr.set("indent", "0")
            pPr.insert_element_before(pPr.makeelement(qn("a:buNone"), {}), "a:tabLst", "a:defRPr", "a:extLst")
            continue
        pPr.set("marL", "285750" if bullet_style == "numbers" else "228600")
        pPr.set("indent", "-285750" if bullet_style == "numbers" else "-228600")
        # schema order matters: colour, then the bullet itself, before tabLst/defRPr/extLst, or PowerPoint drops it
        if accent is not None:
            buClr = pPr.makeelement(qn("a:buClr"), {})
            buClr.append(buClr.makeelement(qn("a:srgbClr"), {"val": str(accent)}))
            pPr.insert_element_before(buClr, *_BULLET_SUCCESSORS)
        if bullet_style == "numbers":
            bu = pPr.makeelement(qn("a:buAutoNum"), {"type": "arabicPeriod"})
        else:
            bu = pPr.makeelement(qn("a:buChar"), {"char": "•"})
        pPr.insert_element_before(bu, "a:tabLst", "a:defRPr", "a:extLst")


def _add_cards(slide, bullets, left, top, width, height, color, accent, background="FFFFFF"):
    """Each point in its own card (background nudged towards the accent) with an accent edge."""
    accent_hex = str(accent) if accent is not None else "2C6E7E"
    gap = int(0.08 * IN)
    card_h = min(int(0.95 * IN), (height - gap * (len(bullets) - 1)) // len(bullets))
    y = top
    for b in bullets:
        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, y, width, card_h)
        card.name = "Card"
        card.fill.solid()
        card.fill.fore_color.rgb = _mix(background, accent_hex, 0.16)
        card.line.fill.background()
        card.shadow.inherit = False
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, y, int(0.06 * IN), card_h)
        bar.name = "Card edge"
        bar.fill.solid()
        bar.fill.fore_color.rgb = _rgb(accent_hex)
        bar.line.fill.background()
        bar.shadow.inherit = False
        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left, tf.margin_right = int(0.2 * IN), int(0.1 * IN)
        tf.margin_top = tf.margin_bottom = int(0.03 * IN)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = b
        run.font.size = Pt(min(14, _fit_size([b], width - int(0.2 * IN), card_h)))
        if color is not None:
            run.font.color.rgb = color
        y += card_h + gap


def _compose(slide, day, sd, area, style):
    """Lay out one slide's bullets and chart/images inside `area` following the reference style."""
    left, top, w, h = area
    bullets, chart, images = sd["bullets"], sd.get("chart"), sd["images"]
    visuals = bool(chart or images)
    layout = style["layout"]
    if not visuals:
        layout = "two_column_text" if layout == "two_column_text" else "text_only"
    elif layout in ("text_only", "two_column_text"):
        layout = "text_left_visual_right"

    text_color, accent = _rgb(style["text_color"]), _rgb(style["accent_color"])
    palette = [_rgb(c) for c in style["palette"]]
    bs, bg = style["bullet_style"], style["background"]
    gap = int(0.3 * IN)
    text_box = vis_box = None
    horizontal = False

    if layout == "text_left_visual_right":
        tw = int(w * 0.46)
        text_box, vis_box = (left, top, tw, h), (left + tw + gap, top, w - tw - gap, h)
    elif layout == "visual_left_text_right":
        vw = int(w * 0.54)
        vis_box, text_box = (left, top, vw, h), (left + vw + gap, top, w - vw - gap, h)
    elif layout == "text_top_visual_bottom":
        th = int(h * 0.42)
        text_box, vis_box = (left, top, w, th), (left, top + th + gap // 2, w, h - th - gap // 2)
        horizontal = True
    elif layout == "two_column_text":
        cw = (w - gap) // 2
        half = (len(bullets) + 1) // 2
        _add_bullets(slide, bullets[:half], left, top, cw, h, text_color, bs, accent, bg)
        if bullets[half:]:
            _add_bullets(slide, bullets[half:], left + cw + gap, top, cw, h, text_color, bs, accent, bg)
    else:  # text_only
        text_box = (left, top, w, h)

    if text_box:
        _add_bullets(slide, bullets, *text_box, text_color, bs, accent, bg)
    if vis_box:
        x, y, bw, bh = vis_box
        _place_stack(slide, day, chart, images, x, y, bw, bh, gap=int(0.1 * IN), palette=palette,
                     label_color=accent, caption=True, horizontal=horizontal, text_color=text_color)


def is_designed_deck(prs) -> bool:
    """A finished report built from positioned shapes on a blank layout (no title/body placeholders)."""
    return not _has_placeholder_layout(prs) and len(prs.slides) >= 2


class _DeckKit:
    """What it takes to add one more content slide to a designed deck, learned from one of the deck's own content
    slides: its header/footer shapes (copied), the free area between them, and its brand colours."""

    def __init__(self, prs):
        slides = list(prs.slides)
        self.ref = next((s for s in slides[1:] if set(CHROME) <= set(_by_name(s))), None)
        if self.ref is None:
            raise ValueError("This template has no content slide containing the shapes "
                             + ", ".join(CHROME) + ", so new slides can't be styled from it.")
        ref_shapes = _by_name(self.ref)
        self.chrome = [copy.deepcopy(ref_shapes[n]._element) for n in CHROME]
        self.layout = self.ref.slide_layout

        # content area = between the headline and the footer rule, inside the headline's left/right edges
        t, rule = ref_shapes["Title"], ref_shapes["Footer rule"]
        top = t.top + t.height + int(0.22 * IN)
        self.area = (t.left, top, t.width, rule.top - int(0.12 * IN) - top)

        self.body_color = (_first_run_rgb(_by_name(slides[0]).get("Title", ref_shapes["Title"]))
                           or RGBColor.from_string("1B2B33"))
        brand = [c for c in (_first_run_rgb(ref_shapes["Title"]), _first_run_rgb(ref_shapes["Kicker"]),
                             _first_run_rgb(ref_shapes["Footer"])) if c is not None]
        self.palette = brand + [RGBColor.from_string(h) for h in ("B4B8C0", "1F4E79", "7F9BA6")]
        self.label_color = brand[2] if len(brand) > 2 else self.body_color
        self.footer_text = ref_shapes["Footer"].text_frame.text

    def add(self, prs, sd, day, page, footer_text=None):
        """Append one slide (kicker = sd['title'], headline = sd['headline'], bullets, chart, images)."""
        area_left, area_top, area_w, area_h = self.area
        style = _slide_style(sd)
        s = prs.slides.add_slide(self.layout)
        for el in self.chrome:
            s.shapes._spTree.insert_element_before(copy.deepcopy(el), "p:extLst")
        sh = _by_name(s)
        kicker = (sd["title"] or "Update")
        if not style or style["uppercase_label"]:
            kicker = kicker.upper()
        _set_text(sh["Kicker"], kicker)
        headline = (sd.get("headline") or sd["title"] or "Update").strip()
        _set_text(sh["Title"], headline)
        _set_text(sh["Footer"], footer_text if footer_text is not None else self.footer_text)
        _set_text(sh["Page number"], str(page))

        chart, images = sd.get("chart"), sd["images"]
        if style:
            _set_background(s, style["background"])
            _color_runs(sh["Kicker"], _rgb(style["accent_color"]))
            _color_runs(sh["Title"], _rgb(style["title_color"]))
            _color_runs(sh["Footer"], _rgb(style["text_color"]))
            _color_runs(sh["Page number"], _rgb(style["text_color"]))
            _align(sh["Kicker"], style["title_align"])
            _align(sh["Title"], style["title_align"])
            for r in sh["Title"].text_frame.paragraphs[0].runs:
                r.font.size = Pt(_title_pt(style["title_size"], headline))
            _compose(s, day, sd, self.area, style)
            return s

        if len(headline) > 68:  # the template's headline box is one line at 22pt
            for r in sh["Title"].text_frame.paragraphs[0].runs:
                r.font.size = Pt(18 if len(headline) <= 82 else 16)
        if chart or images:
            gap = int(0.3 * IN)
            bw = int(area_w * 0.46)
            _add_bullets(s, sd["bullets"], area_left, area_top, bw, area_h, self.body_color)
            _place_stack(s, day, chart, images, area_left + bw + gap, area_top,
                         area_w - bw - gap, area_h, gap=int(0.1 * IN), palette=self.palette,
                         label_color=self.label_color, caption=True)
        else:
            _add_bullets(s, sd["bullets"], area_left, area_top, area_w, area_h, self.body_color)
        return s


def append_slides(prs, slides_data: list[dict], day: str) -> list:
    """Add content slides, in the template's own look, to the END of an open presentation (template mode).
    Page numbers are left for the caller to renumber. Raises ValueError if the template can't be imitated."""
    if is_designed_deck(prs):
        kit = _DeckKit(prs)
        return [kit.add(prs, sd, day, 0) for sd in slides_data]
    layout = _layout(prs)
    return [_add_layout_slide(prs, sd, day, layout) for sd in slides_data]


def _build_designed_deck(prs, report):
    slides = list(prs.slides)
    cover = slides[0]
    kit = _DeckKit(prs)   # copies what it needs now; the original content slides are dropped below

    # the template's own period text ("16 – 22 November 2026" on its cover) is replaced everywhere
    cover_shapes = _by_name(cover)
    old_period = cover_shapes["Date"].text_frame.text.strip() if "Date" in cover_shapes else ""
    period = _period_text(report)
    if "Date" in cover_shapes:
        _set_text(cover_shapes["Date"], period)
    title = (report.get("title") or "").strip()
    if "Title" in cover_shapes and title and title != DEFAULT_REPORT_TITLE:
        _set_text(cover_shapes["Title"], title)

    footer_text = kit.footer_text
    if old_period and old_period in footer_text:
        footer_text = footer_text.replace(old_period, period)
    elif "|" in footer_text:
        footer_text = footer_text.rsplit("|", 1)[0] + "|  " + period

    _drop_slides(prs, keep=1)  # keep only the cover
    page = 2
    for sd in report["slides"]:
        if not sd["bullets"]:
            continue
        kit.add(prs, sd, report["date"], page, footer_text)
        page += 1


# ---------------------------------------------------------------- charts and pictures
_CHART_TYPES = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "barh": XL_CHART_TYPE.BAR_CLUSTERED,
                "stacked": XL_CHART_TYPE.COLUMN_STACKED, "line": XL_CHART_TYPE.LINE_MARKERS,
                "area": XL_CHART_TYPE.AREA, "pie": XL_CHART_TYPE.PIE, "doughnut": XL_CHART_TYPE.DOUGHNUT}
_PIE_LIKE = {"pie", "doughnut"}


def _add_chart(slide, spec, x, y, w, h, palette=None, show_title=True, text_color=None):
    data = CategoryChartData()
    data.categories = spec["categories"]
    for s in spec["series"]:
        data.add_series(s["name"], s["values"])
    chart = slide.shapes.add_chart(_CHART_TYPES[spec["type"]], x, y, w, h, data).chart
    if text_color is not None:
        chart.font.color.rgb = text_color  # legible on dark backgrounds
    if spec["title"] and show_title:
        chart.has_title = True
        chart.chart_title.text_frame.text = spec["title"]
        chart.chart_title.text_frame.paragraphs[0].font.size = Pt(14)
    else:
        chart.has_title = False
    chart.has_legend = spec["type"] in _PIE_LIKE or len(spec["series"]) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(11)
    if spec["type"] in _PIE_LIKE:
        plot = chart.plots[0]
        plot.has_data_labels = True
        plot.data_labels.font.size = Pt(11)
        plot.data_labels.show_percentage = True
        plot.data_labels.show_value = False
        # dark slices make black labels unreadable: a pie's labels go outside the slices, a doughnut's are white
        if spec["type"] == "pie":
            plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
        else:
            plot.data_labels.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            plot.data_labels.font.bold = True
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
    if spec["type"] in _PIE_LIKE:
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
                 label_color=None, caption=False, horizontal=False, text_color=None):
    """Arrange the chart (larger) and the images inside a box: stacked top-to-bottom, or side by side when
    `horizontal`. With `caption`, the chart title becomes a small caps label above the chart (the style the
    designed deck uses) instead of a title inside it."""
    items = ([("chart", chart)] if chart else []) + [("image", im) for im in images]
    if not items:
        return
    weights = [1.6 if kind == "chart" else 1.0 for kind, _ in items]
    boxes = []
    if horizontal:
        usable = box_w - gap * (len(items) - 1)
        x = left
        for wt in weights:
            bw = int(usable * wt / sum(weights))
            boxes.append((x, top, bw, total_h))
            x += bw + gap
    else:
        usable = total_h - gap * (len(items) - 1)
        y = top
        for wt in weights:
            bh = int(usable * wt / sum(weights))
            boxes.append((left, y, box_w, bh))
            y += bh + gap

    for (kind, obj), (x, y, w, h) in zip(items, boxes):
        if kind == "chart":
            if caption and obj.get("title"):
                label_h = int(0.26 * IN)
                tb = slide.shapes.add_textbox(x, y, w, label_h)
                tb.name = "Label"
                tb.text_frame.margin_left = 0
                tb.text_frame.word_wrap = True
                run = tb.text_frame.paragraphs[0].add_run()
                run.text = obj["title"].upper()
                run.font.size = Pt(11)
                run.font.bold = True
                if label_color is not None:
                    run.font.color.rgb = label_color
                _add_chart(slide, obj, x, y + label_h, w, h - label_h, palette, show_title=False,
                           text_color=text_color)
            else:
                _add_chart(slide, obj, x, y, w, h, palette, text_color=text_color)
        else:
            file = storage.image_dir(day) / obj["file"]
            with Image.open(file) as pil:
                iw, ih = pil.size
            scale = min(w / iw, h / ih)
            pw, ph = int(iw * scale), int(ih * scale)
            slide.shapes.add_picture(str(file), x + (w - pw) // 2, y + (h - ph) // 2, pw, ph)
