"""Build the final deck from a stored .pptx template + accepted slides."""
import io
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Emu, Pt

import storage

TEMPLATE_DIR = Path(__file__).parent / "ppt_templates"
TEMPLATE_DIR.mkdir(exist_ok=True)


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


def _layout(prs, *, title_only_ok=False):
    """Pick a 'title + body' layout; fall back to layout 1 / 0."""
    for layout in prs.slide_layouts:
        if layout.name.lower() == "title and content":
            return layout
    return prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else prs.slide_layouts[0]


def _drop_existing_slides(prs):
    ids = prs.slides._sldIdLst
    for sld in list(ids):
        prs.part.drop_rel(sld.rId)
        ids.remove(sld)


def _body_placeholder(slide):
    for ph in slide.placeholders:
        if ph.placeholder_format.idx != 0 and ph.has_text_frame:
            return ph
    return None


def build(template_name: str, report: dict) -> io.BytesIO:
    path = TEMPLATE_DIR / Path(template_name).name  # strip any directory parts
    if not path.exists():
        raise FileNotFoundError(f"Template not found: {template_name}")
    prs = Presentation(path)
    _drop_existing_slides(prs)

    # Title slide
    title_layout = prs.slide_layouts[0]
    s = prs.slides.add_slide(title_layout)
    if s.shapes.title is not None:
        s.shapes.title.text = report.get("title") or "Weekly Status Report"
    for ph in s.placeholders:
        if ph.placeholder_format.idx == 1 and ph.has_text_frame:
            ph.text = report["date"]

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

    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out


_CHART_TYPES = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS, "pie": XL_CHART_TYPE.PIE}


def _add_chart(slide, spec, x, y, w, h):
    data = CategoryChartData()
    data.categories = spec["categories"]
    for s in spec["series"]:
        data.add_series(s["name"], s["values"])
    chart = slide.shapes.add_chart(_CHART_TYPES[spec["type"]], x, y, w, h, data).chart
    if spec["title"]:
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


def _place_right_column(slide, day, chart, images, body, sw, sh):
    """Stack the chart (taller) and the images down the right-hand side."""
    left = (body.left + body.width + int(sw * 0.02)) if body is not None else int(sw * 0.55)
    top = body.top if body is not None else int(sh * 0.25)
    box_w = sw - left - int(sw * 0.05)
    if box_w < sw * 0.2:  # template body is too wide to leave room: use a fixed right-hand column
        left, box_w = int(sw * 0.55), int(sw * 0.40)
    total_h = body.height if body is not None else int(sh * 0.65)
    gap = int(sh * 0.02)

    weights = ([1.6] if chart else []) + [1.0] * len(images)
    usable = total_h - gap * (len(weights) - 1)
    heights = [int(usable * w / sum(weights)) for w in weights]

    y = top
    if chart:
        _add_chart(slide, chart, left, y, box_w, heights[0])
        y += heights[0] + gap
        heights = heights[1:]
    for im, box_h in zip(images, heights):
        file = storage.image_dir(day) / im["file"]
        with Image.open(file) as pil:
            w, h = pil.size
        scale = min(box_w / w, box_h / h)
        pw, ph = int(w * scale), int(h * scale)
        slide.shapes.add_picture(str(file), left + (box_w - pw) // 2, y, pw, ph)
        y += box_h + gap
