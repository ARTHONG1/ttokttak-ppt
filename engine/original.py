"""An empty canvas for model-authored slides. Coordinates and fonts use points."""
from __future__ import annotations

import re
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Pt

from .ooxml_engine import A_NS, NS, _apply_rpr_overrides, create_working_copy, validate_pptx


DEFAULT_FONT = "Noto Sans CJK KR" if sys.platform == "linux" else "맑은 고딕"


def _rgb(value):
    return RGBColor.from_string(value.removeprefix("#").upper())


def _paint(fill, value):
    if value is None:
        fill.background()
    else:
        fill.solid()
        fill.fore_color.rgb = _rgb(value)


def _path(shape, commands):
    """Native Bézier geometry in a local 1000 by 1000 coordinate space."""
    props = shape._element.find("p:spPr", NS)
    geometry = etree.Element(A_NS + "custGeom")
    props.replace(props.find("a:prstGeom", NS), geometry)
    paths = etree.SubElement(geometry, A_NS + "pathLst")
    path = etree.SubElement(paths, A_NS + "path", w="1000", h="1000")
    ops = {"M": ("moveTo", 2), "L": ("lnTo", 2), "C": ("cubicBezTo", 6), "Z": ("close", 0)}
    if not commands or commands[0][0] != "M":
        raise ValueError("A path must start with M")
    for op, *points in commands:
        tag, n = ops[op]
        if len(points) != n:
            raise ValueError(f"{op} requires {n} coordinates")
        element = etree.SubElement(path, A_NS + tag)
        for x, y in zip(points[::2], points[1::2]):
            etree.SubElement(element, A_NS + "pt", x=str(round(x)), y=str(round(y)))


def _label(frame, item, font):
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = item.get("wrap", False)
    frame.margin_top = frame.margin_bottom = frame.margin_left = frame.margin_right = 0
    frame.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE,
                             "bottom": MSO_ANCHOR.BOTTOM}[item.get("anchor", "middle")]
    align = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
    for i, line in enumerate(item["text"].split("\n")):
        p = frame.add_paragraph() if i else frame.paragraphs[0]
        p.alignment = align[item.get("align", "left")]
        p.space_before = p.space_after = Pt(0)
        p.line_spacing = float(item.get("spacing", 1))
        run = p.add_run()
        run.text = line
        rpr = run._r.get_or_add_rPr()
        rpr.set("lang", "ko-KR")
        _apply_rpr_overrides(rpr, {"font_name": item.get("font", font), "font_size_pt": item["size"],
                                   "bold": item.get("bold", False), "color_hex": item.get("color", "111111")})


def _chart(shapes, box, item, font):
    kind = item.get("kind", "column")
    types = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
             "line": XL_CHART_TYPE.LINE}
    data = CategoryChartData()
    data.categories = item["categories"]
    if not item["series"] or not item["categories"]:
        raise ValueError("Chart requires categories and series")
    for series in item["series"]:
        if len(series["values"]) != len(item["categories"]):
            raise ValueError("Expected one value per category")
        data.add_series(series["name"], series["values"], series.get("format", "General"))
    obj = shapes.add_chart(types[kind], *box, data)
    chart = obj.chart
    chart.has_legend = len(item["series"]) > 1
    chart.font.name = item.get("font", font)
    chart.font.size = Pt(item.get("size", 14))
    for series, spec in zip(chart.series, item["series"]):
        if spec.get("color"):
            if kind == "line":
                series.format.line.color.rgb = _rgb(spec["color"])
            else:
                _paint(series.format.fill, spec["color"])
    normalize_new_chart_axes(chart)
    return obj


def normalize_new_chart_axes(chart):
    # Keep axis IDs and their references in Office's positive 31-bit range.
    ids = {}
    for tag in ("axId", "crossAx"):
        for node in chart._element.findall(".//c:" + tag, NS):
            node.set("val", ids.setdefault(node.get("val"), str(1000 + len(ids))))


def _table(shapes, box, item, font):
    rows = item["rows"]
    if not rows or not rows[0] or any(len(row) != len(rows[0]) for row in rows):
        raise ValueError("Table needs a rectangular array of cells")
    obj = shapes.add_table(len(rows), len(rows[0]), *box)
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            cell = obj.table.cell(r, c)
            _paint(cell.fill, item.get("fill", "FFFFFF") if r else item.get("header_fill", "192533"))
            _label(cell.text_frame, dict(text=str(value), size=item.get("size", 16), bold=not r,
                   align=item.get("align", "center"), wrap=True,
                   color=item.get("color", "17212C") if r else item.get("header_color", "FFFFFF")),
                   item.get("font", font))
    return obj


def _element(shapes, item, font):
    kind = item["type"]
    if kind == "group":
        if not item["items"]:
            raise ValueError("Empty group")
        children = [_element(shapes, child, font) for child in item["items"]]
        shape = shapes.add_group_shape(children)
    else:
        box = [Pt(v) for v in item["box"]]
        if len(box) != 4 or min(box[2:]) <= 0:
            raise ValueError("Expected [left, top, positive width, positive height]")
        if kind == "text":
            shape = shapes.add_textbox(*box)
            _label(shape.text_frame, item, font)
        elif kind == "chart":
            shape = _chart(shapes, box, item, font)
        elif kind == "table":
            shape = _table(shapes, box, item, font)
        elif kind == "image":
            image = Path(item["file"]).resolve(strict=True)
            shape = shapes.add_picture(str(image), *box)
            iw, ih = shape.image.size
            ratio = (iw / ih) / (box[2] / box[3])
            if ratio > 1:
                shape.crop_left = shape.crop_right = (1 - 1 / ratio) / 2
            else:
                shape.crop_top = shape.crop_bottom = (1 - ratio) / 2
        else:
            preset = {"rect": MSO_SHAPE.RECTANGLE, "ellipse": MSO_SHAPE.OVAL,
                      "path": MSO_SHAPE.RECTANGLE, "round": MSO_SHAPE.ROUNDED_RECTANGLE}[kind]
            shape = shapes.add_shape(preset, *box)
            style = shape._element.find("p:style", NS)
            if style is not None:
                shape._element.remove(style)
            if kind == "path":
                _path(shape, item["commands"])
            _paint(shape.fill, item.get("fill"))
            _paint(shape.line.fill, item.get("stroke"))
            if item.get("stroke"):
                shape.line.width = Pt(item.get("weight", 1))
    if item.get("name"):
        shape.name = item["name"]
    if item.get("rotation"):
        shape.rotation = float(item["rotation"])
    return shape


def prepare_original(design: dict, working_dir: Path, name: str | None = None) -> dict:
    """Use an empty presentation as the baseline so first-draft errors count."""
    pages = design["slides"]
    if not isinstance(pages, list) or not pages:
        raise ValueError("Supply at least one slide")
    prs = Presentation()
    prs.slide_width, prs.slide_height = [Pt(n) for n in design.get("size", [960, 540])]
    prs.core_properties.title = design["title"]
    prs.core_properties.author = design.get("author", "")
    for page in pages:
        if not page.get("items"):
            raise ValueError("Each slide needs content")
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        if page.get("notes"):
            slide.notes_slide
    working_dir.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=working_dir) as tmp:
        empty, draft = Path(tmp) / "blank.pptx", Path(tmp) / "draft.pptx"
        prs.save(str(empty))
        for number, (slide, page) in enumerate(zip(prs.slides, pages), 1):
            _paint(slide.background.fill, page.get("background", "FFFFFF"))
            for index, item in enumerate(page["items"], 1):
                try:
                    _element(slide.shapes, item, design.get("font", DEFAULT_FONT))
                except (KeyError, ValueError, TypeError, OSError) as exc:
                    raise ValueError(f"Slide {number}, item {index}: {exc}") from exc
            if page.get("notes"):
                slide.notes_slide.notes_text_frame.paragraphs[0].add_run().text = page["notes"]
        prs.save(str(draft))
        validation = validate_pptx(draft)
        if not validation["valid"]:
            raise ValueError(validation["errors"])
        stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', design["title"]).strip(' ._')[:90]
        pair = create_working_copy(empty, working_dir, name or stem or "발표자료")
        draft.replace(pair["working_path"])
    return {"mode": "original", "slide_count": len(pages),
            "baseline_path": pair["baseline_path"], "working_path": pair["working_path"]}
