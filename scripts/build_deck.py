#!/usr/bin/env python3
"""Build an object-level editable PPTX from a local JSON deck specification."""
from __future__ import annotations

import argparse
import json
import math
import os
from pathlib import Path
import re
import sys
import tempfile

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


class SpecError(ValueError):
    pass


def number(value, label, positive=False):
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        raise SpecError(f"{label}: expected a finite number")
    if positive and value <= 0:
        raise SpecError(f"{label}: must be greater than zero")
    return float(value)


def color(value, label):
    if value is None:
        return None
    if not isinstance(value, str) or not re.fullmatch(r"#?[0-9a-fA-F]{6}", value):
        raise SpecError(f"{label}: expected a six-digit RGB hex color or null")
    return RGBColor.from_string(value.lstrip("#").upper())


def font_for(run, options, deck_font):
    font = run.font
    family = options.get("font", deck_font)
    latin_family = options.get("latin_font", family)
    ea_family = options.get("ea_font", family)
    font.name = latin_family
    font.size = Pt(options.get("font_size", 20))
    font.bold = options.get("bold", False)
    font.italic = options.get("italic", False)
    rgb = color(options.get("color", "20252B"), "text.color")
    if rgb is not None:
        font.color.rgb = rgb
    # python-pptx sets a:latin; explicitly set a:ea so Chinese text uses the
    # requested family rather than an application-dependent East Asian default.
    rpr = run._r.get_or_add_rPr()
    baseline = options.get("baseline")
    if baseline == "sup":
        rpr.set("baseline", "30000")
    elif baseline == "sub":
        rpr.set("baseline", "-25000")
    elif isinstance(baseline, int) and not isinstance(baseline, bool):
        rpr.set("baseline", str(baseline))
    ea = rpr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}ea")
    if ea is None:
        ea = OxmlElement("a:ea")
        rpr.append(ea)
    ea.set("typeface", ea_family)


def write_text(frame, element, deck_font):
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    margin = element.get("margin", 0.06)
    frame.margin_left = frame.margin_right = Inches(margin)
    frame.margin_top = frame.margin_bottom = Inches(margin)
    frame.vertical_anchor = {
        "top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE,
        "bottom": MSO_ANCHOR.BOTTOM,
    }[element.get("vertical_align", "top")]
    parts = element.get("runs", [{"text": element.get("text", "")}])
    paragraph = frame.paragraphs[0]

    def format_paragraph(p):
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                       "right": PP_ALIGN.RIGHT}[element.get("align", "left")]
        p.space_before = Pt(0)
        p.space_after = Pt(element.get("space_after", 0))
        p.line_spacing = element.get("line_spacing", 1.12)

    format_paragraph(paragraph)
    for part in parts:
        for index, text in enumerate(part["text"].split("\n")):
            if index:
                paragraph = frame.add_paragraph()
                format_paragraph(paragraph)
            run = paragraph.add_run()
            run.text = text
            font_for(run, {**element, **part}, deck_font)


def validate(spec, source_dir):
    if not isinstance(spec, dict):
        raise SpecError("deck must be a JSON object")
    number(spec.get("width", 13.333333), "width", True)
    number(spec.get("height", 7.5), "height", True)
    if not isinstance(spec.get("font", "Arial"), str) or not spec.get("font", "Arial").strip():
        raise SpecError("font must be a non-empty family name")
    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        raise SpecError("slides must be a non-empty array")
    slide_ids = set()
    for si, slide in enumerate(slides, 1):
        label = f"slide {si}"
        if not isinstance(slide, dict):
            raise SpecError(f"{label}: must be an object")
        sid = str(slide.get("id", f"slide-{si:02d}"))
        if sid in slide_ids:
            raise SpecError(f"{label}: duplicate id {sid!r}")
        slide_ids.add(sid)
        color(slide.get("background", "FFFFFF"), f"{label}.background")
        if not isinstance(slide.get("notes", ""), str):
            raise SpecError(f"{label}.notes must be a string")
        if not isinstance(slide.get("elements", []), list):
            raise SpecError(f"{label}.elements must be an array")
        names = set()
        for ei, el in enumerate(slide.get("elements", []), 1):
            where = f"{label}, element {ei}"
            if not isinstance(el, dict):
                raise SpecError(f"{where}: must be an object")
            kind = el.get("type")
            if kind not in {"text", "rect", "line", "image", "chart", "table"}:
                raise SpecError(f"{where}: unsupported type {kind!r}")
            for axis in ("x", "y", "w", "h"):
                number(el.get(axis), f"{where}.{axis}", axis in {"w", "h"} and kind != "line")
            name = el.get("name", f"{sid}-{kind}-{ei:02d}")
            if not isinstance(name, str) or not name.strip() or name in names:
                raise SpecError(f"{where}: name must be non-empty and unique within its slide")
            names.add(name)
            for key in ("fill", "line_color", "color"):
                if key in el:
                    color(el[key], f"{where}.{key}")
            for key in ("font_size", "line_width", "line_spacing"):
                if key in el:
                    number(el[key], f"{where}.{key}", True)
            for key in ("margin", "space_after"):
                if key in el and number(el[key], f"{where}.{key}") < 0:
                    raise SpecError(f"{where}.{key}: cannot be negative")
            for key in ("start_arrow", "end_arrow"):
                if key in el and not isinstance(el[key], bool):
                    raise SpecError(f"{where}.{key}: expected true or false")
            if el.get("align", "left") not in {"left", "center", "right"}:
                raise SpecError(f"{where}.align: use left/center/right")
            if el.get("vertical_align", "top") not in {"top", "middle", "bottom"}:
                raise SpecError(f"{where}.vertical_align: use top/middle/bottom")
            if "font" in el and (not isinstance(el["font"], str) or not el["font"].strip()):
                raise SpecError(f"{where}.font: expected a non-empty family name")
            if kind == "text":
                if "runs" in el:
                    if not isinstance(el["runs"], list) or not el["runs"]:
                        raise SpecError(f"{where}.runs: expected a non-empty array")
                    for ri, run in enumerate(el["runs"]):
                        if not isinstance(run, dict) or not isinstance(run.get("text"), str):
                            raise SpecError(f"{where}.runs[{ri}]: expected an object with string text")
                        if "font_size" in run:
                            number(run["font_size"], f"{where}.runs[{ri}].font_size", True)
                        if "color" in run:
                            color(run["color"], f"{where}.runs[{ri}].color")
                        if "font" in run and (not isinstance(run["font"], str) or not run["font"].strip()):
                            raise SpecError(f"{where}.runs[{ri}].font: expected a non-empty name")
                elif not isinstance(el.get("text"), str):
                    raise SpecError(f"{where}.text: expected a string")
            elif kind == "image":
                if not isinstance(el.get("path"), str) or not el["path"]:
                    raise SpecError(f"{where}.path: expected a local image path")
                image_path = (source_dir / el["path"]).resolve()
                if not image_path.is_file():
                    raise SpecError(f"{where}: image does not exist: {image_path}")
                if el.get("fit", "cover") not in {"cover", "contain"}:
                    raise SpecError(f"{where}.fit: use cover/contain")
                try:
                    with Image.open(image_path) as im:
                        im.verify()
                except Exception as exc:
                    raise SpecError(f"{where}: unreadable or unsupported raster image: {exc}") from exc
            elif kind == "chart":
                if el.get("chart_type", "column") not in {"column", "line"}:
                    raise SpecError(f"{where}.chart_type: use column/line")
                cats, series = el.get("categories"), el.get("series")
                if not isinstance(cats, list) or not cats or any(not isinstance(c, (str, int, float)) or isinstance(c, bool) for c in cats):
                    raise SpecError(f"{where}.categories: expected non-empty string/number array")
                if not isinstance(series, list) or not series:
                    raise SpecError(f"{where}.series: expected a non-empty array")
                for se in series:
                    if not isinstance(se, dict) or not isinstance(se.get("name"), str):
                        raise SpecError(f"{where}: each series needs a string name")
                    vals = se.get("values")
                    if not isinstance(vals, list) or len(vals) != len(cats):
                        raise SpecError(f"{where}: series length must equal categories length")
                    for val in vals:
                        number(val, f"{where}.series.values")
            elif kind == "table":
                rows = el.get("rows")
                if not isinstance(rows, list) or not rows or not isinstance(rows[0], list) or not rows[0]:
                    raise SpecError(f"{where}.rows: expected a non-empty rectangular matrix")
                if any(not isinstance(row, list) or len(row) != len(rows[0]) for row in rows):
                    raise SpecError(f"{where}.rows: row widths must match")
                for row in rows:
                    for cell in row:
                        if not isinstance(cell, (str, int, float, dict)) or isinstance(cell, bool):
                            raise SpecError(f"{where}: table cells must be text/numbers or style objects")
                        if isinstance(cell, dict):
                            if not isinstance(cell.get("text"), (str, int, float)):
                                raise SpecError(f"{where}: styled cells require text")
                            for key in ("fill", "color"):
                                if key in cell:
                                    color(cell[key], f"{where}.cell.{key}")
                            if "font_size" in cell:
                                number(cell["font_size"], f"{where}.cell.font_size", True)
                widths = el.get("column_widths")
                if widths is not None:
                    if not isinstance(widths, list) or len(widths) != len(rows[0]):
                        raise SpecError(f"{where}.column_widths: one width per column required")
                    for width in widths:
                        number(width, f"{where}.column_widths", True)
                    if abs(sum(widths) - el["w"]) > 0.01:
                        raise SpecError(f"{where}.column_widths: sum must match element width")


def add_element(slide, el, source_dir, deck_font):
    x, y, w, h = [el[k] for k in ("x", "y", "w", "h")]
    kind = el["type"]
    if kind == "text":
        shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        write_text(shape.text_frame, el, deck_font)
    elif kind == "rect":
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if el.get("rounded") else MSO_SHAPE.RECTANGLE,
                                       Inches(x), Inches(y), Inches(w), Inches(h))
        rgb = color(el.get("fill"), "rect.fill")
        if rgb is None:
            shape.fill.background()
        else:
            shape.fill.solid()
            shape.fill.fore_color.rgb = rgb
        rgb = color(el.get("line_color"), "rect.line_color")
        if rgb is None:
            shape.line.fill.background()
        else:
            shape.line.color.rgb = rgb
            shape.line.width = Pt(el.get("line_width", 1))
    elif kind == "line":
        shape = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y), Inches(x+w), Inches(y+h))
        shape.line.color.rgb = color(el.get("line_color", "B8BDC5"), "line.line_color")
        shape.line.width = Pt(el.get("line_width", 1))
        # DrawingML headEnd is the start/beginning of the connector, tailEnd
        # is the end. This also holds for negative w/h and flipped connectors.
        ln = shape.line._get_or_add_ln()
        for tag, enabled in (("headEnd", el.get("start_arrow", False)),
                             ("tailEnd", el.get("end_arrow", False))):
            endpoint = OxmlElement(f"a:{tag}")
            endpoint.set("type", "triangle" if enabled else "none")
            endpoint.set("w", "med")
            endpoint.set("len", "med")
            ln.append(endpoint)
    elif kind == "image":
        path = (source_dir / el["path"]).resolve()
        with Image.open(path) as im:
            iw, ih = im.size
        if el.get("fit", "cover") == "contain":
            scale = min(w / iw, h / ih)
            dw, dh = iw * scale, ih * scale
            shape = slide.shapes.add_picture(str(path), Inches(x+(w-dw)/2), Inches(y+(h-dh)/2), Inches(dw), Inches(dh))
        else:
            shape = slide.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(w), Inches(h))
            ratio, target_ratio = iw / ih, w / h
            if ratio > target_ratio:
                shape.crop_left = shape.crop_right = (1-target_ratio/ratio)/2
            else:
                shape.crop_top = shape.crop_bottom = (1-ratio/target_ratio)/2
        shape._element._nvXxPr.cNvPr.set("descr", el.get("alt_text", Path(el["path"]).name))
    elif kind == "chart":
        data = CategoryChartData()
        data.categories = [str(c) for c in el["categories"]]
        for series in el["series"]:
            data.add_series(series["name"], series["values"])
        chart_type = XL_CHART_TYPE.COLUMN_CLUSTERED if el.get("chart_type", "column") == "column" else XL_CHART_TYPE.LINE
        shape = slide.shapes.add_chart(chart_type, Inches(x), Inches(y), Inches(w), Inches(h), data)
        chart = shape.chart
        chart.chart_style = 10
        chart.has_legend = el.get("legend", len(el["series"]) > 1)
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
        chart.font.name = el.get("font", deck_font)
        chart.font.size = Pt(el.get("font_size", 14))
        if el.get("chart_title"):
            chart.has_title = True
            write_text(chart.chart_title.text_frame, {**el, "text": el["chart_title"]}, deck_font)
        for series, source in zip(chart.series, el["series"]):
            if "color" in source:
                rgb = color(source["color"], "chart.series.color")
                if chart_type == XL_CHART_TYPE.LINE:
                    series.format.line.color.rgb = rgb
                else:
                    series.format.fill.solid()
                    series.format.fill.fore_color.rgb = rgb
        for rpr in chart._chartSpace.xpath(".//a:defRPr | .//a:rPr"):
            ea = OxmlElement("a:ea")
            ea.set("typeface", el.get("font", deck_font))
            if rpr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}ea") is None:
                rpr.append(ea)
    else:  # table
        rows = el["rows"]
        shape = slide.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(h))
        table = shape.table
        table.first_row = el.get("header", True)
        widths = el.get("column_widths", [w/len(rows[0])] * len(rows[0]))
        for col, width in zip(table.columns, widths):
            col.width = Inches(width)
        for ri, row in enumerate(rows):
            for ci, value in enumerate(row):
                cell = table.cell(ri, ci)
                options = value if isinstance(value, dict) else {"text": value}
                opts = {**el, **options, "text": str(options["text"])}
                opts.pop("runs", None)
                if ri == 0 and el.get("header", True):
                    opts["bold"] = options.get("bold", True)
                write_text(cell.text_frame, opts, deck_font)
                fill = options.get("fill", el.get("header_fill", "E8EDF2") if ri == 0 and el.get("header", True) else el.get("fill", "FFFFFF"))
                rgb = color(fill, "table.cell.fill")
                if rgb is None:
                    cell.fill.background()
                else:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = rgb
    return shape


def check_approvals(stage, project):
    if stage is None:
        if project is not None:
            raise SpecError("--project requires --stage sample/final")
        return
    if project is None:
        raise SpecError("sample/final production requires --project with user confirmations")
    state = json.loads(Path(project).read_text(encoding="utf-8"))
    required = ("brief", "outline", "sample") if stage == "final" else ("brief", "outline")
    for key in required:
        current = state.get("versions", {}).get(key)
        approval = state.get("approvals", {}).get(key)
        approved = (isinstance(approval, dict) and approval.get("confirmed") is True
                    and isinstance(current, int) and not isinstance(current, bool)
                    and approval.get("version") == current
                    and isinstance(approval.get("user_message"), str)
                    and bool(approval["user_message"].strip()))
        waived = any(isinstance(w, dict) and w.get("stage") == key
                     and current is not None and w.get("version") == current
                     and isinstance(w.get("user_message"), str)
                     and bool(w["user_message"].strip())
                     for w in state.get("explicit_waivers", []))
        if not approved and not waived:
            raise SpecError(f"{key} version {current}: missing current user confirmation or explicit waiver")


def build(spec, source_path, output_path, stage=None, project=None):
    check_approvals(stage, project)
    validate(spec, source_path.parent)
    presentation = Presentation()
    presentation.slide_width = Inches(spec.get("width", 13.333333))
    presentation.slide_height = Inches(spec.get("height", 7.5))
    presentation.core_properties.title = spec.get("title", "Editable presentation")
    presentation.core_properties.author = spec.get("author", "")
    presentation.core_properties.subject = "Native editable PowerPoint objects"
    presentation.core_properties.comments = json.dumps({"source": source_path.name, "stage": stage,
                                                       "project": Path(project).name if project else None})
    deck_font = spec.get("font", "Arial")
    for si, item in enumerate(spec["slides"], 1):
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        sid = str(item.get("id", f"slide-{si:02d}"))
        slide._element.cSld.set("name", f"{sid}: {item.get('title', '')}")
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = color(item.get("background", "FFFFFF"), "slide.background")
        for ei, el in enumerate(item.get("elements", []), 1):
            shape = add_element(slide, el, source_path.parent, deck_font)
            shape.name = el.get("name", f"{sid}-{el['type']}-{ei:02d}")
        if item.get("notes"):
            write_text(slide.notes_slide.notes_text_frame, {"text": item["notes"], "font_size": 12}, deck_font)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix=f".{output_path.stem}-", suffix=".pptx", dir=output_path.parent)
    os.close(fd)
    try:
        presentation.save(temporary)
        # Validate the actual saved package before making it the named output.
        reopened = Presentation(temporary)
        if len(reopened.slides) != len(spec["slides"]):
            raise SpecError("saved slide count differs from source")
        os.replace(temporary, output_path)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)
    return len(presentation.slides)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("deck", type=Path)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--project", type=Path, help="Project JSON with versioned user confirmation records")
    parser.add_argument("--stage", choices=("sample", "final"), help="Check sample/final user confirmations")
    args = parser.parse_args()
    source, output = args.deck.resolve(), args.out.resolve()
    if source == output:
        parser.error("output must differ from the JSON source")
    try:
        spec = json.loads(source.read_text(encoding="utf-8"))
        count = build(spec, source, output, args.stage, args.project)
    except (SpecError, OSError, json.JSONDecodeError, TypeError, KeyError, ValueError) as exc:
        print(f"Build failed: {exc}", file=sys.stderr)
        return 2
    print(json.dumps({"output": str(output), "slides": count, "reopened": True}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
