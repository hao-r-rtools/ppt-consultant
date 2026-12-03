#!/usr/bin/env python3
"""Inspect or compose a native PPTX from user-provided template slides.

Only requested XML parts are edited. Themes, masters, drawings and original
objects are retained; this is not a screenshot or a slide redraw.
"""
from __future__ import annotations

import argparse
from copy import deepcopy
import hashlib
from itertools import product
import json
from math import dist
import os
from pathlib import Path
import posixpath
import re
import sys
import tempfile
from urllib.parse import unquote
from zipfile import ZipFile, ZIP_DEFLATED, BadZipFile

from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from academic_elements import add_callout_annotation, add_flow_steps, add_stat_callout
from build_deck import check_approvals

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"p": P, "a": A, "r": R}
PARSER = ET.XMLParser(resolve_entities=False, no_network=True)
HEX_COLOR = re.compile(r"#?[0-9a-fA-F]{6}")
DEFAULT_THEME_PALETTE = {
    "dk1": "1F2937", "lt1": "FFFFFF", "dk2": "44546A", "lt2": "E7E6E6",
    "accent1": "1B4F9C", "accent2": "2F6F73", "accent3": "5B6B8C",
    "accent4": "8B6E46", "accent5": "507BA6", "accent6": "667C57",
}
THEME_BLEND = {
    "tint": (0.12, 255),
    "soft": (0.28, 255),
    "dark": (0.80, 0),
}


class TemplateError(ValueError):
    pass


def _is_hex_color(value):
    return isinstance(value, str) and HEX_COLOR.fullmatch(value) is not None


def resolve_color_hex(value, palette=None, default="1F2937"):
    """Resolve a literal or template color token to six uppercase hex digits."""
    value = default if value is None else value
    if _is_hex_color(value):
        return value.lstrip("#").upper()
    if isinstance(value, str) and value.startswith("theme:"):
        slot, sep, suffix = value[len("theme:"):].partition("_")
        if slot in DEFAULT_THEME_PALETTE and (not sep or suffix in THEME_BLEND):
            color = palette.get(slot) if palette is not None else None
            if not _is_hex_color(color):
                color = DEFAULT_THEME_PALETTE[slot]
            color = color.lstrip("#").upper()
            if not sep:
                return color
            weight, target = THEME_BLEND[suffix]
            channels = (int(color[i:i + 2], 16) for i in (0, 2, 4))
            return "".join(f"{round(channel * weight + target * (1 - weight)):02X}"
                           for channel in channels)
    raise TemplateError(f"Expected a 6-digit hex RGB color or theme color token, got {value!r}")


def xml(data):
    return ET.fromstring(data, PARSER)


def dump(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def rels_name(part):
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part)+".rels")


def resolve(part, target):
    target = unquote(target.split("#", 1)[0])
    name = (target.lstrip("/") if target.startswith("/") else
            posixpath.normpath(posixpath.join(posixpath.dirname(part), target)))
    if name.startswith("../") or name in {"", ".", ".."}:
        raise TemplateError(f"Invalid internal relationship target: {target!r}")
    return name


def relative(part, target):
    return posixpath.relpath(target, posixpath.dirname(part))


def load_package(source):
    with ZipFile(source) as z:
        if z.testzip() is not None:
            raise TemplateError("Source PPTX ZIP failed CRC validation")
        if len(z.namelist()) != len(set(z.namelist())):
            raise TemplateError("Source package contains duplicate ZIP part names")
        return {name: z.read(name) for name in z.namelist() if not name.endswith("/")}


def _extract_theme_palette(package):
    # Prefer the first numbered theme part (theme2 before theme10).
    parts = (name for name in package if re.fullmatch(r"ppt/theme/theme[^/]*\.xml", name))
    for part in sorted(parts, key=lambda name: (len(name), name)):
        try:
            scheme = xml(package[part]).find(".//a:clrScheme", NS)
        except ET.XMLSyntaxError:
            continue
        if scheme is None:
            continue
        palette = {}
        for slot in DEFAULT_THEME_PALETTE:
            for tag, attribute in (("srgbClr", "val"), ("sysClr", "lastClr")):
                node = scheme.find(f"a:{slot}/a:{tag}", NS)
                if node is not None and _is_hex_color(node.get(attribute)):
                    palette[slot] = resolve_color_hex(node.get(attribute))
                    break
        if palette:
            return palette
    return {}


def relationships(package, part):
    return xml(package[rels_name(part)]) if rels_name(part) in package else ET.Element(f"{{{REL}}}Relationships", nsmap={None: REL})


def presentation_parts(package):
    for rel in xml(package["_rels/.rels"]):
        if rel.get("Type", "").endswith("/officeDocument"):
            main = resolve("", rel.get("Target", ""))
            break
    else:
        raise TemplateError("PPTX has no officeDocument relationship")
    root = xml(package[main])
    relmap = {r.get("Id"): r for r in relationships(package, main)}
    entries = []
    for item in root.findall("p:sldIdLst/p:sldId", NS):
        rid = item.get(f"{{{R}}}id")
        if rid not in relmap:
            raise TemplateError(f"Missing presentation relationship {rid}")
        entries.append({"id": item.get("id"), "rid": rid,
                        "part": resolve(main, relmap[rid].get("Target", ""))})
    return main, root, entries


def inspect_deck(source):
    prs = Presentation(source)
    package = load_package(source)
    main, root, entries = presentation_parts(package)
    result = {"source": str(source.resolve()), "sha256": hashlib.sha256(source.read_bytes()).hexdigest(),
              "width_inches": round(prs.slide_width/914400, 4),
              "height_inches": round(prs.slide_height/914400, 4),
              "slide_count": len(prs.slides), "slides": []}

    def visit(shapes, group_path):
        records = []
        for shape in shapes:
            record = {"shape_id": shape.shape_id, "name": shape.name,
                      "type": str(shape.shape_type), "group_path": group_path,
                      "x": round(shape.left/914400, 4), "y": round(shape.top/914400, 4),
                      "w": round(shape.width/914400, 4), "h": round(shape.height/914400, 4),
                      "coordinate_space": "group-local" if group_path else "slide"}
            if shape.shape_type == 6:
                record["editable"] = "native_group"
                record["children"] = visit(shape.shapes, group_path+[shape.shape_id])
            elif shape.shape_type == 13:
                record["editable"] = "replaceable_picture"
                record["crop"] = {k: getattr(shape, "crop_"+k) for k in ("left", "top", "right", "bottom")}
                try:
                    record["image"] = {"format": shape.image.ext, "size_pixels": shape.image.size}
                except Exception:
                    record["image"] = {"readable_by_python_pptx": False}
            elif shape.has_chart:
                record["editable"] = "native_chart_preserved_no_data_replacement_in_this_tool"
            elif shape.has_table:
                record["editable"] = "native_table_preserved_no_cell_replacement_in_this_tool"
                record["text"] = [[c.text for c in row.cells] for row in shape.table.rows]
            elif shape.has_text_frame:
                record["editable"] = "native_text_and_shape"
                record["text"] = shape.text
                fonts, sizes = set(), set()
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font.name:
                            fonts.add(run.font.name)
                        if run.font.size:
                            sizes.add(round(run.font.size.pt, 2))
                record["explicit_fonts"] = sorted(fonts)
                record["explicit_font_sizes_pt"] = sorted(sizes)
                record["font_inheritance"] = "Unspecified properties inherit from original layout/master/theme."
            else:
                record["editable"] = "native_object_preserved"
            records.append(record)
        return records

    for i, (slide, entry) in enumerate(zip(prs.slides, entries), 1):
        inherited_media = []
        for owner_label, container in (("slideLayout", slide.slide_layout), ("slideMaster", slide.slide_layout.slide_master)):
            for s in container.shapes:
                if s.shape_type == 13 or (s.shape_type == 6 and (s.width / 914400.0) >= 0.8):
                    inherited_media.append({
                        "shape_id": s.shape_id, "name": s.name, "type": str(s.shape_type),
                        "source": owner_label, "part": str(container.part.partname),
                        "x": round(s.left/914400, 3), "y": round(s.top/914400, 3),
                        "w": round(s.width/914400, 3), "h": round(s.height/914400, 3),
                    })
        item = {"source_slide": i, "part": entry["part"],
                "layout": str(slide.slide_layout.part.partname),
                "hidden": xml(package[entry["part"]]).get("show") == "0",
                "inherited_layout_master_media": inherited_media,
                "shapes": visit(slide.shapes, [])}
        if slide.has_notes_slide:
            frame = slide.notes_slide.notes_text_frame
            item["notes"] = frame.text if frame is not None else ""
        result["slides"].append(item)
    return result


def find_shape(slide, shape_id):
    if isinstance(shape_id, bool) or not isinstance(shape_id, int) or shape_id < 1:
        raise TemplateError("shape_id must be a positive integer from inspect")
    paths = {f"{{{P}}}sp": "p:nvSpPr/p:cNvPr", f"{{{P}}}pic": "p:nvPicPr/p:cNvPr",
             f"{{{P}}}grpSp": "p:nvGrpSpPr/p:cNvPr", f"{{{P}}}cxnSp": "p:nvCxnSpPr/p:cNvPr",
             f"{{{P}}}graphicFrame": "p:nvGraphicFramePr/p:cNvPr"}
    matches = []
    for shape in slide.iter():
        if shape.tag in paths:
            props = shape.find(paths[shape.tag], NS)
            if props is not None and props.get("id") == str(shape_id):
                matches.append(shape)
    if len(matches) != 1:
        raise TemplateError(f"shape_id {shape_id}: expected one object, found {len(matches)}")
    return matches[0]


RPR_ORDER = [
    "ln",
    "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill",
    "effectLst", "effectDag",
    "highlight",
    "uLnTx", "uLn",
    "uFillTx", "uFill",
    "latin", "ea", "cs", "sym",
    "hlinkClick", "hlinkMouseOver",
    "rtl", "extLst",
]
FILL_TAGS = {"noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"}


def _insert_rpr_child(rpr, element):
    local = ET.QName(element).localname
    target_idx = RPR_ORDER.index(local) if local in RPR_ORDER else len(RPR_ORDER)
    for idx, child in enumerate(list(rpr)):
        child_local = ET.QName(child).localname
        child_idx = RPR_ORDER.index(child_local) if child_local in RPR_ORDER else len(RPR_ORDER)
        if child_idx > target_idx:
            rpr.insert(idx, element)
            return
    rpr.append(element)


def _apply_run_style(rpr, spec, default_ea=None, default_latin=None, palette=None):
    if "bold" in spec and spec["bold"] is not None:
        rpr.set("b", "1" if spec["bold"] else "0")
    if "italic" in spec and spec["italic"] is not None:
        rpr.set("i", "1" if spec["italic"] else "0")
    if "size_pt" in spec and spec["size_pt"] is not None:
        size_pt = spec["size_pt"]
        if isinstance(size_pt, bool) or not isinstance(size_pt, (int, float)) or size_pt <= 0:
            raise TemplateError("run size_pt must be a positive number")
        rpr.set("sz", str(int(round(float(size_pt) * 100))))
    if "baseline" in spec and spec["baseline"] is not None:
        base_val = spec["baseline"]
        if base_val == "sup":
            rpr.set("baseline", "30000")
        elif base_val == "sub":
            rpr.set("baseline", "-25000")
        elif isinstance(base_val, int) and not isinstance(base_val, bool):
            rpr.set("baseline", str(base_val))
        else:
            raise TemplateError("run baseline must be 'sup', 'sub', or an integer offset")
    if "color" in spec and spec["color"] is not None:
        col = resolve_color_hex(spec["color"], palette)
        for child in list(rpr):
            if ET.QName(child).localname in FILL_TAGS:
                rpr.remove(child)
        solid = ET.Element(f"{{{A}}}solidFill")
        ET.SubElement(solid, f"{{{A}}}srgbClr", val=col)
        _insert_rpr_child(rpr, solid)
    latin_font = spec.get("latin_font") or spec.get("font") or default_latin
    ea_font = spec.get("ea_font") or spec.get("font") or default_ea
    if latin_font:
        node = rpr.find("a:latin", NS)
        if node is None:
            node = ET.Element(f"{{{A}}}latin")
            _insert_rpr_child(rpr, node)
        node.set("typeface", str(latin_font))
    if ea_font:
        node = rpr.find("a:ea", NS)
        if node is None:
            node = ET.Element(f"{{{A}}}ea")
            _insert_rpr_child(rpr, node)
        node.set("typeface", str(ea_font))


def _normalize_paragraphs(replacement):
    """Normalize text / runs / paragraphs replacement payload into list[list[dict]]."""
    if "paragraphs" in replacement:
        raw_paras = replacement["paragraphs"]
        if not isinstance(raw_paras, list) or not raw_paras:
            raise TemplateError("paragraphs must be a non-empty list")
        result = []
        for para in raw_paras:
            if isinstance(para, str):
                result.append([{"text": para}])
            elif isinstance(para, dict):
                if "runs" in para:
                    runs = para["runs"]
                    if not isinstance(runs, list):
                        raise TemplateError("paragraph.runs must be a list")
                    if not runs:
                        result.append([{"text": ""}])
                    else:
                        result.append(runs)
                elif isinstance(para.get("text"), str):
                    result.append([para])
                else:
                    raise TemplateError("each paragraph must have 'text' or 'runs'")
            else:
                raise TemplateError("each paragraph must be a string or object")
        return result
    if "runs" in replacement:
        runs = replacement["runs"]
        if not isinstance(runs, list) or not runs:
            raise TemplateError("runs must be a non-empty list")
        paragraphs = [[]]
        for item in runs:
            if not isinstance(item, dict) or not isinstance(item.get("text"), str):
                raise TemplateError("each run must be an object with a string 'text'")
            chunks = item["text"].split("\n")
            for idx, chunk in enumerate(chunks):
                if idx > 0:
                    paragraphs.append([])
                run_copy = dict(item)
                run_copy["text"] = chunk
                paragraphs[-1].append(run_copy)
        return paragraphs
    value = replacement.get("text")
    if not isinstance(value, str):
        raise TemplateError("text replacement requires 'text', 'runs', or 'paragraphs'")
    return [[{"text": line}] for line in value.split("\n")]


def replace_text(slide, replacement, warnings, default_ea=None, default_latin=None, palette=None):
    shape = find_shape(slide, replacement.get("shape_id"))
    body = shape.find("p:txBody", NS)
    if body is None:
        raise TemplateError(f"shape_id {replacement.get('shape_id')} is not a native text shape; table/chart cell replacement is not implicit")
    para_specs = _normalize_paragraphs(replacement)
    rep_ea = replacement.get("ea_font") or replacement.get("font") or default_ea
    rep_latin = replacement.get("latin_font") or replacement.get("font") or default_latin
    rep_color = replacement.get("color")
    new_plain = "\n".join("".join(r.get("text", "") for r in runs) for runs in para_specs)

    previous = body.findall("a:p", NS)
    old_text = "\n".join("".join(p.itertext()) for p in previous)
    if len(new_plain) > len(old_text):
        warnings.append(f"shape {replacement['shape_id']}: replacement is longer ({len(new_plain)} versus {len(old_text)} characters); check wrapping/overflow in actual rendering")
    for para in previous:
        body.remove(para)
    for i, runs in enumerate(para_specs):
        base = previous[min(i, len(previous)-1)] if previous else ET.Element(f"{{{A}}}p")
        para = ET.SubElement(body, f"{{{A}}}p")
        ppr = base.find("a:pPr", NS)
        if ppr is not None:
            para.append(deepcopy(ppr))
        old_run = base.find("a:r/a:rPr", NS)
        if old_run is None:
            old_run = base.find("a:fld/a:rPr", NS)
        for run_spec in runs:
            if not isinstance(run_spec, dict) or not isinstance(run_spec.get("text"), str):
                raise TemplateError("each run must be an object with a string 'text'")
            if rep_color is not None and "color" not in run_spec:
                run_spec = {**run_spec, "color": rep_color}
            run = ET.SubElement(para, f"{{{A}}}r")
            has_overrides = any(
                run_spec.get(k) is not None
                for k in ("bold", "italic", "size_pt", "baseline", "color", "ea_font", "latin_font", "font")
            ) or bool(rep_ea or rep_latin)
            if old_run is not None or has_overrides:
                rpr = deepcopy(old_run) if old_run is not None else ET.Element(f"{{{A}}}rPr")
                if has_overrides:
                    _apply_run_style(rpr, run_spec, default_ea=rep_ea, default_latin=rep_latin, palette=palette)
                run.append(rpr)
            text = ET.SubElement(run, f"{{{A}}}t")
            text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            text.text = run_spec["text"]
        end = base.find("a:endParaRPr", NS)
        if end is not None:
            para.append(deepcopy(end))
    props = body.find("a:bodyPr", NS)
    if props is not None:
        for node in list(props):
            if ET.QName(node).localname in {"normAutofit", "noAutofit", "spAutoFit"}:
                props.remove(node)
        warp = props.find("a:prstTxWarp", NS)
        position = list(props).index(warp)+1 if warp is not None else 0
        props.insert(position, ET.Element(f"{{{A}}}noAutofit"))

    # Allow explicit geometry overrides (in inches) e.g. widening narrow template title slots.
    if any(replacement.get(k) is not None for k in ("x", "y", "w", "h")):
        sp_pr = shape.find("p:spPr", NS)
        if sp_pr is not None:
            xfrm = sp_pr.find("a:xfrm", NS)
            if xfrm is None:
                xfrm = ET.Element(f"{{{A}}}xfrm")
                sp_pr.insert(0, xfrm)
            off = xfrm.find("a:off", NS)
            if off is None:
                off = ET.SubElement(xfrm, f"{{{A}}}off", x="0", y="0")
            ext = xfrm.find("a:ext", NS)
            if ext is None:
                ext = ET.SubElement(xfrm, f"{{{A}}}ext", cx="0", cy="0")
            if replacement.get("x") is not None:
                off.set("x", str(int(round(float(replacement["x"]) * 914400))))
            if replacement.get("y") is not None:
                off.set("y", str(int(round(float(replacement["y"]) * 914400))))
            if replacement.get("w") is not None:
                ext.set("cx", str(int(round(float(replacement["w"]) * 914400))))
            if replacement.get("h") is not None:
                ext.set("cy", str(int(round(float(replacement["h"]) * 914400))))


def strip_slide_animations(slide):
    """Remove slide transitions and object entrance/emphasis animations."""
    transitions = 0
    timings = 0
    for child in list(slide):
        local = ET.QName(child).localname
        if local == "transition":
            slide.remove(child)
            transitions += 1
        elif local == "timing":
            slide.remove(child)
            timings += 1
        elif local == "AlternateContent":
            sub_locals = {ET.QName(n).localname for n in child.iter()}
            if "transition" in sub_locals or "timing" in sub_locals:
                slide.remove(child)
                if "transition" in sub_locals:
                    transitions += 1
                if "timing" in sub_locals:
                    timings += 1
    return transitions, timings


def remove_shape(slide, shape_id):
    shape = find_shape(slide, shape_id)
    parent = shape.getparent()
    if parent is None:
        raise TemplateError(f"shape_id {shape_id} has no removable parent")
    parent.remove(shape)


def _hex_rgb(value, default="1F2937", palette=None):
    return RGBColor.from_string(resolve_color_hex(value, palette, default))


def _apply_pptx_run_font(run, spec, default_ea=None, default_latin=None, palette=None):
    ea = spec.get("ea_font") or spec.get("font") or default_ea
    latin = spec.get("latin_font") or spec.get("font") or default_latin
    if latin:
        run.font.name = str(latin)
    if spec.get("font_size") is not None or spec.get("size_pt") is not None:
        sz = spec.get("size_pt", spec.get("font_size"))
        run.font.size = Pt(float(sz))
    if spec.get("bold") is not None:
        run.font.bold = bool(spec["bold"])
    if spec.get("italic") is not None:
        run.font.italic = bool(spec["italic"])
    if spec.get("color") is not None:
        run.font.color.rgb = _hex_rgb(spec["color"], palette=palette)
    rpr = run._r.get_or_add_rPr()
    baseline = spec.get("baseline")
    if baseline == "sup":
        rpr.set("baseline", "30000")
    elif baseline == "sub":
        rpr.set("baseline", "-25000")
    elif isinstance(baseline, int) and not isinstance(baseline, bool):
        rpr.set("baseline", str(baseline))
    if ea:
        node = rpr.find(f"{{{A}}}ea")
        if node is None:
            node = OxmlElement("a:ea")
            rpr.append(node)
        node.set("typeface", str(ea))


def _write_pptx_text_frame(frame, spec, default_ea=None, default_latin=None, palette=None):
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    mx = float(spec.get("margin_x", spec.get("margin", 0.06)))
    my = float(spec.get("margin_y", spec.get("margin", 0.04)))
    frame.margin_left = frame.margin_right = Inches(mx)
    frame.margin_top = frame.margin_bottom = Inches(my)
    frame.vertical_anchor = {
        "top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM
    }[spec.get("vertical_align", "top")]
    align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
    align = align_map[spec.get("align", "left")]
    line_spacing = spec.get("line_spacing", 1.18)
    space_after = float(spec.get("space_after", 4))

    parts = spec.get("runs") or [{"text": spec.get("text", "")}]
    para = frame.paragraphs[0]
    para.alignment = align
    para.line_spacing = line_spacing
    para.space_after = Pt(space_after)
    for part in parts:
        text = str(part.get("text", ""))
        merged = {**spec, **part}
        for idx, chunk in enumerate(text.split("\n")):
            if idx > 0:
                para = frame.add_paragraph()
                para.alignment = align
                para.line_spacing = line_spacing
                para.space_after = Pt(space_after)
            run = para.add_run()
            run.text = chunk
            _apply_pptx_run_font(run, merged, default_ea=default_ea, default_latin=default_latin, palette=palette)


def _set_cell_border(tc_pr, side_tag, width_emu=None, hex_color=None):
    for existing in list(tc_pr.findall(f"{{{A}}}{side_tag}")):
        tc_pr.remove(existing)
    ln = OxmlElement(f"a:{side_tag}")
    if width_emu is None or hex_color is None:
        ln.append(OxmlElement("a:noFill"))
    else:
        ln.set("w", str(int(width_emu)))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solid = OxmlElement("a:solidFill")
        clr = OxmlElement("a:srgbClr")
        clr.set("val", hex_color.lstrip("#").upper())
        solid.append(clr)
        ln.append(solid)
    # Insert border elements at the start of tcPr in OOXML order (lnL, lnR, lnT, lnB)
    order = ["lnL", "lnR", "lnT", "lnB"]
    target_idx = order.index(side_tag)
    inserted = False
    for i, child in enumerate(list(tc_pr)):
        local = child.tag.rsplit("}", 1)[-1]
        if local in order and order.index(local) > target_idx:
            tc_pr.insert(i, ln)
            inserted = True
            break
        if local not in order:
            tc_pr.insert(i, ln)
            inserted = True
            break
    if not inserted:
        tc_pr.append(ln)


def _add_synthesized_element(slide, el, plan_dir, default_ea=None, default_latin=None, palette=None):
    kind = el.get("type")
    if kind not in {"text", "badge", "image", "line", "highlight_box", "three_line_table",
                    "stat_callout", "flow_steps", "callout_annotation"}:
        raise TemplateError(f"Unsupported add_elements type: {kind!r}")
    name = el.get("name")

    if kind == "stat_callout":
        return add_stat_callout(
            slide, el, default_ea=default_ea, default_latin=default_latin, palette=palette,
            hex_rgb_fn=_hex_rgb, write_text_fn=_write_pptx_text_frame, error_cls=TemplateError,
        )
    if kind == "flow_steps":
        return add_flow_steps(
            slide, el, default_ea=default_ea, default_latin=default_latin, palette=palette,
            hex_rgb_fn=_hex_rgb, write_text_fn=_write_pptx_text_frame, error_cls=TemplateError,
        )
    if kind == "callout_annotation":
        return add_callout_annotation(
            slide, el, default_ea=default_ea, default_latin=default_latin, palette=palette,
            hex_rgb_fn=_hex_rgb, write_text_fn=_write_pptx_text_frame, error_cls=TemplateError,
        )

    if kind == "line":
        x1 = float(el.get("x1", el.get("x", 0)))
        y1 = float(el.get("y1", el.get("y", 0)))
        x2 = float(el.get("x2", x1 + float(el.get("w", 0))))
        y2 = float(el.get("y2", y1 + float(el.get("h", 0))))
        conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        conn.line.color.rgb = _hex_rgb(el.get("color", "CBD5E1"), palette=palette)
        conn.line.width = Pt(float(el.get("width_pt", 0.75)))
        if name:
            conn.name = name
        return conn

    x, y, w, h = float(el["x"]), float(el["y"]), float(el["w"]), float(el["h"])

    if kind == "text":
        if el.get("fill") or el.get("border_color"):
            shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
            if el.get("fill"):
                shape.fill.solid()
                shape.fill.fore_color.rgb = _hex_rgb(el["fill"], palette=palette)
            else:
                shape.fill.background()
            if el.get("border_color"):
                shape.line.color.rgb = _hex_rgb(el["border_color"], palette=palette)
                shape.line.width = Pt(float(el.get("border_pt", 0.75)))
            else:
                shape.line.fill.background()
        else:
            shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        _write_pptx_text_frame(shape.text_frame, el, default_ea=default_ea, default_latin=default_latin, palette=palette)
        if name:
            shape.name = name
        return shape

    if kind == "badge":
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        if shape.adjustments:
            shape.adjustments[0] = float(el.get("radius", 0.35))
        shape.fill.solid()
        shape.fill.fore_color.rgb = _hex_rgb(el.get("fill", "theme:accent1_tint"), palette=palette)
        if el.get("border_color"):
            shape.line.color.rgb = _hex_rgb(el["border_color"], palette=palette)
            shape.line.width = Pt(float(el.get("border_pt", 0.5)))
        else:
            shape.line.fill.background()
        shape.shadow.inherit = False
        badge_spec = {
            "font_size": 12, "color": "theme:accent1", "align": "center", "vertical_align": "middle",
            "margin_x": 0.1, "margin_y": 0.02, "space_after": 0, **el,
        }
        _write_pptx_text_frame(shape.text_frame, badge_spec, default_ea=default_ea, default_latin=default_latin, palette=palette)
        if name:
            shape.name = name
        return shape

    if kind == "highlight_box":
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        shape.fill.background()
        shape.line.color.rgb = _hex_rgb(el.get("color", "D97706"), palette=palette)
        shape.line.width = Pt(float(el.get("width_pt", 1.5)))
        if el.get("dash") == "dash":
            shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        shape.shadow.inherit = False
        if name:
            shape.name = name
        return shape

    if kind == "image":
        raw_path = el.get("path")
        if not raw_path:
            raise TemplateError("add_elements image requires 'path'")
        img_file = (plan_dir / raw_path).resolve()
        if not img_file.is_file():
            raise TemplateError(f"add_elements image not found: {img_file}")
        with Image.open(img_file) as im:
            iw, ih = im.size
        # Always preserve aspect ratio inside (x, y, w, h) centered.
        scale = min(w / iw, h / ih)
        nw, nh = iw * scale, ih * scale
        nx, ny = x + (w - nw) / 2.0, y + (h - nh) / 2.0
        pic = slide.shapes.add_picture(str(img_file), Inches(nx), Inches(ny), Inches(nw), Inches(nh))
        if el.get("border_color"):
            pic.line.color.rgb = _hex_rgb(el["border_color"], palette=palette)
            pic.line.width = Pt(float(el.get("border_pt", 0.75)))
        if name:
            pic.name = name
        return pic

    # kind == "three_line_table"
    headers = el.get("headers") or []
    rows = el.get("rows") or []
    if not headers or not isinstance(headers, list):
        raise TemplateError("three_line_table requires non-empty 'headers' list")
    ncols = len(headers)
    nrows = 1 + len(rows)
    graphic = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(w), Inches(h))
    table = graphic.table
    # Disable default PowerPoint banded/colored table style so three-line rules shine cleanly.
    tbl_pr = table._tbl.tblPr
    for attr in ("firstRow", "bandRow", "bandCol", "firstCol", "lastCol", "lastRow"):
        tbl_pr.set(attr, "0")
    col_widths = el.get("col_widths")
    if col_widths and len(col_widths) == ncols:
        for ci, cw in enumerate(col_widths):
            table.columns[ci].width = Inches(float(cw))

    rule_color = resolve_color_hex(el.get("rule_color", "theme:accent1"), palette=palette)
    header_fill = el.get("header_fill")
    highlight_rows = set(el.get("highlight_rows") or [])
    highlight_fill = resolve_color_hex(el.get("highlight_fill", "theme:accent1_tint"), palette=palette)
    header_sz = float(el.get("header_font_size", 13))
    body_sz = float(el.get("body_font_size", 12))
    text_color = resolve_color_hex(el.get("text_color", "1F2937"), palette=palette)
    header_color = resolve_color_hex(el.get("header_color", rule_color), palette=palette)
    col_aligns = el.get("col_aligns")

    all_rows = [headers] + rows
    for ri, row_vals in enumerate(all_rows):
        is_header = (ri == 0)
        is_last = (ri == nrows - 1)
        is_hl = (not is_header) and ((ri - 1) in highlight_rows)
        for ci in range(ncols):
            val = str(row_vals[ci]) if ci < len(row_vals) else ""
            cell = table.cell(ri, ci)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            if is_header and header_fill:
                cell.fill.solid()
                cell.fill.fore_color.rgb = _hex_rgb(header_fill, palette=palette)
            elif is_hl:
                cell.fill.solid()
                cell.fill.fore_color.rgb = _hex_rgb(highlight_fill, palette=palette)
            else:
                cell.fill.background()

            tc_pr = cell._tc.get_or_add_tcPr()
            _set_cell_border(tc_pr, "lnL", None, None)
            _set_cell_border(tc_pr, "lnR", None, None)
            if is_header:
                _set_cell_border(tc_pr, "lnT", 19050, rule_color)
                _set_cell_border(tc_pr, "lnB", 9525, rule_color)
            elif ri == 1:
                # Duplicate the 0.75pt header rule on row 1's top border so LibreOffice
                # does not override row 0's bottom border with an explicit noFill.
                _set_cell_border(tc_pr, "lnT", 9525, rule_color)
                _set_cell_border(tc_pr, "lnB", 19050 if is_last else None, rule_color if is_last else None)
            elif is_last:
                _set_cell_border(tc_pr, "lnT", None, None)
                _set_cell_border(tc_pr, "lnB", 19050, rule_color)
            else:
                _set_cell_border(tc_pr, "lnT", None, None)
                _set_cell_border(tc_pr, "lnB", None, None)

            if col_aligns and ci < len(col_aligns):
                al = col_aligns[ci]
            elif is_header:
                al = "left" if ci == 0 else "right"
            else:
                al = "left" if ci == 0 else "right"
            cell_spec = {
                "text": val,
                "font_size": header_sz if is_header else body_sz,
                "bold": is_header or is_hl,
                "color": header_color if is_header else text_color,
                "align": al,
                "vertical_align": "middle",
                "space_after": 0,
                "line_spacing": 1.1,
            }
            _write_pptx_text_frame(cell.text_frame, cell_spec, default_ea=default_ea, default_latin=default_latin, palette=palette)
    if name:
        graphic.name = name
    return graphic


class Composer:
    def __init__(self, source):
        self.source = source
        self.package = load_package(source)
        self.theme_palette = _extract_theme_palette(self.package)
        self.original_parts = len(self.package)
        self.types = xml(self.package["[Content_Types].xml"])
        self.content_types = {n.get("PartName", "").lstrip("/"): n.get("ContentType") for n in self.types if ET.QName(n).localname == "Override"}
        self.counter = 0
        self.warnings = []

    def unique_part(self, old):
        directory, base = posixpath.split(old)
        stem, ext = posixpath.splitext(base)
        while True:
            self.counter += 1
            new = posixpath.join(directory, f"{stem}_pc{self.counter}{ext}")
            if new not in self.package:
                return new

    def register(self, new, old=None, content_type=None):
        ctype = content_type or self.content_types.get(old)
        if ctype:
            ET.SubElement(self.types, f"{{{CT}}}Override", PartName="/"+new, ContentType=ctype)
            self.content_types[new] = ctype

    def clone_dependency(self, old, mapping):
        if old in mapping:
            return mapping[old]
        if old not in self.package:
            raise TemplateError(f"Missing source dependency: {old}")
        new = self.unique_part(old)
        mapping[old] = new
        self.package[new] = self.package[old]
        self.register(new, old)
        rels = relationships(self.package, old)
        for rel in rels:
            if rel.get("TargetMode") == "External":
                continue
            typ = rel.get("Type", "").rsplit("/", 1)[-1]
            target = resolve(old, rel.get("Target", ""))
            # Images/themes are immutable shared assets. Backlinks to slides
            # must be redirected by compose, never recursively clone a deck.
            if typ in {"image", "theme", "slide", "slideLayout", "slideMaster", "notesMaster"}:
                continue
            rel.set("Target", relative(new, self.clone_dependency(target, mapping)))
        if len(rels):
            self.package[rels_name(new)] = dump(rels)
        return new

    def replace_image(self, slide, slide_part, rels, replacement, plan_dir):
        shape = find_shape(slide, replacement.get("shape_id"))
        if shape.tag != f"{{{P}}}pic":
            raise TemplateError(f"shape_id {replacement.get('shape_id')} is not a picture")
        blip = shape.find("p:blipFill/a:blip", NS)
        if blip is None or blip.get(f"{{{R}}}link"):
            raise TemplateError("Linked/external or unsupported picture cannot be silently replaced")
        # Office may prefer an SVG alternative over the primary raster blip.
        # Remove that alternative only on this picture when inserting a raster.
        # Creative-effect image layers require a more specific editor: simply
        # changing their base blip could continue showing the previous image.
        if any(ET.QName(node).localname == "imgProps" for node in shape.iter()):
            raise TemplateError("Creative-effect imgProps picture layers require explicit reconstruction; no replacement was saved")
        svg_nodes = [node for node in shape.iter() if ET.QName(node).localname == "svgBlip"]
        svg_ids = {v for node in svg_nodes for k, v in node.attrib.items() if k.startswith("{"+R+"}")}
        if any(node is not blip and node not in svg_nodes and
               (node.get(f"{{{R}}}embed") or node.get(f"{{{R}}}link"))
               for node in shape.iter()):
            raise TemplateError("Picture contains an unsupported alternative image layer; no replacement was saved")
        value = replacement.get("path")
        if not isinstance(value, str) or not value:
            raise TemplateError("Image replacement requires a local path")
        path = (plan_dir/value).resolve()
        if not path.is_file():
            raise TemplateError(f"Replacement image does not exist: {path}")
        with Image.open(path) as im:
            im.verify()
            form = im.format
        with Image.open(path) as im:
            img_w, img_h = im.size
        formats = {"PNG": ("png", "image/png"), "JPEG": ("jpg", "image/jpeg"),
                   "GIF": ("gif", "image/gif"), "TIFF": ("tiff", "image/tiff"), "BMP": ("bmp", "image/bmp")}
        if form not in formats:
            raise TemplateError(f"Unsupported replacement image format {form}; use PNG/JPEG")
        suffix, mime = formats[form]
        content = path.read_bytes()
        media = "ppt/media/pc_"+hashlib.sha256(content).hexdigest()[:24]+"."+suffix
        if media not in self.package:
            self.package[media] = content
            self.register(media, content_type=mime)
        existing = {r.get("Id") for r in rels}
        num = 1
        while f"rIdPCImage{num}" in existing:
            num += 1
        rid = f"rIdPCImage{num}"
        ET.SubElement(rels, f"{{{REL}}}Relationship", Id=rid, Type=R+"/image", Target=relative(slide_part, media))
        old = blip.get(f"{{{R}}}embed")
        blip.set(f"{{{R}}}embed", rid)
        for node in svg_nodes:
            parent = node.getparent()
            parent.remove(node)
            while parent is not None and not len(parent) and ET.QName(parent).localname in {"ext", "extLst"}:
                holder = parent.getparent()
                if holder is None:
                    break
                holder.remove(parent)
                parent = holder
        if svg_nodes:
            self.warnings.append(f"picture {replacement['shape_id']}: old SVG alternative removed only from replaced picture; new raster is authoritative")
        old_ids = svg_ids | ({old} if old else set())
        referenced_ids = {v for node in slide.iter() for k, v in node.attrib.items() if k.startswith("{"+R+"}")}
        for rel in list(rels):
            if rel.get("Id") in old_ids - referenced_ids and rel.get("Type", "").endswith("/image"):
                rels.remove(rel)

        fit = replacement.get("fit")
        if fit not in (None, "contain", "keep"):
            raise TemplateError(f"picture {replacement['shape_id']}: unsupported fit mode {fit!r} (use 'contain' or omit)")
        blip_fill = shape.find("p:blipFill", NS)
        xfrm = shape.find("p:spPr/a:xfrm", NS)
        if fit == "contain":
            if blip_fill is not None:
                for src_rect in list(blip_fill.findall("a:srcRect", NS)):
                    blip_fill.remove(src_rect)
            if xfrm is not None and img_w > 0 and img_h > 0:
                off = xfrm.find("a:off", NS)
                ext = xfrm.find("a:ext", NS)
                if off is not None and ext is not None:
                    x, y = int(off.get("x", "0")), int(off.get("y", "0"))
                    cx, cy = int(ext.get("cx", "0")), int(ext.get("cy", "0"))
                    if cx > 0 and cy > 0:
                        scale = min(cx / img_w, cy / img_h)
                        new_cx = max(1, int(round(img_w * scale)))
                        new_cy = max(1, int(round(img_h * scale)))
                        off.set("x", str(x + (cx - new_cx) // 2))
                        off.set("y", str(y + (cy - new_cy) // 2))
                        ext.set("cx", str(new_cx))
                        ext.set("cy", str(new_cy))
        else:
            # Keep the template's picture geometry, crop, effects and object id.
            if xfrm is not None and img_w > 0 and img_h > 0:
                ext = xfrm.find("a:ext", NS)
                if ext is not None:
                    cx, cy = int(ext.get("cx", "0")), int(ext.get("cy", "0"))
                    if cx > 0 and cy > 0:
                        src_rect = blip_fill.find("a:srcRect", NS) if blip_fill is not None else None
                        cl = int(src_rect.get("l", "0")) / 100000.0 if src_rect is not None else 0.0
                        cr = int(src_rect.get("r", "0")) / 100000.0 if src_rect is not None else 0.0
                        ct = int(src_rect.get("t", "0")) / 100000.0 if src_rect is not None else 0.0
                        cb = int(src_rect.get("b", "0")) / 100000.0 if src_rect is not None else 0.0
                        eff_w = img_w * max(0.01, 1.0 - cl - cr)
                        eff_h = img_h * max(0.01, 1.0 - ct - cb)
                        ratio_img = eff_w / eff_h
                        ratio_box = cx / cy
                        distortion = max(ratio_img / ratio_box, ratio_box / ratio_img) - 1.0
                        if distortion > 0.10:
                            self.warnings.append(
                                f"picture {replacement['shape_id']}: aspect ratio differs by {distortion*100:.0f}% from template slot; "
                                f"set fit='contain' or crop image to avoid distortion"
                            )
            self.warnings.append(f"picture {replacement['shape_id']}: template crop/geometry retained; check new image aspect and framing in actual rendering")

    def compose(self, plan, plan_dir, keep_animations=False):
        if not isinstance(plan, dict) or not isinstance(plan.get("slides"), list) or not plan["slides"]:
            raise TemplateError("plan.slides must be a non-empty list")
        main, presentation, source_slides = presentation_parts(self.package)
        source_rows = relationships(self.package, main)
        current_list = presentation.find("p:sldIdLst", NS)
        if current_list is None:
            raise TemplateError("Source has no slide list")
        for node in list(current_list):
            current_list.remove(node)
        for rel in list(source_rows):
            if rel.get("Type", "").endswith("/slide"):
                source_rows.remove(rel)
        # Old custom-show membership and sections reference old slide ids.
        # Keep the template design; remove only obsolete navigation metadata.
        for node in list(presentation.iter()):
            if ET.QName(node).localname in {"custShowLst", "sectionLst"} and node.getparent() is not None:
                parent = node.getparent()
                parent.remove(node)
                if ET.QName(parent).localname == "ext" and not len(parent):
                    holder = parent.getparent()
                    holder.remove(parent)
                    if ET.QName(holder).localname == "extLst" and not len(holder):
                        holder.getparent().remove(holder)
                self.warnings.append("Original custom shows/section metadata removed because slide membership changed")
        default_ea = plan.get("default_ea_font")
        default_latin = plan.get("default_latin_font")
        strip_anim = not (keep_animations or bool(plan.get("keep_animations", False)))
        self.default_ea = default_ea
        self.default_latin = default_latin
        self.plan_dir = plan_dir
        self.slide_notes = {}
        self.slide_add_elements = {}
        total_stripped_transitions = 0
        total_stripped_timings = 0
        new_slides, first_clone, records = [], {}, []
        source_for_clone = {}
        used_ids = {r.get("Id") for r in source_rows}
        for index, selection in enumerate(plan["slides"], 1):
            if not isinstance(selection, dict):
                raise TemplateError("Each slide selection must be an object")
            number = selection.get("source_slide")
            if isinstance(number, bool) or not isinstance(number, int) or not 1 <= number <= len(source_slides):
                raise TemplateError(f"source_slide must be between 1 and {len(source_slides)}")
            if "notes" in selection:
                if not isinstance(selection["notes"], str):
                    raise TemplateError(f"slide {index}: notes must be a string")
                self.slide_notes[index - 1] = selection["notes"]
            if "add_elements" in selection:
                added = selection["add_elements"]
                if not isinstance(added, list) or any(not isinstance(e, dict) for e in added):
                    raise TemplateError(f"slide {index}: add_elements must be an array of objects")
                if added:
                    self.slide_add_elements[index - 1] = added
            old = source_slides[number-1]["part"]
            new = self.unique_part(old)
            self.package[new] = self.package[old]
            self.register(new, old)
            first_clone.setdefault(old, new)
            source_for_clone[new] = old
            slide = xml(self.package[old])
            rels = relationships(self.package, old)
            dependency_map = {old: new}
            notes = []
            for rel in rels:
                if rel.get("TargetMode") == "External":
                    continue
                typ = rel.get("Type", "").rsplit("/", 1)[-1]
                if typ in {"notesSlide", "comments", "chart", "chartEx", "diagramData", "diagramLayout", "diagramQuickStyle", "diagramColors", "oleObject", "package"}:
                    target = resolve(old, rel.get("Target", ""))
                    cloned = self.clone_dependency(target, dependency_map)
                    rel.set("Target", relative(new, cloned))
                    if typ == "notesSlide":
                        nr = relationships(self.package, cloned)
                        for back in nr:
                            if back.get("Type", "").endswith("/slide") and resolve(cloned, back.get("Target", "")) == old:
                                back.set("Target", relative(cloned, new))
                        self.package[rels_name(cloned)] = dump(nr)
                        notes.append(cloned)
            if strip_anim and not selection.get("keep_animations", False):
                t_cnt, m_cnt = strip_slide_animations(slide)
                total_stripped_transitions += t_cnt
                total_stripped_timings += m_cnt
            removals = selection.get("remove_shape_ids", [])
            if not isinstance(removals, list):
                raise TemplateError(f"slide {index}: remove_shape_ids must be an array of shape IDs")
            for rem_id in removals:
                remove_shape(slide, rem_id)
            changes = selection.get("text_replacements", [])
            images = selection.get("image_replacements", [])
            for label, replacements in (("text_replacements", changes), ("image_replacements", images)):
                if not isinstance(replacements, list) or any(not isinstance(r, dict) for r in replacements):
                    raise TemplateError(f"{label} must be an array of objects")
                ids = [r.get("shape_id") for r in replacements]
                if len(ids) != len(set(str(i) for i in ids)):
                    raise TemplateError(f"Duplicate shape_id in {label}")
            for replacement in changes:
                replace_text(slide, replacement, self.warnings, default_ea=default_ea, default_latin=default_latin, palette=self.theme_palette)
            for replacement in images:
                self.replace_image(slide, new, rels, replacement, plan_dir)
            rid = f"rIdPCSlide{index}"
            while rid in used_ids:
                rid += "x"
            used_ids.add(rid)
            ET.SubElement(source_rows, f"{{{REL}}}Relationship", Id=rid, Type=R+"/slide", Target=relative(main, new))
            ET.SubElement(current_list, f"{{{P}}}sldId", id=str(255+index), attrib={f"{{{R}}}id": rid})
            self.package[new] = dump(slide)
            self.package[rels_name(new)] = dump(rels)
            new_slides.append(new)
            records.append({"page": index, "source_slide": number, "part": new,
                            "removed_shapes": len(removals),
                            "added_elements": len(self.slide_add_elements.get(index - 1, [])),
                            "text_replacements": len(changes), "image_replacements": len(images),
                            "notes_parts": notes})
        # Redirect internal page hyperlinks to selected clones. Remove links to
        # omitted pages instead of leaving old content reachable through them.
        link_parts = [(new, source_for_clone[new], new) for new in new_slides]
        for record in records:
            origin = source_slides[record["source_slide"]-1]["part"]
            link_parts.extend((note, origin, record["part"]) for note in record["notes_parts"])
        for owner, origin, current_slide in link_parts:
            rels = relationships(self.package, owner)
            slide = xml(self.package[owner])
            for rel in list(rels):
                if rel.get("TargetMode") == "External" or not rel.get("Type", "").endswith("/slide"):
                    continue
                target = resolve(owner, rel.get("Target", ""))
                if target == current_slide:
                    continue
                if target == origin:
                    rel.set("Target", relative(owner, current_slide))
                elif target in first_clone:
                    rel.set("Target", relative(owner, first_clone[target]))
                else:
                    rid = rel.get("Id")
                    referring = [node for node in slide.iter() if node.get(f"{{{R}}}id") == rid]
                    if any(ET.QName(node).localname not in {"hlinkClick", "hlinkMouseOver"} for node in referring):
                        raise TemplateError("Cannot safely remove an unsupported relationship to an omitted source slide")
                    for node in referring:
                        node.getparent().remove(node)
                    rels.remove(rel)
                    self.warnings.append("Internal hyperlink to omitted source page removed")
            self.package[owner] = dump(slide)
            self.package[rels_name(owner)] = dump(rels)
        self.package[main] = dump(presentation)
        self.package[rels_name(main)] = dump(source_rows)
        roots = xml(self.package["_rels/.rels"])
        for rel in list(roots):
            if "thumbnail" in rel.get("Type", "") or "digital-signature" in rel.get("Type", ""):
                roots.remove(rel)
        self.package["_rels/.rels"] = dump(roots)
        if "docProps/app.xml" in self.package:
            props = xml(self.package["docProps/app.xml"])
            for node in list(props):
                local = ET.QName(node).localname
                if local == "Slides":
                    node.text = str(len(new_slides))
                elif local in {"HeadingPairs", "TitlesOfParts"}:
                    props.remove(node)
            self.package["docProps/app.xml"] = dump(props)
        for rule in plan.get("remove_layout_master_shapes", []):
            part_key = str(rule.get("part", "")).lstrip("/")
            if part_key not in self.package:
                continue
            part_xml = xml(self.package[part_key])
            removed_any = False
            for sid in rule.get("shape_ids", []):
                try:
                    remove_shape(part_xml, sid)
                    removed_any = True
                except TemplateError:
                    pass
            if removed_any:
                self.package[part_key] = dump(part_xml)

        if plan.get("strip_inherited_logos"):
            # Remove small (<15% area) inherited logo pictures and corner vector logo groups from layouts/masters.
            sld_sz = presentation.find("p:sldSz", NS)
            sw = int(sld_sz.get("cx", "12192000")) if sld_sz is not None else 12192000
            sh = int(sld_sz.get("cy", "6858000")) if sld_sz is not None else 6858000
            canvas_area = max(1, sw * sh)
            for part_name in list(self.package):
                if not (part_name.startswith("ppt/slideLayouts/slideLayout") or part_name.startswith("ppt/slideMasters/slideMaster")) or not part_name.endswith(".xml"):
                    continue
                part_xml = xml(self.package[part_name])
                removed_any = False
                for pic in list(part_xml.findall(".//p:pic", NS)):
                    ext = pic.find(".//a:ext", NS)
                    if ext is None:
                        continue
                    try:
                        area = int(ext.get("cx", "0")) * int(ext.get("cy", "0"))
                    except ValueError:
                        continue
                    if 0 < area < 0.15 * canvas_area and pic.getparent() is not None:
                        pic.getparent().remove(pic)
                        removed_any = True
                sp_tree = part_xml.find("p:cSld/p:spTree", NS)
                if sp_tree is not None:
                    for grp in list(sp_tree.findall("p:grpSp", NS)):
                        xfrm = grp.find("p:grpSpPr/a:xfrm", NS)
                        if xfrm is None:
                            continue
                        off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
                        if off is None or ext is None:
                            continue
                        try:
                            gy = int(off.get("y", "0")) / 914400.0
                            gw = int(ext.get("cx", "0")) / 914400.0
                            gh = int(ext.get("cy", "0")) / 914400.0
                        except ValueError:
                            continue
                        if gw >= 0.8 and (gw * gh * 914400 * 914400) < 0.12 * canvas_area and (gy < 1.2 or gy > 6.2):
                            sp_tree.remove(grp)
                            removed_any = True
                if removed_any:
                    self.package[part_name] = dump(part_xml)

        if strip_anim:
            # Also strip inherited transitions/timings from all slideLayouts and slideMasters so WPS/PowerPoint cannot inherit flip animations.
            for part_name in list(self.package):
                if not (
                    part_name.startswith("ppt/slideLayouts/slideLayout")
                    or part_name.startswith("ppt/slideMasters/slideMaster")
                ) or not part_name.endswith(".xml"):
                    continue
                part_xml = xml(self.package[part_name])
                lt_cnt, lm_cnt = strip_slide_animations(part_xml)
                if lt_cnt or lm_cnt:
                    total_stripped_transitions += lt_cnt
                    total_stripped_timings += lm_cnt
                    self.package[part_name] = dump(part_xml)

        # Reachability pruning removes old slides and unused source media.
        reachable = {"_rels/.rels"}
        todo = [("", roots)]
        while todo:
            part, rels = todo.pop()
            for rel in rels:
                if rel.get("TargetMode") == "External":
                    continue
                target = resolve(part, rel.get("Target", ""))
                if target not in self.package:
                    raise TemplateError(f"Missing package relationship target: {part} -> {target}")
                if target in reachable:
                    continue
                reachable.add(target)
                rn = rels_name(target)
                if rn in self.package:
                    reachable.add(rn)
                    todo.append((target, xml(self.package[rn])))
        for node in list(self.types):
            if ET.QName(node).localname == "Override" and node.get("PartName", "").lstrip("/") not in reachable:
                self.types.remove(node)
        self.package["[Content_Types].xml"] = dump(self.types)
        reachable.add("[Content_Types].xml")
        self.package = {name: data for name, data in self.package.items() if name in reachable}
        return {"source": str(self.source.resolve()), "slide_count": len(new_slides),
                "slides": records, "parts_before": self.original_parts,
                "parts_after": len(self.package),
                "theme_palette": self.theme_palette,
                "animations_stripped": {"transitions": total_stripped_transitions, "timings": total_stripped_timings},
                "warnings": sorted(set(self.warnings)),
                "actual_render": "not_tested", "target_application": "not_tested"}

    def save(self, destination, expected_slides, overwrite=False):
        if destination.resolve() == self.source.resolve():
            raise TemplateError("Output must not overwrite the source template")
        if destination.exists() and not overwrite:
            raise TemplateError("Output already exists; choose a versioned name or explicitly pass --overwrite")
        destination.parent.mkdir(parents=True, exist_ok=True)
        fd, temp = tempfile.mkstemp(prefix=".template-", suffix=".pptx", dir=destination.parent)
        os.close(fd)
        try:
            with ZipFile(temp, "w", ZIP_DEFLATED) as z:
                for name, data in self.package.items():
                    z.writestr(name, data)
            with ZipFile(temp) as z:
                if z.testzip() is not None:
                    raise TemplateError("Composed PPTX failed CRC validation")
                for name in z.namelist():
                    if name.endswith((".xml", ".rels")):
                        xml(z.read(name))
            reopened = Presentation(temp)
            if len(reopened.slides) != expected_slides:
                raise TemplateError("Saved slide count differs from composition plan")
            needs_post_pass = bool(getattr(self, "slide_notes", None)) or bool(getattr(self, "slide_add_elements", None))
            if needs_post_pass:
                for idx, elements in getattr(self, "slide_add_elements", {}).items():
                    target_slide = reopened.slides[idx]
                    for el in elements:
                        _add_synthesized_element(
                            target_slide, el, self.plan_dir,
                            default_ea=getattr(self, "default_ea", None),
                            default_latin=getattr(self, "default_latin", None),
                            palette=getattr(self, "theme_palette", None),
                        )
                for idx, note_text in getattr(self, "slide_notes", {}).items():
                    frame = reopened.slides[idx].notes_slide.notes_text_frame
                    if frame is not None:
                        frame.text = note_text
                reopened.save(temp)
                with ZipFile(temp) as z:
                    if z.testzip() is not None:
                        raise TemplateError("Composed PPTX with synthesized elements/notes failed CRC validation")
                    for name in z.namelist():
                        if name.endswith((".xml", ".rels")):
                            xml(z.read(name))
                reopened_again = Presentation(temp)
                if len(reopened_again.slides) != expected_slides:
                    raise TemplateError("Saved slide count differs after writing synthesized elements/notes")
            os.replace(temp, destination)
        finally:
            if os.path.exists(temp):
                os.unlink(temp)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    inspect = sub.add_parser("inspect")
    inspect.add_argument("source", type=Path)
    inspect.add_argument("--out", required=True, type=Path)
    compose = sub.add_parser("compose")
    compose.add_argument("source", type=Path)
    compose.add_argument("plan", type=Path)
    compose.add_argument("--out", required=True, type=Path)
    compose.add_argument("--project", type=Path)
    compose.add_argument("--stage", choices=("sample", "final"))
    compose.add_argument("--overwrite", action="store_true")
    compose.add_argument("--keep-animations", action="store_true",
                         help="Preserve original slide transitions and entrance animations (stripped by default for academic decks)")
    args = parser.parse_args()
    try:
        if args.source.resolve() == args.out.resolve():
            raise TemplateError("Output must differ from source")
        if args.command == "inspect":
            result = inspect_deck(args.source)
            args.out.parent.mkdir(parents=True, exist_ok=True)
            args.out.write_text(json.dumps(result, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")
            print(json.dumps({"inventory": str(args.out.resolve()), "slides": result["slide_count"]}, ensure_ascii=False))
        else:
            if args.plan.resolve() == args.out.resolve():
                raise TemplateError("Output must differ from composition plan")
            check_approvals(args.stage, args.project)
            plan = json.loads(args.plan.read_text(encoding="utf-8"))
            composer = Composer(args.source)
            report = composer.compose(plan, args.plan.resolve().parent, keep_animations=args.keep_animations)
            composer.save(args.out, report["slide_count"], args.overwrite)
            report["output"] = str(args.out.resolve())
            report["source_sha256"] = hashlib.sha256(args.source.read_bytes()).hexdigest()
            report["output_sha256"] = hashlib.sha256(args.out.read_bytes()).hexdigest()
            report_path = args.out.with_suffix(".report.json")
            report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")
            print(json.dumps({"output": report["output"], "slides": report["slide_count"],
                              "report": str(report_path), "warnings": len(report["warnings"]), "reopened": True}, ensure_ascii=False))
        return 0
    except (TemplateError, OSError, ValueError, KeyError, TypeError, BadZipFile, ET.XMLSyntaxError) as exc:
        print(f"Template operation failed: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
