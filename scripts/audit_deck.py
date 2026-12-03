#!/usr/bin/env python3
"""Inspect actual PPTX objects, academic presentation quality cues, and package links.

Never claims a visual review; automates structural and presentation-hygiene checks.
"""
from __future__ import annotations
import argparse
import hashlib
import json
import posixpath
import re
from pathlib import Path
from zipfile import ZipFile, BadZipFile
from xml.etree import ElementTree as ET
from pptx import Presentation

from visual_hygiene import check_content_overlaps, check_text_overflow, classify_and_check_rhythm

NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "r": "http://schemas.openxmlformats.org/package/2006/relationships"}

PLACEHOLDER_PATTERNS = [
    re.compile(r"点击输入|单击此处|在此输入|请输入标题|请在此处|输入副标题|添加标题|添加文本"),
    re.compile(r"lorem\s+ipsum", re.IGNORECASE),
    re.compile(r"某某大学|XX大学|20XX|汇报人[：:]\s*(XXX|某某|姓名)", re.IGNORECASE),
]

NOTES_FORBIDDEN_PATTERNS = [
    ("URL", re.compile(r"https?://\S+", re.IGNORECASE)),
    ("DOI", re.compile(r"\bdoi\s*[:/]", re.IGNORECASE)),
    ("CC_license", re.compile(r"\bCC\s*BY\b", re.IGNORECASE)),
    ("production_meta", re.compile(r"预计用时|待确认|模板编号|制作说明")),
]

CLOSING_RE = re.compile(r"谢谢|感谢|致谢|thank\s*you|thanks|q\s*&\s*a|提问|交流", re.IGNORECASE)
CONCLUSION_RE = re.compile(r"结论|作者结论|研究结论|总结|小结|conclusion|take[- ]?home|summary", re.IGNORECASE)


def _iter_shapes_recursive(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == 6:  # GROUP
            yield from _iter_shapes_recursive(shape.shapes)


def _validate_source_pdf(pdf_path: Path, pptx_path: Path, errors: list[str]) -> dict:
    info = {"path": str(pdf_path), "valid": False, "same_directory": False}
    try:
        resolved_pdf = pdf_path.resolve(strict=True)
        info["path"] = str(resolved_pdf)
    except OSError:
        errors.append(f"Companion source PDF does not exist: {pdf_path}")
        return info
    if not resolved_pdf.is_file() or resolved_pdf.suffix.lower() != ".pdf":
        errors.append(f"Companion source PDF must be a .pdf file: {resolved_pdf}")
        return info
    data = resolved_pdf.read_bytes()
    if len(data) < 1024 or not data.startswith(b"%PDF-"):
        errors.append(f"Companion source PDF is empty or not a valid PDF header: {resolved_pdf}")
        return info
    same_dir = resolved_pdf.parent == pptx_path.resolve().parent
    info["same_directory"] = same_dir
    if not same_dir:
        errors.append(
            f"Companion source PDF must reside in the same directory as the final PPTX "
            f"({pptx_path.resolve().parent}), found in {resolved_pdf.parent}"
        )
    info["sha256"] = hashlib.sha256(data).hexdigest()
    info["bytes"] = len(data)
    info["valid"] = same_dir
    return info


def audit(path, template_report=None, mode="general", source_pdf=None):
    report = {"file": str(path.resolve()), "sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
              "mode": mode,
              "structure": "failed", "visual_review": "pending", "target_application": "not_tested",
              "errors": [], "warnings": [], "deck_fonts": [], "slides": []}
    errors, warnings = report["errors"], report["warnings"]
    try:
        baseline_slides = {}
        if template_report is not None:
            provenance = json.loads(Path(template_report).read_text(encoding="utf-8"))
            source = Path(provenance["source"])
            if provenance.get("output_sha256") != report["sha256"]:
                raise ValueError("Template report does not match this PPTX version")
            if hashlib.sha256(source.read_bytes()).hexdigest() != provenance.get("source_sha256"):
                raise ValueError("Template source changed since composition")
            baseline = Presentation(source)
            for row in provenance["slides"]:
                baseline_slides[row["page"]] = {
                    s.shape_id: (s.left, s.top, s.width, s.height, s.text if s.has_text_frame else None)
                    for s in baseline.slides[row["source_slide"]-1].shapes
                }
        with ZipFile(path) as z:
            bad = z.testzip()
            if bad:
                errors.append(f"ZIP CRC failure: {bad}")
            members = set(z.namelist())
            for name in members:
                if not name.endswith((".xml", ".rels")):
                    continue
                root = ET.fromstring(z.read(name))
                if not name.endswith(".rels"):
                    continue
                base = posixpath.dirname(posixpath.dirname(name))
                for rel in root:
                    if rel.attrib.get("TargetMode") == "External":
                        continue
                    target = rel.attrib.get("Target", "").split("#", 1)[0]
                    if not target:
                        continue
                    resolved = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(base, target))
                    if resolved not in members:
                        errors.append(f"Missing relationship target: {name} -> {target}")
            for name in sorted(members):
                if (
                    name.startswith("ppt/slideLayouts/slideLayout")
                    or name.startswith("ppt/slideMasters/slideMaster")
                ) and name.endswith(".xml"):
                    lm_root = ET.fromstring(z.read(name))
                    if any(node.tag.rsplit("}", 1)[-1] == "transition" for node in lm_root.iter()):
                        warnings.append(
                            f"Inherited slide transition detected in {name}; strip layout/master transitions so WPS/PowerPoint stays animation-free"
                        )
                    if any(node.tag.rsplit("}", 1)[-1] == "timing" for node in lm_root.iter()):
                        warnings.append(
                            f"Inherited animation timing detected in {name}; strip layout/master animations for academic presentations"
                        )
            for name in sorted(members):
                if name.startswith("ppt/charts/chart") and name.endswith(".xml"):
                    relname = posixpath.join(posixpath.dirname(name), "_rels", posixpath.basename(name)+".rels")
                    if relname not in members:
                        errors.append(f"Chart lacks data relationships: {name}")
                    else:
                        links = ET.fromstring(z.read(relname))
                        if not any(r.attrib.get("Type", "").endswith("/package") and r.attrib.get("Target", "").endswith(".xlsx") for r in links):
                            errors.append(f"Chart lacks editable XLSX data: {name}")
        prs = Presentation(path)
        width, height = prs.slide_width, prs.slide_height
        total_slides = len(prs.slides)
        if not total_slides:
            errors.append("Presentation has no slides")

        all_deck_fonts = set()
        slide_texts = []
        rhythm_meta = []

        for index, slide in enumerate(prs.slides, 1):
            xml = slide._element
            notes_text = ""
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                notes_text = (slide.notes_slide.notes_text_frame.text or "").strip()

            has_transition = any(node.tag.rsplit("}", 1)[-1] == "transition" for node in xml.iter())
            has_timing = any(node.tag.rsplit("}", 1)[-1] == "timing" for node in xml.iter())
            record = {"page": index, "text_objects": 0, "pictures": 0, "charts": 0, "tables": 0,
                      "shapes_and_connectors": 0, "notes": bool(notes_text), "notes_chars": len(notes_text),
                      "has_transition": has_transition, "has_animation": has_timing,
                      "fonts": [], "min_font_pt": None}
            if has_transition:
                warnings.append(
                    f"Slide {index}: slide flip/transition animation detected; academic decks should avoid page transitions"
                )
            if has_timing:
                warnings.append(
                    f"Slide {index}: object animation/timing detected; strip redundant animations for academic presentations"
                )
            fonts = set()
            explicit_sizes = []

            # Native count includes nested group members; bounds below are top-level
            # because child coordinates are relative to the group transform.
            record["text_objects"] = sum(
                any((t.text or "").strip() for t in body.findall(".//a:t", NS))
                for body in xml.findall(".//p:sp/p:txBody", NS)
            )
            record["pictures"] = len(xml.findall(".//p:pic", NS))
            record["charts"] = len(xml.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart"))
            record["tables"] = len(xml.findall(".//a:tbl", NS))
            record["shapes_and_connectors"] = len(xml.findall(".//p:sp", NS)) + len(xml.findall(".//p:cxnSp", NS))

            full_slide_text = "\n".join(
                "".join((t.text or "") for t in p.findall(".//a:t", NS))
                for p in xml.findall(".//a:p", NS)
            ).strip()
            slide_texts.append(full_slide_text)

            unchanged_geom_ids = set()
            unchanged_text_ids = set()
            content_pics = []
            for shape in slide.shapes:
                x, y, w, h = shape.left, shape.top, shape.width, shape.height
                base_entry = baseline_slides.get(index, {}).get(shape.shape_id)
                is_unchanged_template = base_entry is not None and base_entry[:4] == (x, y, w, h)
                cur_text = shape.text if shape.has_text_frame else None
                is_unchanged_text = is_unchanged_template and base_entry[4] == cur_text
                if is_unchanged_template:
                    unchanged_geom_ids.add(shape.shape_id)
                if is_unchanged_text:
                    unchanged_text_ids.add(shape.shape_id)
                if shape.shape_type == 13 and 0.04 <= (w * h) / max(1, width * height) < 0.80:
                    content_pics.append((x / width, y / height, w / width, h / height))
                if x < -1000 or y < -1000 or x+w > width+1000 or y+h > height+1000:
                    if is_unchanged_template:
                        warnings.append(f"Slide {index}: unchanged template bleed: {shape.name}; inspect actual rendering")
                    else:
                        errors.append(f"Slide {index}: object out of bounds: {shape.name}")
                if shape.shape_type == 13 and w*h/(width*height) >= .88:
                    native_chars = sum(len(t.text or "") for t in xml.findall(".//p:sp/p:txBody//a:t", NS))
                    if record["text_objects"] >= 2 and native_chars >= 30:
                        warnings.append(f"Slide {index}: large raster with live text; verify it is a background, not flattened content: {shape.name}")
                    else:
                        errors.append(f"Slide {index}: near-full-slide raster image: {shape.name}")

            warnings.extend(check_text_overflow(slide, index, unchanged_text_ids))
            warnings.extend(check_content_overlaps(slide, index, width, height, unchanged_geom_ids))

            # Classify content slide layout signature for anti-monotony visual rhythm check.
            sig = None
            if 1 < index < total_slides and not CLOSING_RE.search(full_slide_text) and len(full_slide_text) >= 25:
                if record["tables"] > 0:
                    sig = "table"
                elif record["charts"] > 0:
                    sig = "chart"
                elif len(content_pics) >= 2:
                    sig = "multi_figure"
                elif len(content_pics) == 1:
                    px, py, pw, ph = content_pics[0]
                    if pw < 0.72 and px < 0.35:
                        sig = "left_fig_right_text"
                    elif pw < 0.72 and px >= 0.35:
                        sig = "right_fig_left_text"
                    else:
                        sig = "top_fig_bottom_text"
                else:
                    sig = "text_only"
            record["layout_signature"] = sig
            rhythm_meta.append((index, sig))

            # Inspect pictures (including grouped) for aspect distortion and effective DPI.
            for shape in _iter_shapes_recursive(slide.shapes):
                if shape.shape_type != 13:
                    continue
                base_entry = baseline_slides.get(index, {}).get(shape.shape_id)
                is_unchanged = base_entry is not None and base_entry[:4] == (
                    shape.left, shape.top, shape.width, shape.height
                )
                disp_w = shape.width / 914400.0
                disp_h = shape.height / 914400.0
                if disp_w < 0.4 or disp_h < 0.4:
                    continue
                try:
                    px_w, px_h = shape.image.size
                except Exception:
                    continue
                if px_w < 60 or px_h < 60:
                    continue
                crop_l = max(0.0, float(getattr(shape, "crop_left", 0.0) or 0.0))
                crop_r = max(0.0, float(getattr(shape, "crop_right", 0.0) or 0.0))
                crop_t = max(0.0, float(getattr(shape, "crop_top", 0.0) or 0.0))
                crop_b = max(0.0, float(getattr(shape, "crop_bottom", 0.0) or 0.0))
                eff_px_w = px_w * max(0.01, 1.0 - crop_l - crop_r)
                eff_px_h = px_h * max(0.01, 1.0 - crop_t - crop_b)
                ratio_img = eff_px_w / eff_px_h
                ratio_disp = disp_w / disp_h
                distortion = max(ratio_img / ratio_disp, ratio_disp / ratio_img) - 1.0
                is_near_bg = (shape.width * shape.height) / (width * height) >= 0.85
                if distortion > 0.08 and not is_unchanged and not is_near_bg:
                    warnings.append(
                        f"Slide {index}: picture aspect ratio distorted by {distortion*100:.0f}% ({shape.name}); "
                        f"use fit='contain' or re-crop to preserve original proportions"
                    )
                eff_dpi = min(eff_px_w / disp_w, eff_px_h / disp_h)
                if eff_dpi < 120 and not is_unchanged and not is_near_bg:
                    warnings.append(
                        f"Slide {index}: low effective picture resolution (~{int(eff_dpi)} DPI) on {shape.name}; "
                        f"prefer high-res source figure (>=150 DPI)"
                    )

            for pr in xml.findall(".//a:rPr", NS):
                if "sz" in pr.attrib:
                    pt = int(pr.attrib["sz"]) / 100.0
                    explicit_sizes.append(pt)
                for tag in ("a:latin", "a:ea"):
                    f = pr.find(tag, NS)
                    if f is not None:
                        face = (f.attrib.get("typeface") or "").strip()
                        if face:
                            fonts.add(face)
                            if not face.startswith("+"):
                                all_deck_fonts.add(face)

            if explicit_sizes:
                min_pt = round(min(explicit_sizes), 1)
                record["min_font_pt"] = min_pt
                if min_pt < 10.0:
                    warnings.append(f"Slide {index}: text smaller than 10 pt (min {min_pt} pt)")
                elif min_pt < 14.0:
                    warnings.append(
                        f"Slide {index}: small explicit text detected (min {min_pt} pt < 14 pt); "
                        f"verify projection readability if used for body text"
                    )

            # Scan for residual template placeholders.
            for pat in PLACEHOLDER_PATTERNS:
                m = pat.search(full_slide_text)
                if m:
                    warnings.append(f"Slide {index}: possible residual template placeholder ({m.group(0)!r})")

            # Speaker notes completeness, readability & hygiene.
            if 1 < index < total_slides and not notes_text:
                warnings.append(f"Slide {index}: missing speaker notes")
            if len(notes_text) > 260:
                warnings.append(
                    f"Slide {index}: speaker notes are long ({len(notes_text)} chars > 260); "
                    f"condense into concise 3-line teleprompter cues (视线引导 / 核心读数 / 边界与转场)"
                )
            if notes_text:
                for label, pat in NOTES_FORBIDDEN_PATTERNS:
                    if pat.search(notes_text):
                        warnings.append(
                            f"Slide {index}: speaker notes contain forbidden metadata ({label}); "
                            f"keep notes as clean first-person spoken script"
                        )

            # Missing text may be legitimate for figure-only appendix pages, so warn.
            if record["text_objects"] == 0:
                warnings.append(f"Slide {index}: no native text objects; inspect editability")
            record["fonts"] = sorted(fonts)
            report["slides"].append(record)

        warnings.extend(classify_and_check_rhythm(rhythm_meta))
        # Flag inherited corner logo pictures or vector logo groups on slide layouts/masters.
        seen_inherited = set()
        for slide in prs.slides:
            for owner_label, container in (("slideLayout", slide.slide_layout), ("slideMaster", slide.slide_layout.slide_master)):
                for sh in container.shapes:
                    is_pic = sh.shape_type == 13
                    is_corner_logo_group = (
                        sh.shape_type == 6
                        and (sh.width / 914400.0) >= 0.8
                        and ((sh.top / 914400.0) < 1.2 or (sh.top / 914400.0) > 6.2)
                    )
                    if not (is_pic or is_corner_logo_group):
                        continue
                    area_ratio = (sh.width * sh.height) / max(1, width * height)
                    key = (owner_label, str(container.part.partname), sh.shape_id)
                    if area_ratio < 0.25 and key not in seen_inherited:
                        seen_inherited.add(key)
                        warnings.append(
                            f"Inherited logo/graphic on {owner_label} ({container.part.partname}, id={sh.shape_id}, {sh.name}); "
                            f"verify it is not an unrelated example university emblem"
                        )
        report["deck_fonts"] = sorted(all_deck_fonts)
        if len(all_deck_fonts) > 3:
            warnings.append(
                f"Deck mixes {len(all_deck_fonts)} explicit font families ({', '.join(sorted(all_deck_fonts))}); "
                f"recommend <= 2-3 consistent fonts (e.g., PingFang SC + Arial)"
            )

        if mode == "literature_sharing":
            if total_slides >= 3:
                last_is_closing = bool(CLOSING_RE.search(slide_texts[-1]))
                check_idx = -2 if last_is_closing else -1
                has_conclusion = bool(CONCLUSION_RE.search(slide_texts[check_idx]))
                report["author_conclusion_before_end"] = has_conclusion
                if not has_conclusion:
                    warnings.append(
                        "Literature sharing: no obvious author conclusion slide detected immediately before the closing/thank-you slide"
                    )
            if source_pdf is None:
                warnings.append(
                    "Literature sharing: pass --source-pdf <paper.pdf> to verify companion full-text PDF in the same directory"
                )

        if source_pdf is not None:
            report["source_pdf"] = _validate_source_pdf(Path(source_pdf), path, errors)

        report["structure"] = "passed" if not errors else "failed"
    except (BadZipFile, ET.ParseError, KeyError, ValueError, OSError) as exc:
        errors.append(f"Cannot parse PPTX: {exc}")
    report["warnings"] = sorted(set(warnings))
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--template-report", type=Path, help="Composition provenance: preserve unchanged template bleed as a visual-review warning")
    parser.add_argument("--mode", choices=("general", "literature_sharing"), default="general",
                        help="Presentation audit profile; literature_sharing checks author conclusion slide and companion PDF")
    parser.add_argument("--source-pdf", type=Path, help="Companion full-text paper PDF expected in the same directory as the PPTX")
    args = parser.parse_args()
    report = audit(args.pptx, args.template_report, mode=args.mode, source_pdf=args.source_pdf)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(report, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")
    summary = {"structure": report["structure"], "slides": len(report["slides"]),
               "errors": report["errors"], "warnings_count": len(report["warnings"]),
               "visual_review": report["visual_review"]}
    if "author_conclusion_before_end" in report:
        summary["author_conclusion_before_end"] = report["author_conclusion_before_end"]
    if "source_pdf" in report:
        summary["source_pdf_valid"] = report["source_pdf"]["valid"]
    print(json.dumps(summary, ensure_ascii=False))
    raise SystemExit(0 if report["structure"] == "passed" else 1)


if __name__ == "__main__":
    main()
