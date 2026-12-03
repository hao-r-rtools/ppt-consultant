"""Estimate common visual issues in PowerPoint slides."""

from itertools import combinations, groupby
from math import ceil
from operator import itemgetter

from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.shapes.picture import Picture


_EMU_PER_INCH = 914_400
_POINTS_PER_INCH = 72.0
_MIN_SHAPE_EMU = 0.25 * _EMU_PER_INCH
_MIN_OVERLAP_EMU = 0.15 * _EMU_PER_INCH
_DECORATIVE_NAME_PARTS = ("focus", "highlight", "accent", "rule", "leader", "bg", "background")
_PICTURE_TYPES = (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.LINKED_PICTURE)


def _margin_in(frame, side, xml_attribute):
    # PowerPoint's XML defaults otherwise mask absent insets in python-pptx.
    text_body = getattr(frame, "_txBody", None)
    if text_body is not None and text_body.bodyPr.get(xml_attribute) is None:
        return 0.06
    margin = getattr(frame, f"margin_{side}", None)
    return 0.06 if margin is None else margin / _EMU_PER_INCH


def check_text_overflow(slide, slide_index, unchanged_ids) -> list[str]:
    """Estimate wrapped text height in changed top-level shapes."""
    warnings = []
    for shape in slide.shapes:
        if shape.shape_id in unchanged_ids or not shape.has_text_frame:
            continue
        if min(shape.width, shape.height) < _MIN_SHAPE_EMU:
            continue

        frame = shape.text_frame
        paragraphs = frame.paragraphs
        if not any(paragraph.text for paragraph in paragraphs):
            continue
        box_w = shape.width / _EMU_PER_INCH
        box_w -= _margin_in(frame, "left", "lIns") + _margin_in(frame, "right", "rIns")
        shape_h = shape.height / _EMU_PER_INCH
        box_h = shape_h - (_margin_in(frame, "top", "tIns") + _margin_in(frame, "bottom", "bIns"))
        width_pt = box_w * _POINTS_PER_INCH
        near_top = shape.top / _EMU_PER_INCH < 1.0
        default_font_pt = 24.0 if shape.is_placeholder or (near_top and shape_h < 0.9) else 16.0

        est_h = 0.0
        for paragraph in paragraphs:
            runs = paragraph.runs
            run_sizes = [run.font.size.pt for run in runs if run.font.size is not None]
            font_pt = max(run_sizes) if run_sizes else default_font_pt
            spacing = paragraph.line_spacing
            line_spacing = spacing if isinstance(spacing, float) else 1.18

            line_count = 0
            for line in paragraph.text.replace("\v", "\n").split("\n"):
                if width_pt <= 0:
                    line_count += max(1, len(line))
                    continue
                ascii_count = sum(char.isascii() for char in line)
                width = (0.55 * ascii_count + len(line) - ascii_count) * font_pt
                line_count += max(1, ceil(width / width_pt))
            est_h += line_count * font_pt * line_spacing / _POINTS_PER_INCH

        height_ratio, min_excess = (1.08, 0.08) if near_top and box_h < 0.7 else (1.18, 0.15)
        if est_h > box_h * height_ratio and est_h - box_h > min_excess:
            warnings.append(
                f"Slide {slide_index}: text likely overflows box height "
                f"({shape.name}; est {est_h:.2f}in > box {box_h:.2f}in); "
                "tighten copy or enlarge box"
            )
    return warnings


def check_content_overlaps(slide, slide_index, slide_w, slide_h, unchanged_ids) -> list[str]:
    """Check content intersections using slide dimensions in EMU."""
    content = []
    canvas_area = slide_w * slide_h
    for shape in slide.shapes:
        if shape.shape_id in unchanged_ids or min(shape.width, shape.height) < _MIN_SHAPE_EMU:
            continue
        area = shape.width * shape.height
        if area >= 0.80 * canvas_area:
            continue
        if any(part in shape.name.lower() for part in _DECORATIVE_NAME_PARTS):
            continue
        if (
            shape.has_text_frame
            or shape.has_table
            or shape.shape_type in _PICTURE_TYPES
            or isinstance(shape, Picture)
        ):
            content.append((shape, area))

    warnings = []
    for (a, area_a), (b, area_b) in combinations(content, 2):
        overlap_w = min(a.left + a.width, b.left + b.width) - max(a.left, b.left)
        overlap_h = min(a.top + a.height, b.top + b.height) - max(a.top, b.top)
        if overlap_w <= _MIN_OVERLAP_EMU or overlap_h <= _MIN_OVERLAP_EMU:
            continue
        if overlap_w * overlap_h > 0.15 * min(area_a, area_b):
            warnings.append(
                f"Slide {slide_index}: content overlap detected between "
                f"{a.name} and {b.name}; inspect visual rendering"
            )
    return warnings


def classify_and_check_rhythm(slides_meta) -> list[str]:
    """Warn about runs of repeated layouts among slides with signatures."""
    warnings = []
    content_slides = (meta for meta in slides_meta if meta[1] is not None)
    for signature, group in groupby(content_slides, key=itemgetter(1)):
        pages = [page_num for page_num, _ in group]
        if len(pages) >= 3:
            warnings.append(
                f"Visual rhythm: slides {pages[0]}-{pages[-1]} repeat the same layout "
                f"({signature}); vary slide composition to reduce audience fatigue"
            )
    return warnings
