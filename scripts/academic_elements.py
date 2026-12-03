"""Native, editable academic components for template slide composition."""

from itertools import product
from math import dist, isfinite

from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Inches, Pt


def _box(values, field, error_cls):
    message = f"{field} must contain four finite numbers with positive width and height"
    if not isinstance(values, (tuple, list)) or len(values) != 4:
        raise error_cls(message)
    try:
        x, y, w, h = map(float, values)
    except (TypeError, ValueError, OverflowError) as exc:
        raise error_cls(message) from exc
    if not all(map(isfinite, (x, y, w, h))) or w <= 0 or h <= 0:
        raise error_cls(message)
    return x, y, w, h


def _add_rule(shapes, start, end, color, width_pt, name):
    rule = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(Inches, (*start, *end)))
    rule.name = name
    rule.line.color.rgb = color
    rule.line.width = Pt(width_pt)
    rule.line.dash_style = MSO_LINE_DASH_STYLE.SOLID
    rule.shadow.inherit = False
    return rule


def _add_solid_shape(shapes, shape_type, box, color, name):
    shape = shapes.add_shape(shape_type, *map(Inches, box))
    shape.name = name
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def add_stat_callout(slide, el, *, default_ea, default_latin, palette, hex_rgb_fn,
                     write_text_fn, error_cls):
    """Add an effect-size textbox and a single accent rule."""
    x, y, w, h = _box(tuple(el.get(key) for key in ("x", "y", "w", "h")),
                      "stat_callout x, y, w, h", error_cls)
    value, label = el.get("value"), el.get("label")
    if value is None or not str(value).strip() or not isinstance(label, str) or not label.strip():
        raise error_cls("stat_callout requires a value and a non-empty label")
    position = el.get("rule_position", "bottom")
    if position not in ("top", "bottom", "left"):
        raise error_cls("stat_callout rule_position must be 'top', 'bottom', or 'left'")

    color = el.get("color", "theme:accent1")
    name = el.get("name") or "Stat callout"
    runs = [
        {"text": str(value), "bold": True, "color": color, "size_pt": el.get("value_size", 32)},
        {"text": f"\n{label}", "color": el.get("label_color", "4B5563"),
         "size_pt": el.get("label_size", 13)},
    ]
    if el.get("sublabel"):
        runs.append({"text": f"\n{el['sublabel']}", "color": el.get("sublabel_color", "6B7280"),
                     "size_pt": el.get("sublabel_size", 11)})
    textbox = slide.shapes.add_textbox(*map(Inches, (x, y, w, h)))
    textbox.name = name
    write_text_fn(
        textbox.text_frame,
        {"runs": runs, "vertical_align": "middle", "margin_x": 0,
         "margin_y": min(0.07, h / 10), "line_spacing": 1.0, "space_after": 2},
        default_ea=default_ea, default_latin=default_latin, palette=palette,
    )
    if position == "left":
        textbox.text_frame.margin_left = Inches(min(0.12, w / 5))
        start, end = (x, y), (x, y + h)
    else:
        rule_y = y if position == "top" else y + h
        start, end = (x, rule_y), (x + w, rule_y)
    _add_rule(slide.shapes, start, end, hex_rgb_fn(color, palette=palette), 2, f"{name} rule")
    return textbox


def add_flow_steps(slide, el, *, default_ea, default_latin, palette, hex_rgb_fn,
                   write_text_fn, error_cls):
    """Add equally sized step cards and center an arrow in each gap."""
    x, y, w, h = _box(tuple(el.get(key) for key in ("x", "y", "w", "h")),
                      "flow_steps x, y, w, h", error_cls)
    direction = el.get("direction", "horizontal")
    if direction not in ("horizontal", "vertical"):
        raise error_cls("flow_steps direction must be 'horizontal' or 'vertical'")
    steps = el.get("steps")
    if not isinstance(steps, list) or not steps or any(
        not isinstance(step, dict) or not isinstance(step.get("title"), str) or not step["title"].strip()
        for step in steps
    ):
        raise error_cls("flow_steps requires a non-empty steps list with a title for each step")
    gap = float(el.get("gap", 0.36))
    gaps = len(steps) - 1
    if not isfinite(gap) or gap < 0 or (gaps and gap == 0):
        raise error_cls("flow_steps gap must be finite and positive between steps")

    horizontal = direction == "horizontal"
    length = ((w if horizontal else h) - gaps * gap) / len(steps)
    card_w, card_h = (length, h) if horizontal else (w, length)
    strip_height = 0.05
    if card_w <= 0 or card_h <= strip_height:
        raise error_cls("flow_steps bounds and gap leave too little space for the step cards")

    fill = hex_rgb_fn(el.get("fill", "theme:accent1_tint"), palette=palette)
    border = hex_rgb_fn(el.get("border_color", "theme:accent1_soft"), palette=palette)
    arrow_color = hex_rgb_fn(el.get("arrow_color", "theme:accent1"), palette=palette)
    title_size = el.get("title_size", 14)
    body_size = el.get("body_size", 12)
    name = el.get("name") or "Flow steps"
    corner_radius = 0.04
    strip_inset = min(card_w, card_h) * corner_radius
    arrow_length = min(0.22, gap * 0.64)
    arrow_cross = min(0.13, (card_h if horizontal else card_w) * 0.4)
    arrow_w, arrow_h = (arrow_length, arrow_cross) if horizontal else (arrow_cross, arrow_length)
    arrow_type = MSO_SHAPE.RIGHT_ARROW if horizontal else MSO_SHAPE.DOWN_ARROW

    cards = []
    for index, step in enumerate(steps):
        offset = index * (length + gap)
        card_x, card_y = (x + offset, y) if horizontal else (x, y + offset)
        step_name = f"{name} {index + 1}"
        accent = step.get("accent") or "theme:accent1"
        accent_rgb = hex_rgb_fn(accent, palette=palette)
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                      *map(Inches, (card_x, card_y, card_w, card_h)))
        card.name = step_name
        card.adjustments[0] = corner_radius
        card.fill.solid()
        card.fill.fore_color.rgb = fill
        card.line.color.rgb = border
        card.line.width = Pt(0.75)
        card.shadow.inherit = False

        runs = []
        badge = step.get("badge")
        if badge is not None and str(badge).strip():
            badge_separator = "\n" if horizontal else "\u2002"
            badge_size = max(10.5, float(body_size if body_size is not None else 12) - 1)
            runs.append({"text": f"{badge}{badge_separator}", "color": accent, "bold": True,
                         "size_pt": badge_size})
        runs.append({"text": step["title"], "size_pt": title_size, "color": "1F2937", "bold": True})
        if step.get("body"):
            runs.append({"text": f"\n{step['body']}", "color": "4B5563"})
        margin_y = min(0.08, (card_h - strip_height) / 6)
        write_text_fn(
            card.text_frame,
            {"runs": runs, "font_size": body_size, "vertical_align": "top" if horizontal else "middle",
             "margin_x": min(0.14, card_w / 6), "margin_y": margin_y,
             "line_spacing": 1.18 if horizontal else 1.06, "space_after": 5 if horizontal else 3},
            default_ea=default_ea, default_latin=default_latin, palette=palette,
        )
        card.text_frame.margin_top = Inches(strip_height + (0.16 if horizontal else margin_y))
        cards.append(card)
        _add_solid_shape(slide.shapes, MSO_SHAPE.RECTANGLE,
                         (card_x + strip_inset, card_y, card_w - 2 * strip_inset, strip_height),
                         accent_rgb, f"{step_name} accent")
        if index < gaps:
            center_x = card_x + card_w + gap / 2 if horizontal else card_x + card_w / 2
            center_y = card_y + card_h / 2 if horizontal else card_y + card_h + gap / 2
            _add_solid_shape(slide.shapes, arrow_type,
                             (center_x - arrow_w / 2, center_y - arrow_h / 2, arrow_w, arrow_h),
                             arrow_color, f"{step_name} arrow")
    return cards


def _edge_midpoints(box):
    x, y, w, h = box
    return ((x + w / 2, y), (x + w, y + h / 2), (x + w / 2, y + h), (x, y + h / 2))


def add_callout_annotation(slide, el, *, default_ea, default_latin, palette, hex_rgb_fn,
                           write_text_fn, error_cls):
    """Link a transparent focus outline to a separate editable label box."""
    focus_box = _box(el.get("focus_box"), "callout_annotation focus_box", error_cls)
    label_box = _box(el.get("label_box"), "callout_annotation label_box", error_cls)
    dash = el.get("dash", "dash")
    if dash not in ("solid", "dash"):
        raise error_cls("callout_annotation dash must be 'solid' or 'dash'")
    if "runs" in el:
        runs = el["runs"]
        if not isinstance(runs, list) or not runs or any(
            not isinstance(run, dict) or not isinstance(run.get("text"), str) for run in runs
        ):
            raise error_cls("callout_annotation runs must be a non-empty list of text runs")
    elif not isinstance(el.get("text"), str):
        raise error_cls("callout_annotation requires 'text' or 'runs'")

    strip_width = 0.04
    lx, ly, lw, lh = label_box
    if lw <= strip_width:
        raise error_cls("callout_annotation label_box must be wider than its 0.04-inch accent strip")
    name = el.get("name") or "Callout annotation"
    accent = hex_rgb_fn(el.get("accent", "theme:accent1"), palette=palette)
    focus = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *map(Inches, focus_box))
    focus.name = f"{name} focus"
    focus.fill.background()
    focus.line.color.rgb = accent
    focus.line.width = Pt(1.5)
    focus.line.dash_style = MSO_LINE_DASH_STYLE.DASH if dash == "dash" else MSO_LINE_DASH_STYLE.SOLID
    focus.shadow.inherit = False

    start, end = min(product(_edge_midpoints(focus_box), _edge_midpoints(label_box)),
                     key=lambda pair: dist(*pair))
    _add_rule(slide.shapes, start, end, accent, 1.25, f"{name} leader")

    label = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *map(Inches, label_box))
    label.name = name
    label.fill.solid()
    label.fill.fore_color.rgb = hex_rgb_fn(el.get("fill", "FFFFFF"), palette=palette)
    label.line.color.rgb = accent
    label.line.width = Pt(0.75)
    label.shadow.inherit = False
    margin_x = min(0.08, (lw - strip_width) / 5)
    write_text_fn(
        label.text_frame,
        {"text": el.get("text", ""), "runs": el.get("runs"),
         "font_size": el.get("font_size", 12), "color": el.get("text_color", "1F2937"),
         "vertical_align": "middle", "margin_x": margin_x, "margin_y": min(0.04, lh / 6),
         "line_spacing": 1.1, "space_after": 0},
        default_ea=default_ea, default_latin=default_latin, palette=palette,
    )
    label.text_frame.margin_left = Inches(margin_x + strip_width)
    _add_solid_shape(slide.shapes, MSO_SHAPE.RECTANGLE, (lx, ly, strip_width, lh),
                     accent, f"{name} accent")
    return label
