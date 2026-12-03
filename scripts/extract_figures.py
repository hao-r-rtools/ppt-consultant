#!/usr/bin/env python3
"""Render PDF pages and extract figures using normalized page coordinates."""

import argparse
import json
import math
import sys
from pathlib import Path

import pymupdf as fitz
from PIL import Image, ImageChops, ImageColor, ImageDraw, ImageOps


def parse_bbox(value):
    message = "expected x0,y0,x1,y1 with 0 <= x0 < x1 <= 1 and 0 <= y0 < y1 <= 1"
    try:
        x0, y0, x1, y1 = map(float, value.split(","))
    except ValueError as error:
        raise argparse.ArgumentTypeError(message) from error
    if not (0 <= x0 < x1 <= 1 and 0 <= y0 < y1 <= 1):
        raise argparse.ArgumentTypeError(message)
    return x0, y0, x1, y1


def page_rect(page, bbox):
    x0, y0, x1, y1 = bbox
    bounds = page.rect
    return fitz.Rect(
        bounds.x0 + x0 * bounds.width,
        bounds.y0 + y0 * bounds.height,
        bounds.x0 + x1 * bounds.width,
        bounds.y0 + y1 * bounds.height,
    )


def render(page, dpi, clip=None):
    scale = dpi / 72
    pixmap = page.get_pixmap(
        matrix=fitz.Matrix(scale, scale), clip=clip, colorspace=fitz.csRGB, alpha=False
    )
    return Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)


def draw_grid(image):
    draw = ImageDraw.Draw(image, "RGBA")
    for tenth in range(1, 10):
        x = round((image.width - 1) * tenth / 10)
        y = round((image.height - 1) * tenth / 10)
        draw.line((x, 0, x, image.height - 1), fill=(160, 160, 160, 110))
        draw.line((0, y, image.width - 1, y), fill=(160, 160, 160, 110))
    for tenth in range(1, 10):
        x = round((image.width - 1) * tenth / 10)
        y = round((image.height - 1) * tenth / 10)
        label = f"0.{tenth}"
        draw.text((x + 2, 2), label, fill=(80, 80, 80), stroke_width=1, stroke_fill="white")
        draw.text((2, y + 2), label, fill=(80, 80, 80), stroke_width=1, stroke_fill="white")


def trim_white(image, pad=0):
    red, green, blue = image.split()
    darkest_channel = ImageChops.darker(ImageChops.darker(red, green), blue)
    content = darkest_channel.point([255] * 248 + [0] * 8).getbbox()
    # Keep a valid image when the entire crop is near-white.
    trimmed = image.crop(content) if content else Image.new("RGB", (1, 1), "white")
    return ImageOps.expand(trimmed, border=pad, fill="white") if pad else trimmed


def write_png(image, out, dpi):
    out.parent.mkdir(parents=True, exist_ok=True)
    image.save(out, format="PNG", dpi=(dpi, dpi))


def image_result(image, out, dpi):
    write_png(image, out, dpi)
    return {
        "width": image.width,
        "height": image.height,
        "aspect_ratio": image.width / image.height,
        "dpi": dpi,
        "out": str(out),
    }


def render_page(page, args):
    image = render(page, args.dpi)
    if args.grid:
        draw_grid(image)
    return image_result(image, args.out, args.dpi)


def crop(page, args):
    image = render(page, args.dpi, page_rect(page, args.bbox))
    if not args.no_trim:
        image = trim_white(image, args.pad)
    return image_result(image, args.out, args.dpi)


def spotlight(page, args):
    x0, y0, x1, y1 = args.figure_bbox
    fx0, fy0, fx1, fy1 = args.focus_bbox
    if not (x0 <= fx0 < fx1 <= x1 and y0 <= fy0 < fy1 <= y1):
        raise ValueError("--focus-bbox must be inside --figure-bbox")
    if not 0 <= args.dim_alpha <= 255:
        raise ValueError("--dim-alpha must be between 0 and 255")
    if args.out_focus.resolve() == args.out_locator.resolve():
        raise ValueError("--out-focus and --out-locator must be different files")
    accent = ImageColor.getcolor(args.accent, "RGB")

    focus = trim_white(render(page, args.dpi, page_rect(page, args.focus_bbox)), pad=12)
    figure = page_rect(page, args.figure_bbox)
    locator_dpi = min(args.dpi, 640 * 72 / max(figure.width, figure.height))
    locator = render(page, locator_dpi, figure)
    left = min(locator.width - 1, math.floor(locator.width * (fx0 - x0) / (x1 - x0)))
    top = min(locator.height - 1, math.floor(locator.height * (fy0 - y0) / (y1 - y0)))
    right = min(locator.width, math.ceil(locator.width * (fx1 - x0) / (x1 - x0)))
    bottom = min(locator.height, math.ceil(locator.height * (fy1 - y0) / (y1 - y0)))

    veil = Image.new("RGB", locator.size, (248, 248, 248))
    marked = Image.blend(locator, veil, args.dim_alpha / 255)
    marked.paste(locator.crop((left, top, right, bottom)), (left, top))
    ImageDraw.Draw(marked).rectangle(
        (left, top, right - 1, bottom - 1), outline=accent, width=3
    )

    write_png(focus, args.out_focus, args.dpi)
    write_png(marked, args.out_locator, locator_dpi)
    return {
        "out_focus": str(args.out_focus),
        "focus_width": focus.width,
        "focus_height": focus.height,
        "focus_aspect_ratio": round(focus.width / focus.height, 4),
        "out_locator": str(args.out_locator),
        "locator_width": marked.width,
        "locator_height": marked.height,
        "locator_aspect_ratio": round(marked.width / marked.height, 4),
    }


def masthead(page, args):
    if not 0 < args.height_ratio <= 1:
        raise ValueError("--height-ratio must be greater than 0 and at most 1")
    clip = page_rect(page, (0, 0, 1, args.height_ratio))
    image = trim_white(render(page, args.dpi, clip), args.pad)
    return image_result(image, args.out, args.dpi)


class JsonArgumentParser(argparse.ArgumentParser):
    def error(self, message):
        print(json.dumps({"error": message}, ensure_ascii=False))
        raise SystemExit(2)


def build_parser():
    parser = JsonArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)

    render_parser = commands.add_parser("render-page", help="Render a full page")
    render_parser.add_argument("--grid", action="store_true")

    crop_parser = commands.add_parser("crop", help="Crop a normalized page rectangle")
    crop_parser.add_argument("--bbox", type=parse_bbox, required=True)
    crop_parser.add_argument("--no-trim", action="store_true")
    crop_parser.add_argument("--pad", type=int, default=12)

    spotlight_parser = commands.add_parser("spotlight", help="Extract and locate a panel")
    spotlight_parser.add_argument("--figure-bbox", type=parse_bbox, required=True)
    spotlight_parser.add_argument("--focus-bbox", type=parse_bbox, required=True)
    spotlight_parser.add_argument("--out-focus", type=Path, required=True)
    spotlight_parser.add_argument("--out-locator", type=Path, required=True)
    spotlight_parser.add_argument("--accent", default="#1B4F9C")
    spotlight_parser.add_argument("--dim-alpha", type=int, default=115)

    masthead_parser = commands.add_parser("masthead", help="Extract the top of a page")
    masthead_parser.add_argument("--height-ratio", type=float, default=0.34)
    masthead_parser.add_argument("--pad", type=int, default=12)

    for command, handler, dpi in (
        (render_parser, render_page, 180),
        (crop_parser, crop, 350),
        (spotlight_parser, spotlight, 350),
        (masthead_parser, masthead, 300),
    ):
        command.add_argument("pdf", type=Path)
        if handler is masthead:
            command.add_argument("--page", type=int, default=1)
        else:
            command.add_argument("--page", type=int, required=True)
        if handler is not spotlight:
            command.add_argument("--out", type=Path, required=True)
        command.add_argument("--dpi", type=int, default=dpi)
        command.set_defaults(handler=handler)
    return parser


def main():
    parser = build_parser()
    args = parser.parse_args()
    if args.dpi <= 0:
        parser.error("--dpi must be positive")
    if getattr(args, "pad", 0) < 0:
        parser.error("--pad must be nonnegative")

    try:
        with fitz.open(str(args.pdf)) as document:
            if not 1 <= args.page <= document.page_count:
                raise ValueError(f"--page {args.page} is outside 1..{document.page_count}")
            result = args.handler(document[args.page - 1], args)
    except (OSError, RuntimeError, ValueError) as error:
        parser.error(str(error))
    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
