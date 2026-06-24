#!/usr/bin/env python
from __future__ import annotations

import argparse
import json
from datetime import datetime, timezone
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt


def parse_color(value: str | None, fallback: str = "FFFFFF") -> RGBColor:
    raw = (value or fallback).strip().lstrip("#")
    if len(raw) != 6:
        raw = fallback
    return RGBColor(int(raw[0:2], 16), int(raw[2:4], 16), int(raw[4:6], 16))


def fit_cover(slide_w: float, slide_h: float, img_w: int, img_h: int) -> tuple[float, float, float, float]:
    slide_ratio = slide_w / slide_h
    img_ratio = img_w / img_h
    if img_ratio > slide_ratio:
        h = slide_h
        w = h * img_ratio
        return (slide_w - w) / 2, 0, w, h
    w = slide_w
    h = w / img_ratio
    return 0, (slide_h - h) / 2, w, h


def resolve_path(raw: str | None, layout_path: Path | None) -> Path | None:
    if not raw:
        return None
    p = Path(raw)
    if p.is_absolute():
        return p
    return (layout_path.parent if layout_path else Path.cwd()) / p


def to_inches(el: dict, units: str, img_w: int, img_h: int, slide_w: float, slide_h: float) -> dict:
    if units == "in":
        return {**el, "x": float(el.get("x", 0)), "y": float(el.get("y", 0)), "w": float(el.get("w", 0)), "h": float(el.get("h", 0))}
    sx = slide_w / img_w
    sy = slide_h / img_h
    return {
        **el,
        "x": float(el.get("x", 0)) * sx,
        "y": float(el.get("y", 0)) * sy,
        "w": float(el.get("w", 0)) * sx,
        "h": float(el.get("h", 0)) * sy,
    }


def add_text(slide, el: dict, counts: dict) -> None:
    box = slide.shapes.add_textbox(Inches(el["x"]), Inches(el["y"]), Inches(max(el["w"], 0.01)), Inches(max(el["h"], 0.01)))
    tf = box.text_frame
    tf.clear()
    tf.margin_left = Pt(float(el.get("margin", 0)) * 72 if float(el.get("margin", 0)) < 1 else float(el.get("margin", 0)))
    tf.margin_right = tf.margin_left
    tf.margin_top = Pt(0)
    tf.margin_bottom = Pt(0)
    valign = str(el.get("valign", "top")).lower()
    tf.vertical_anchor = {"mid": MSO_ANCHOR.MIDDLE, "center": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}.get(valign, MSO_ANCHOR.TOP)
    for i, line in enumerate(str(el.get("text", "")).split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = {
            "center": PP_ALIGN.CENTER,
            "right": PP_ALIGN.RIGHT,
        }.get(str(el.get("align", "left")).lower(), PP_ALIGN.LEFT)
        for run in p.runs:
            run.font.name = el.get("fontFace", "Microsoft YaHei")
            run.font.size = Pt(float(el.get("fontSize", 14)))
            run.font.bold = bool(el.get("bold", False))
            run.font.italic = bool(el.get("italic", False))
            run.font.color.rgb = parse_color(el.get("color"), "000000")
    counts["text"] += 1


def add_shape(slide, el: dict, counts: dict) -> None:
    kind = str(el.get("type", "rect")).lower()
    shape_type = {
        "rect": MSO_SHAPE.RECTANGLE,
        "roundrect": MSO_SHAPE.ROUNDED_RECTANGLE,
        "ellipse": MSO_SHAPE.OVAL,
    }.get(kind, MSO_SHAPE.RECTANGLE)
    shape = slide.shapes.add_shape(shape_type, Inches(el["x"]), Inches(el["y"]), Inches(max(el["w"], 0.01)), Inches(max(el["h"], 0.01)))
    shape.fill.solid()
    shape.fill.fore_color.rgb = parse_color(el.get("fill"), "FFFFFF")
    if el.get("line") is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = parse_color(el.get("line") or el.get("fill"), "FFFFFF")
        shape.line.width = Pt(float(el.get("lineWidth", 1)))
    counts["shapes"] += 1


def add_line(slide, el: dict, counts: dict) -> None:
    line = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(el["x"]),
        Inches(el["y"]),
        Inches(el["x"] + el["w"]),
        Inches(el["y"] + el["h"]),
    )
    line.line.color.rgb = parse_color(el.get("line"), "000000")
    line.line.width = Pt(float(el.get("lineWidth", 1)))
    counts["shapes"] += 1


def add_image(slide, el: dict, layout_path: Path | None, counts: dict, warnings: list[str]) -> None:
    img_path = resolve_path(el.get("path"), layout_path)
    if not img_path or not img_path.exists():
        warnings.append(f"Image element skipped because path does not exist: {el.get('path')}")
        return
    slide.shapes.add_picture(str(img_path), Inches(el["x"]), Inches(el["y"]), Inches(max(el["w"], 0.01)), Inches(max(el["h"], 0.01)))
    counts["images"] += 1


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert one slide image plus layout JSON into one editable PPTX.")
    parser.add_argument("input")
    parser.add_argument("--layout")
    parser.add_argument("--output")
    parser.add_argument("--report")
    parser.add_argument("--aspect", default="auto")
    parser.add_argument("--include-reference-image", action="store_true")
    parser.add_argument("--no-reference-image", action="store_true")
    args = parser.parse_args()

    input_path = Path(args.input).resolve()
    layout_path = Path(args.layout).resolve() if args.layout else None
    output_path = Path(args.output).resolve() if args.output else input_path.with_suffix(".editable.pptx")
    report_path = Path(args.report).resolve() if args.report else output_path.with_name("editability_report.json")

    source = Image.open(input_path)
    img_w, img_h = source.size
    layout = json.loads(layout_path.read_text(encoding="utf-8")) if layout_path else None

    slide_cfg = (layout or {}).get("slide", {})
    slide_w = float(slide_cfg.get("width", 13.333))
    slide_h = float(slide_cfg.get("height", 7.5))
    include_reference = args.include_reference_image or (not layout and not args.no_reference_image)

    prs = Presentation()
    prs.slide_width = Inches(slide_w)
    prs.slide_height = Inches(slide_h)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = parse_color(slide_cfg.get("background"), "FFFFFF")

    counts = {"text": 0, "shapes": 0, "images": 0, "referenceImages": 0}
    warnings: list[str] = []

    if include_reference:
        x, y, w, h = fit_cover(slide_w, slide_h, img_w, img_h)
        slide.shapes.add_picture(str(input_path), Inches(x), Inches(y), Inches(w), Inches(h))
        counts["referenceImages"] = 1

    elements = (layout or {}).get("elements", [])
    units = (layout or {}).get("units", "px")
    for raw in elements:
        el = to_inches(raw, units, img_w, img_h, slide_w, slide_h)
        kind = str(el.get("type", "")).lower()
        if kind == "text":
            add_text(slide, el, counts)
        elif kind in {"rect", "roundrect", "ellipse"}:
            add_shape(slide, el, counts)
        elif kind == "line":
            add_line(slide, el, counts)
        elif kind == "image":
            add_image(slide, el, layout_path, counts, warnings)
        else:
            warnings.append(f"Unsupported element type skipped: {el.get('type')}")

    if not layout:
        warnings.append("No layout JSON was provided; output is reference-only and not substantially editable.")
    if layout and not elements:
        warnings.append("Layout JSON has no elements.")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(output_path)

    editable = counts["text"] + counts["shapes"] + counts["images"]
    score = 0 if editable == 0 else min(1, (counts["text"] * 2 + counts["shapes"] + counts["images"]) / max(8, editable + counts["referenceImages"]))
    report = {
        "status": "partial" if warnings else "ready",
        "input": str(input_path),
        "output": str(output_path),
        "sourceImage": {"width": img_w, "height": img_h, "format": source.format.lower() if source.format else None},
        "slide": {"width": slide_w, "height": slide_h, "mode": "layout" if layout else "auto"},
        "layout": str(layout_path) if layout_path else None,
        "referenceImageIncluded": bool(include_reference),
        "counts": counts,
        "editabilityScore": round(score, 3),
        "warnings": warnings,
        "generatedAt": datetime.now(timezone.utc).isoformat(),
    }
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {output_path}")
    print(f"Wrote {report_path}")


if __name__ == "__main__":
    main()
