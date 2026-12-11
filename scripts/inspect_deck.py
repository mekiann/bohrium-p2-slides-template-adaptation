#!/usr/bin/env python3
"""Extract the full structure of a .pptx as JSON (text, so it can be
diffed, archived and shipped in a submission package).

Captures what template adaptation actually depends on: slide size,
masters/layouts and their placeholders, per-slide layout inheritance,
every shape's geometry/placeholder type, paragraph text with font
name/size/bold/colour, tables, charts (type, categories, series),
pictures (size + aspect), and speaker notes.

Usage:
    python3 inspect_deck.py deck.pptx [-o structure.json]

Requires python-pptx (pip install python-pptx).
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import Counter

EMU_PER_INCH = 914400


def inch(emu) -> float | None:
    return None if emu is None else round(emu / EMU_PER_INCH, 3)


def rgb_of(color) -> str | None:
    try:
        if color is not None and color.type is not None and color.rgb is not None:
            return str(color.rgb)
    except Exception:
        pass
    return None


def para_info(p) -> dict:
    runs = []
    for r in p.runs:
        runs.append({
            "text": r.text,
            "font": r.font.name,
            "size_pt": r.font.size.pt if r.font.size else None,
            "bold": r.font.bold,
            "italic": r.font.italic,
            "color": rgb_of(r.font.color),
        })
    return {"text": "".join(r["text"] for r in runs), "level": p.level,
            "alignment": str(p.alignment) if p.alignment else None,
            "runs": runs}


def shape_info(sh) -> dict:
    info = {
        "name": sh.name,
        "shape_type": str(sh.shape_type),
        "is_placeholder": bool(sh.is_placeholder),
        "placeholder_type": None,
        "left_in": inch(sh.left), "top_in": inch(sh.top),
        "width_in": inch(sh.width), "height_in": inch(sh.height),
    }
    if sh.is_placeholder:
        try:
            info["placeholder_type"] = str(sh.placeholder_format.type)
            info["placeholder_idx"] = sh.placeholder_format.idx
        except Exception:
            pass
    if sh.has_text_frame:
        info["paragraphs"] = [para_info(p) for p in sh.text_frame.paragraphs]
        info["text"] = sh.text_frame.text
    if sh.has_table:
        info["table"] = [[c.text for c in row.cells]
                         for row in sh.table.rows]
    if sh.has_chart:
        ch = sh.chart
        chart = {"chart_type": str(ch.chart_type), "series": []}
        try:
            chart["categories"] = [str(c) for c in ch.plots[0].categories]
        except Exception:
            chart["categories"] = []
        for s in ch.series:
            try:
                vals = [v for v in s.values]
            except Exception:
                vals = []
            chart["series"].append({"name": s.name, "values": vals})
        info["chart"] = chart
    if sh.shape_type == 13:  # PICTURE
        try:
            info["image"] = {"ext": sh.image.ext,
                             "size_bytes": len(sh.image.blob),
                             "aspect": round(sh.width / sh.height, 4)
                             if sh.height else None}
        except Exception:
            pass
    return info


def layout_info(layout) -> dict:
    phs = []
    for sh in layout.placeholders:
        phs.append({"name": sh.name, "idx": sh.placeholder_format.idx,
                    "type": str(sh.placeholder_format.type),
                    "left_in": inch(sh.left), "top_in": inch(sh.top),
                    "width_in": inch(sh.width),
                    "height_in": inch(sh.height)})
    return {"name": layout.name, "placeholders": phs}


def inspect(path: str) -> dict:
    from pptx import Presentation
    prs = Presentation(path)
    fonts, colors = Counter(), Counter()
    slides = []
    for i, slide in enumerate(prs.slides, 1):
        shapes = [shape_info(sh) for sh in slide.shapes]
        for s in shapes:
            for p in s.get("paragraphs", []):
                for r in p["runs"]:
                    if r["font"]:
                        fonts[r["font"]] += 1
                    if r["color"]:
                        colors[r["color"]] += 1
        notes = ""
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text
        title = slide.shapes.title.text if slide.shapes.title else None
        slides.append({
            "index": i, "layout": slide.slide_layout.name,
            "title": title, "shapes": shapes, "notes": notes,
        })
    masters = []
    for m in prs.slide_masters:
        masters.append({
            "width_in": inch(prs.slide_width),
            "height_in": inch(prs.slide_height),
            "layouts": [layout_info(l) for l in m.slide_layouts],
            "background_shapes": len(m.shapes),
        })
    return {
        "file": path,
        "slide_width_in": inch(prs.slide_width),
        "slide_height_in": inch(prs.slide_height),
        "aspect": round(prs.slide_width / prs.slide_height, 4),
        "slide_count": len(slides),
        "masters": masters,
        "fonts_used": dict(fonts.most_common()),
        "colors_used": dict(colors.most_common()),
        "slides": slides,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("deck")
    ap.add_argument("-o", "--out")
    args = ap.parse_args()
    data = inspect(args.deck)
    text = json.dumps(data, ensure_ascii=False, indent=2)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text + "\n")
        print(f"{args.deck}: {data['slide_count']} slides, "
              f"{data['slide_width_in']}x{data['slide_height_in']}in, "
              f"{len(data['masters'])} master(s) -> {args.out}")
    else:
        print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
