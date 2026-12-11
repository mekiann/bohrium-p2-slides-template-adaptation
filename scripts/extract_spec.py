#!/usr/bin/env python3
"""Derive a target-template specification (JSON) from a template .pptx.

The spec is the contract adapt_deck.py migrates *to*: slide size,
safe-area margins, the layout inventory with placeholder signatures,
the type scale (title/subtitle/body levels), font pairing (Latin +
East Asian), theme colours, footer/page-number policy and the
readability floor below which type must never be shrunk.

Values are read from the template's layouts where possible (title and
body placeholder geometry, run fonts on layout placeholders); anything
not discoverable falls back to resources/default-spec.json values and
is listed under "assumptions" so nothing is silently invented.

Usage:
    python3 extract_spec.py template.pptx [-o spec.json]
    python3 extract_spec.py --default [-o spec.json]   # built-in 16:9 spec
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import Counter

EMU = 914400

DEFAULT_SPEC = {
    "spec_version": 1,
    "slide_width_in": 13.333, "slide_height_in": 7.5,
    "margins_in": {"left": 0.6, "right": 0.6, "top": 0.45, "bottom": 0.55},
    "fonts": {"latin": "Calibri", "east_asian": "Microsoft YaHei",
              "fallback": ["Arial", "PingFang SC", "sans-serif"]},
    "type_scale_pt": {"title": 32, "subtitle": 20, "section": 36,
                      "body": [20, 18, 16, 14], "caption": 12,
                      "footer": 10, "floor": 14, "title_floor": 24},
    "colors": {"primary": "1F3864", "accent": "2E75B6",
               "text": "262626", "muted": "595959",
               "background": "FFFFFF", "on_primary": "FFFFFF"},
    "footer": {"show_page_number": True, "text": "",
               "show_on_title_slide": False},
    "chart": {"preserve_aspect": True, "min_height_in": 2.2,
              "caption_below": True},
    "overflow": {"strategy": ["shrink_to_floor", "split_slide"],
                 "safety_factor": 1.04},
    "assumptions": ["built-in default spec; no template file supplied"],
}


def _placeholder_fonts(layout):
    fonts, sizes, colors = Counter(), Counter(), Counter()
    for sh in layout.placeholders:
        if not sh.has_text_frame:
            continue
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if r.font.name:
                    fonts[r.font.name] += 1
                if r.font.size:
                    sizes[r.font.size.pt] += 1
                try:
                    if r.font.color and r.font.color.rgb:
                        colors[str(r.font.color.rgb)] += 1
                except Exception:
                    pass
    return fonts, sizes, colors


def extract(path: str) -> dict:
    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER
    prs = Presentation(path)
    spec = json.loads(json.dumps(DEFAULT_SPEC))
    spec["assumptions"] = []
    spec["source_template"] = path
    spec["slide_width_in"] = round(prs.slide_width / EMU, 3)
    spec["slide_height_in"] = round(prs.slide_height / EMU, 3)

    layouts, fonts, sizes, colors = [], Counter(), Counter(), Counter()
    title_boxes, body_boxes = [], []
    for m in prs.slide_masters:
        for layout in m.slide_layouts:
            phs = []
            for sh in layout.placeholders:
                t = sh.placeholder_format.type
                phs.append({"idx": sh.placeholder_format.idx,
                            "type": str(t), "name": sh.name,
                            "left_in": round(sh.left / EMU, 3),
                            "top_in": round(sh.top / EMU, 3),
                            "width_in": round(sh.width / EMU, 3),
                            "height_in": round(sh.height / EMU, 3)})
                if t in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
                    title_boxes.append(sh)
                if t in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT,
                         PP_PLACEHOLDER.OBJECT):
                    body_boxes.append(sh)
            layouts.append({"name": layout.name, "placeholders": phs})
            f, s, c = _placeholder_fonts(layout)
            fonts += f; sizes += s; colors += c
    spec["layouts"] = layouts

    # Safe area from the most common body/title placeholder edges.
    boxes = body_boxes or title_boxes
    if boxes:
        left = min(b.left for b in boxes) / EMU
        right = spec["slide_width_in"] - max(
            (b.left + b.width) for b in boxes) / EMU
        spec["margins_in"]["left"] = round(max(left, 0.3), 3)
        spec["margins_in"]["right"] = round(max(right, 0.3), 3)
    else:
        spec["assumptions"].append(
            "no body/title placeholder found; default margins kept")

    if fonts:
        spec["fonts"]["latin"] = fonts.most_common(1)[0][0]
    else:
        spec["assumptions"].append(
            "layout placeholders carry no explicit run font; "
            "theme font will be inherited, default recorded")
    if sizes:
        ordered = sorted(sizes, reverse=True)
        spec["type_scale_pt"]["title"] = ordered[0]
        body = [s for s in ordered[1:] if s >= 12][:4]
        if body:
            spec["type_scale_pt"]["body"] = body
        spec["type_scale_pt"]["floor"] = max(
            12, min(spec["type_scale_pt"]["body"][-1], 14))
    else:
        spec["assumptions"].append(
            "no explicit sizes on layout placeholders; default type "
            "scale kept (master inheritance still applies at render)")
    if colors:
        spec["colors"]["primary"] = colors.most_common(1)[0][0]
    # Contrast guard: text colour must read on the background.
    sys.path.insert(0, __file__.rsplit("/", 1)[0])
    from textfit import contrast_ratio
    ratio = contrast_ratio(spec["colors"]["text"],
                           spec["colors"]["background"])
    spec["colors"]["text_contrast_ratio"] = round(ratio, 2)
    if ratio < 4.5:
        spec["assumptions"].append(
            f"text/background contrast {ratio:.2f} < 4.5 (WCAG AA); "
            "flagged for human review, not silently recoloured")
    return spec


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("template", nargs="?")
    ap.add_argument("--default", action="store_true")
    ap.add_argument("-o", "--out")
    args = ap.parse_args()
    if args.default or not args.template:
        spec = json.loads(json.dumps(DEFAULT_SPEC))
    else:
        spec = extract(args.template)
    text = json.dumps(spec, ensure_ascii=False, indent=2)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text + "\n")
        print(f"spec -> {args.out} "
              f"({spec['slide_width_in']}x{spec['slide_height_in']}in, "
              f"{len(spec.get('layouts', []))} layouts, "
              f"{len(spec['assumptions'])} assumption(s))")
    else:
        print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
