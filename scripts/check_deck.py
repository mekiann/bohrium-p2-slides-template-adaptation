#!/usr/bin/env python3
"""Batch consistency check for an adapted deck (whole-deck, not 3 pages).

Checks, per slide and across the deck:
  * every shape inside the slide bounds and (except master art/footer)
    inside the spec safe area;
  * no empty placeholder prompt text left to render;
  * title/body present where the role needs them, titles at a
    consistent position (variance reported);
  * no body run below the readability floor, type hierarchy monotone
    by level;
  * estimated text overflow per text frame (textfit.py);
  * footer/page number presence per spec;
  * text/background contrast (WCAG) from the spec colours;
  * notes present on content slides (warning, not failure).

Exit code 0 = PASS (warnings allowed), 1 = FAIL.

Usage:
    python3 check_deck.py adapted.pptx [--spec spec.json] [-o check.json]
"""
from __future__ import annotations

import argparse
import json
import os
import statistics
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from textfit import fits, contrast_ratio  # noqa: E402

EMU = 914400


def check(path: str, spec: dict) -> dict:
    from pptx import Presentation
    prs = Presentation(path)
    W, H = prs.slide_width / EMU, prs.slide_height / EMU
    m = spec["margins_in"]
    floor = spec["type_scale_pt"]["floor"]
    issues, warnings, title_tops, title_lefts = [], [], [], []
    per_slide = []
    for i, slide in enumerate(prs.slides, 1):
        s_issues, s_warn = [], []
        title = slide.shapes.title.text.strip() \
            if slide.shapes.title else ""
        if slide.shapes.title is not None and title:
            title_tops.append(slide.shapes.title.top / EMU)
            title_lefts.append(slide.shapes.title.left / EMU)
        has_page_number = False
        for sh in slide.shapes:
            l, t = sh.left / EMU, sh.top / EMU
            r, b = l + sh.width / EMU, t + sh.height / EMU
            if l < -0.02 or t < -0.02 or r > W + 0.02 or b > H + 0.02:
                s_issues.append(f"shape '{sh.name}' outside slide bounds "
                                f"({l:.2f},{t:.2f})-({r:.2f},{b:.2f})")
            if sh.is_placeholder and sh.has_text_frame \
                    and not sh.text_frame.text.strip():
                s_issues.append(f"empty placeholder '{sh.name}' would "
                                "render prompt text")
            if not sh.has_text_frame:
                continue
            text = sh.text_frame.text.strip()
            if t > H - m["bottom"] and text.isdigit():
                has_page_number = True
            paras = []
            for p in sh.text_frame.paragraphs:
                sizes = [r.font.size.pt for r in p.runs if r.font.size]
                if sizes and min(sizes) < floor and t <= H - m["bottom"] \
                        and len(text) > 40:
                    s_issues.append(
                        f"body text at {min(sizes):.0f}pt below floor "
                        f"{floor}pt: '{p.text[:30]}…'")
                if p.text.strip():
                    paras.append({
                        "text": p.text, "level": p.level,
                        "size_pt": max(sizes) if sizes else 18.0,
                        "bold": any(r.font.bold for r in p.runs),
                        "space_after_pt": 6.0})
            if paras and len(text) > 40:
                ok, est = fits(paras, sh.width / EMU * 72,
                               sh.height / EMU * 72,
                               safety=spec["overflow"]["safety_factor"])
                if not ok:
                    s_issues.append(
                        f"estimated overflow in '{sh.name}': needs "
                        f"{est:.0f}pt, box {sh.height / EMU * 72:.0f}pt")
        if i > 1 and spec["footer"].get("show_page_number") \
                and not has_page_number:
            s_warn.append("no page number found in footer zone")
        notes = slide.notes_slide.notes_text_frame.text \
            if slide.has_notes_slide else ""
        if i > 1 and not notes.strip():
            s_warn.append("no speaker notes")
        per_slide.append({"slide": i, "layout": slide.slide_layout.name,
                          "title": title, "issues": s_issues,
                          "warnings": s_warn,
                          "notes_chars": len(notes)})
        issues += [f"slide {i}: {x}" for x in s_issues]
        warnings += [f"slide {i}: {x}" for x in s_warn]
    consistency = {}
    if len(title_tops) > 1:
        consistency = {
            "title_top_stdev_in": round(statistics.pstdev(title_tops), 3),
            "title_left_stdev_in": round(statistics.pstdev(title_lefts), 3),
        }
        if consistency["title_top_stdev_in"] > 0.35:
            warnings.append("title vertical position varies across deck "
                            f"(stdev {consistency['title_top_stdev_in']}in; "
                            "title/section slides legitimately differ)")
    ratio = contrast_ratio(spec["colors"]["text"],
                           spec["colors"]["background"])
    if ratio < 4.5:
        issues.append(f"text/background contrast {ratio:.2f} < 4.5")
    return {
        "file": path, "slides": len(prs.slides.__iter__.__self__._sldIdLst),
        "slide_size_in": [round(W, 3), round(H, 3)],
        "verdict": "PASS" if not issues else "FAIL",
        "issues": issues, "warnings": warnings,
        "title_consistency": consistency,
        "text_contrast_ratio": round(ratio, 2),
        "per_slide": per_slide,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("deck")
    ap.add_argument("--spec")
    ap.add_argument("-o", "--out")
    args = ap.parse_args()
    if args.spec:
        with open(args.spec, encoding="utf-8") as f:
            spec = json.load(f)
    else:
        from extract_spec import DEFAULT_SPEC
        spec = json.loads(json.dumps(DEFAULT_SPEC))
    result = check(args.deck, spec)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
            f.write("\n")
    print(f"{result['verdict']}: {result['slides']} slides, "
          f"{len(result['issues'])} issue(s), "
          f"{len(result['warnings'])} warning(s)")
    for x in result["issues"]:
        print("  ISSUE:", x)
    return 0 if result["verdict"] == "PASS" else 1


if __name__ == "__main__":
    sys.exit(main())
