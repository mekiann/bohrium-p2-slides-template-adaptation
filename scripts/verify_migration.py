#!/usr/bin/env python3
"""Prove a migration lost nothing: source deck vs adapted deck.

Compares, item by item (using adapt_deck.py's content-map.json when
given, else by scanning both decks):
  * every source title appears in the output (continuation suffix
    "（续）" allowed);
  * every source body paragraph appears verbatim somewhere in output;
  * speaker notes verbatim (hash compared);
  * chart categories + series values equal;
  * table cells equal;
  * picture count equal;
  * figure/table captions present and figure numbers referenced in
    body text still resolve to a caption (图号与正文引用对照).

Exit 0 = PASS.  Usage:
    python3 verify_migration.py source.pptx adapted.pptx \
        [--map content-map.json] [-o verify.json]
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys


def deck_texts(path):
    from pptx import Presentation
    prs = Presentation(path)
    titles, paras, notes, charts, tables, pictures = [], [], [], [], [], 0
    all_text = []
    for slide in prs.slides:
        if slide.shapes.title and slide.shapes.title.text.strip():
            titles.append(slide.shapes.title.text.strip())
        for sh in slide.shapes:
            if sh.has_chart:
                ch = sh.chart
                try:
                    cats = [str(c) for c in ch.plots[0].categories]
                except Exception:
                    cats = []
                series = []
                for s in ch.series:
                    try:
                        series.append({"name": s.name,
                                       "values": list(s.values)})
                    except Exception:
                        series.append({"name": s.name, "values": []})
                charts.append({"categories": cats, "series": series})
            elif sh.has_table:
                tables.append([[c.text for c in row.cells]
                               for row in sh.table.rows])
            elif sh.shape_type == 13:
                pictures += 1
            elif sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    if p.text.strip():
                        paras.append(p.text.strip())
                        all_text.append(p.text.strip())
        if slide.has_notes_slide:
            n = slide.notes_slide.notes_text_frame.text
            if n.strip():
                notes.append(n)
    return {"titles": titles, "paragraphs": paras, "notes": notes,
            "charts": charts, "tables": tables, "pictures": pictures,
            "all_text": "\n".join(all_text)}


def verify(source_path, adapted_path, content_map=None) -> dict:
    src, out = deck_texts(source_path), deck_texts(adapted_path)
    missing = []
    out_titles = [re.sub(r"（续）$", "", t) for t in out["titles"]]
    for t in src["titles"]:
        if t not in out_titles:
            missing.append(f"title lost: {t[:60]}")
    out_paras = set(out["paragraphs"])
    body_checked = 0
    if content_map:
        for s in content_map["slides"]:
            for text in s["body_texts"]:
                body_checked += 1
                if text.strip() not in out_paras:
                    missing.append(
                        f"slide {s['source_slide']} body lost: "
                        f"{text[:60]}")
            for cap in s["captions"]:
                if cap.strip() not in out_paras:
                    missing.append(f"caption lost: {cap[:60]}")
    else:
        for p in src["paragraphs"]:
            body_checked += 1
            if p not in out_paras and p not in out_titles:
                missing.append(f"paragraph lost: {p[:60]}")
    src_notes = {hashlib.sha256(n.encode()).hexdigest()[:16]
                 for n in src["notes"]}
    out_notes = {hashlib.sha256(n.encode()).hexdigest()[:16]
                 for n in out["notes"]}
    for h in src_notes - out_notes:
        missing.append(f"speaker notes lost/altered (sha {h})")
    if len(src["charts"]) != len(out["charts"]):
        missing.append(f"chart count {len(src['charts'])} -> "
                       f"{len(out['charts'])}")
    for a, b in zip(src["charts"], out["charts"]):
        if a["categories"] != b["categories"]:
            missing.append(f"chart categories differ: {a['categories']} "
                           f"vs {b['categories']}")
        for sa, sb in zip(a["series"], b["series"]):
            if [float(v or 0) for v in sa["values"]] != \
                    [float(v or 0) for v in sb["values"]]:
                missing.append(f"chart series '{sa['name']}' values "
                               "differ")
    if src["tables"] != out["tables"]:
        missing.append("table cell content differs")
    if src["pictures"] != out["pictures"]:
        missing.append(f"picture count {src['pictures']} -> "
                       f"{out['pictures']}")
    # Figure-number cross-reference: every 图N/Figure N cited in body
    # text must have a matching caption in the output.
    cited = set(re.findall(r"(?:图|Figure|Fig\.?)\s*(\d+)",
                           src["all_text"]))
    captioned = set(re.findall(r"(?:图|Figure|Fig\.?)\s*(\d+)",
                               "\n".join(p for p in out["paragraphs"]
                                         if re.match(r"(图|表|Figure|Table)",
                                                     p))))
    unresolved = sorted(cited - captioned)
    return {
        "source": source_path, "adapted": adapted_path,
        "verdict": "PASS" if not missing else "FAIL",
        "titles_checked": len(src["titles"]),
        "body_paragraphs_checked": body_checked,
        "notes_checked": len(src_notes),
        "charts_checked": len(src["charts"]),
        "tables_checked": len(src["tables"]),
        "pictures": [src["pictures"], out["pictures"]],
        "figure_refs_cited": sorted(cited),
        "figure_refs_unresolved": unresolved,
        "missing": missing,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source")
    ap.add_argument("adapted")
    ap.add_argument("--map", dest="map_path")
    ap.add_argument("-o", "--out")
    args = ap.parse_args()
    cmap = None
    if args.map_path:
        with open(args.map_path, encoding="utf-8") as f:
            cmap = json.load(f)
    result = verify(args.source, args.adapted, cmap)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
            f.write("\n")
    print(f"{result['verdict']}: {result['titles_checked']} titles, "
          f"{result['body_paragraphs_checked']} body paragraphs, "
          f"{result['notes_checked']} notes, "
          f"{result['charts_checked']} charts, "
          f"{len(result['missing'])} missing")
    for x in result["missing"]:
        print("  MISSING:", x)
    return 0 if result["verdict"] == "PASS" else 1


if __name__ == "__main__":
    sys.exit(main())
