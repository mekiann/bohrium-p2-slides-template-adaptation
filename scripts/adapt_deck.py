#!/usr/bin/env python3
"""Migrate a deck onto a target template — really migrate it.

Not a recolour: the output is built *from the target template file*,
so its slide master, theme fonts/colours and layouts are inherited,
and source content is written into the matching layout placeholders.
Slide size, safe-area margins, type scale, font pairing (Latin +
East Asian), colour mapping, chart/picture aspect and footer/page
numbers all move together, driven by one spec (extract_spec.py).

Overflow policy (never crush type to unreadable):
  1. estimate fit with scripts/textfit.py;
  2. shrink proportionally down to the spec floor (default 14pt body);
  3. still overflowing -> split bullets onto a continuation slide
     (title + "（续）"), recorded in the report;
  4. a single paragraph that cannot fit even alone is kept at floor
     size and flagged, never silently truncated.

Pictures are letterboxed (aspect preserved, never stretched).
Charts are rebuilt as native editable charts from their extracted
categories/series.  Tables are rebuilt cell for cell.  Speaker notes
are copied verbatim.  Every decision lands in adapt-report.json and
every source item is accounted for in content-map.json, so
verify_migration.py can prove nothing was lost.

Usage:
    python3 adapt_deck.py source.pptx --template target.pptx \
        -o adapted.pptx --report adapt-report.json --map content-map.json
    python3 adapt_deck.py source.pptx --spec spec.json -o adapted.pptx
    # optional: --evidence evidence.json  {source_slide_index: locator}
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from textfit import shrink_to_fit, fits  # noqa: E402

EMU = 914400
TITLE_TYPES = ("TITLE", "CENTER_TITLE")
BODY_TYPES = ("BODY", "OBJECT", "VERTICAL_BODY")


def ph_type_name(sh) -> str:
    try:
        return str(sh.placeholder_format.type).split(" ")[0].split(".")[-1]
    except Exception:
        return ""


def set_fonts(run, latin: str, east_asian: str) -> None:
    from pptx.oxml.ns import qn
    from lxml import etree
    run.font.name = latin
    rPr = run._r.get_or_add_rPr()
    for tag, face in (("a:ea", east_asian), ("a:cs", latin)):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)


def para_model(p) -> dict:
    runs = []
    for r in p.runs:
        color = None
        try:
            if r.font.color is not None and r.font.color.rgb is not None:
                color = str(r.font.color.rgb)
        except Exception:
            pass
        runs.append({"text": r.text, "bold": bool(r.font.bold),
                     "italic": bool(r.font.italic), "color": color})
    return {"text": "".join(r["text"] for r in runs), "level": p.level,
            "runs": runs}


def extract_slide(slide, idx: int) -> dict:
    title, subtitle, body, captions, tables, charts, pictures = \
        None, None, [], [], [], [], []
    layout_name = slide.slide_layout.name
    for sh in slide.shapes:
        t = ph_type_name(sh) if sh.is_placeholder else ""
        if sh.has_chart:
            ch = sh.chart
            try:
                cats = [str(c) for c in ch.plots[0].categories]
            except Exception:
                cats = []
            series = []
            for s in ch.series:
                try:
                    vals = list(s.values)
                except Exception:
                    vals = []
                series.append({"name": s.name, "values": vals})
            charts.append({"chart_type": str(ch.chart_type),
                           "categories": cats, "series": series,
                           "aspect": sh.width / sh.height if sh.height else 1.6})
            continue
        if sh.has_table:
            tables.append([[c.text for c in row.cells]
                           for row in sh.table.rows])
            continue
        if sh.shape_type == 13:  # picture
            pictures.append({"blob": sh.image.blob, "ext": sh.image.ext,
                             "aspect": sh.width / sh.height if sh.height else 1.0})
            continue
        if not sh.has_text_frame or not sh.text_frame.text.strip():
            continue
        paras = [para_model(p) for p in sh.text_frame.paragraphs
                 if p.text.strip()]
        if t in TITLE_TYPES and title is None:
            title = sh.text_frame.text.strip()
        elif t == "SUBTITLE" and subtitle is None:
            subtitle = sh.text_frame.text.strip()
        elif t in BODY_TYPES or sh.is_placeholder:
            body.extend(paras)
        else:
            text = sh.text_frame.text.strip()
            if text[:2] in ("图 ", "图:", "图：", "表 ", "表:", "表：") or \
                    text.lower().startswith(("figure", "table", "fig.")):
                captions.append(text)
            elif title is None and sh.top < EMU:  # stray top textbox = title
                title = text
            else:
                body.extend(paras)
    notes = ""
    if slide.has_notes_slide:
        notes = slide.notes_slide.notes_text_frame.text
    lname = layout_name.lower()
    if idx == 1 or "title slide" in lname or "标题幻灯片" in layout_name:
        role = "title"
    elif "section" in lname or "节标题" in layout_name or \
            (title and not body and not (tables or charts or pictures)):
        role = "section"
    else:
        role = "content"
    return {"index": idx, "role": role, "source_layout": layout_name,
            "title": title, "subtitle": subtitle, "body": body,
            "captions": captions, "tables": tables, "charts": charts,
            "pictures": pictures, "notes": notes}


def layout_signature(layout) -> dict:
    types = [ph_type_name(sh) for sh in layout.placeholders]
    return {"name": layout.name, "types": types,
            "has_title": any(t in TITLE_TYPES for t in types),
            "has_subtitle": "SUBTITLE" in types,
            "body_count": sum(1 for t in types if t in BODY_TYPES)}


def choose_layout(prs, role: str, need_body: bool):
    best, best_score = None, -10 ** 9
    for layout in prs.slide_layouts:
        sig = layout_signature(layout)
        name = layout.name.lower()
        score = 0
        if role == "title":
            score += 5 if sig["has_subtitle"] else 0
            score += 3 if "title" in name else 0
            score -= 4 if sig["body_count"] else 0
        elif role == "section":
            score += 6 if "section" in name else 0
            score += 3 if sig["has_title"] and not sig["body_count"] else 0
            score -= 2 * sig["body_count"]
        else:
            score += 4 if sig["has_title"] else -6
            score += 4 if sig["body_count"] >= 1 else -4
            score -= 2 * max(0, sig["body_count"] - 1)
            score -= 3 if sig["has_subtitle"] else 0
        if score > best_score:
            best, best_score = layout, score
    return best, best_score


def find_placeholder(slide, types):
    for sh in slide.placeholders:
        if ph_type_name(sh) in types:
            return sh
    return None


def drop_empty_placeholders(slide, keep_ids) -> int:
    dropped = 0
    for sh in list(slide.placeholders):
        if id(sh) in keep_ids:
            continue
        if not sh.has_text_frame or not sh.text_frame.text.strip():
            sh._element.getparent().remove(sh._element)
            dropped += 1
    return dropped


def fill_title(slide, text, spec, decisions, floor_key="title_floor",
               size_key="title"):
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    box = find_placeholder(slide, TITLE_TYPES)
    if box is None:
        m = spec["margins_in"]
        box = slide.shapes.add_textbox(
            int(m["left"] * EMU), int(m["top"] * EMU),
            int((spec["slide_width_in"] - m["left"] - m["right"]) * EMU),
            int(0.9 * EMU))
        decisions.append("no title placeholder in layout; title placed "
                         "in safe-area textbox (deviation recorded)")
    tf = box.text_frame
    tf.word_wrap = True
    size = spec["type_scale_pt"][size_key]
    floor = spec["type_scale_pt"][floor_key]
    paras = [{"text": text, "size_pt": size, "level": 0, "bold": True}]
    fitted, scale, ok, _ = shrink_to_fit(
        paras, box.width / EMU * 72, box.height / EMU * 72, floor)
    if scale < 1.0:
        decisions.append(f"title shrunk {size}->{fitted[0]['size_pt']}pt")
    if not ok:
        decisions.append("title still tight at floor size; kept whole, "
                         "flagged for human check")
    tf.text = ""
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    run.font.size = Pt(fitted[0]["size_pt"])
    run.font.bold = True
    run.font.color.rgb = RGBColor.from_string(spec["colors"]["primary"])
    set_fonts(run, spec["fonts"]["latin"], spec["fonts"]["east_asian"])
    return box


def sized_body(paras, spec):
    scale = spec["type_scale_pt"]["body"]
    out = []
    for p in paras:
        q = dict(p)
        q["size_pt"] = scale[min(p["level"], len(scale) - 1)]
        q["bold"] = any(r["bold"] for r in p["runs"])
        q["space_after_pt"] = 6.0
        out.append(q)
    return out


def write_body(box, paras, spec):
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    tf = box.text_frame
    tf.word_wrap = True
    tf.text = ""
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.level = min(p["level"], 4)
        para.space_after = Pt(6)
        para.line_spacing = 1.12
        runs = p["runs"] or [{"text": p["text"], "bold": False,
                              "italic": False, "color": None}]
        for r in runs:
            run = para.add_run()
            run.text = r["text"]
            run.font.size = Pt(p["size_pt"])
            run.font.bold = r["bold"]
            run.font.italic = r["italic"]
            src = (r["color"] or "").upper()
            accent = src and src not in ("000000", "262626", "333333",
                                          "FFFFFF")
            run.font.color.rgb = RGBColor.from_string(
                spec["colors"]["accent"] if accent
                else spec["colors"]["text"])
            set_fonts(run, spec["fonts"]["latin"],
                      spec["fonts"]["east_asian"])


def split_body(paras, width_pt, height_pt, spec):
    """Greedy split into chunks that fit at floor-respecting sizes."""
    chunks, cur = [], []
    for p in paras:
        trial = sized_body(cur + [p], spec)
        fitted, scale, ok, _ = shrink_to_fit(
            trial, width_pt, height_pt, spec["type_scale_pt"]["floor"],
            safety=spec["overflow"]["safety_factor"])
        if ok or not cur:
            cur.append(p)
            if not ok:
                chunks.append((cur, fitted, scale, False))
                cur = []
        else:
            prev = sized_body(cur, spec)
            f2, s2, ok2, _ = shrink_to_fit(
                prev, width_pt, height_pt,
                spec["type_scale_pt"]["floor"],
                safety=spec["overflow"]["safety_factor"])
            chunks.append((cur, f2, s2, ok2))
            cur = [p]
    if cur:
        trial = sized_body(cur, spec)
        fitted, scale, ok, _ = shrink_to_fit(
            trial, width_pt, height_pt, spec["type_scale_pt"]["floor"],
            safety=spec["overflow"]["safety_factor"])
        chunks.append((cur, fitted, scale, ok))
    return chunks


def fit_box(aspect, box_w_in, box_h_in):
    w = min(box_w_in, box_h_in * aspect)
    h = w / aspect
    return w, h


def add_media(slide, model, spec, area, decisions):
    """Place first chart/table/picture (+caption) inside area (inches
    tuple l,t,w,h), aspect preserved. Extra media stack below."""
    from pptx.util import Pt, Inches
    from pptx.dml.color import RGBColor
    left, top, width, height = area
    items = ([("chart", c) for c in model["charts"]] +
             [("table", t) for t in model["tables"]] +
             [("picture", p) for p in model["pictures"]])
    if not items:
        return
    slot_h = height / len(items)
    for n, (kind, item) in enumerate(items):
        y = top + n * slot_h
        cap_h = 0.32 if model["captions"] and n == 0 else 0.0
        avail_h = slot_h - cap_h
        if kind == "picture":
            import io
            w, h = fit_box(item["aspect"], width, avail_h)
            slide.shapes.add_picture(
                io.BytesIO(item["blob"]),
                Inches(left + (width - w) / 2), Inches(y),
                Inches(w), Inches(h))
            decisions.append(
                f"picture letterboxed to {w:.2f}x{h:.2f}in "
                f"(aspect {item['aspect']:.3f} preserved)")
        elif kind == "chart":
            from pptx.chart.data import CategoryChartData
            from pptx.enum.chart import XL_CHART_TYPE
            w, h = fit_box(item["aspect"], width,
                           max(avail_h, spec["chart"]["min_height_in"]))
            h = min(h, avail_h) if avail_h > 0 else h
            w = h * item["aspect"] if h < avail_h else w
            data = CategoryChartData()
            data.categories = item["categories"] or ["—"]
            for s in item["series"]:
                vals = [v if v is not None else 0 for v in s["values"]]
                data.add_series(s["name"] or "Series", vals)
            ctype = XL_CHART_TYPE.COLUMN_CLUSTERED
            up = item["chart_type"].upper()
            if "LINE" in up:
                ctype = XL_CHART_TYPE.LINE_MARKERS
            elif "BAR" in up:
                ctype = XL_CHART_TYPE.BAR_CLUSTERED
            elif "PIE" in up:
                ctype = XL_CHART_TYPE.PIE
            elif "SCATTER" in up or "XY" in up:
                decisions.append("scatter chart rebuilt as column; "
                                 "xy pairs need human check (flagged)")
            gf = slide.shapes.add_chart(ctype, Inches(left), Inches(y),
                                        Inches(w), Inches(h), data)
            chart = gf.chart
            chart.has_legend = len(item["series"]) > 1
            chart.font.size = Pt(12)
            set_fonts(chart.font, spec["fonts"]["latin"],
                      spec["fonts"]["east_asian"]) \
                if hasattr(chart.font, "_r") else None
            decisions.append(
                f"chart rebuilt native ({ctype}) {w:.2f}x{h:.2f}in, "
                f"{len(item['series'])} series, "
                f"{len(item['categories'])} categories")
        else:  # table
            rows, cols = len(item), max(len(r) for r in item)
            gf = slide.shapes.add_table(rows, cols, Inches(left),
                                        Inches(y), Inches(width),
                                        Inches(min(avail_h, 0.42 * rows)))
            table = gf.table
            for r in range(rows):
                for c in range(cols):
                    cell = table.cell(r, c)
                    cell.text = item[r][c] if c < len(item[r]) else ""
                    for p in cell.text_frame.paragraphs:
                        for run in p.runs:
                            run.font.size = Pt(14 if r else 14)
                            run.font.bold = (r == 0)
                            set_fonts(run, spec["fonts"]["latin"],
                                      spec["fonts"]["east_asian"])
            decisions.append(f"table rebuilt {rows}x{cols} cell-for-cell")
        if cap_h:
            box = slide.shapes.add_textbox(
                Inches(left), Inches(y + avail_h), Inches(width),
                Inches(cap_h))
            tf = box.text_frame
            tf.word_wrap = True
            run = tf.paragraphs[0].add_run()
            run.text = model["captions"][0]
            run.font.size = Pt(spec["type_scale_pt"]["caption"])
            run.font.color.rgb = RGBColor.from_string(
                spec["colors"]["muted"])
            set_fonts(run, spec["fonts"]["latin"],
                      spec["fonts"]["east_asian"])


def add_footer(slide, spec, number, role):
    from pptx.util import Pt, Inches
    from pptx.dml.color import RGBColor
    foot = spec["footer"]
    if role == "title" and not foot.get("show_on_title_slide"):
        return
    m = spec["margins_in"]
    y = spec["slide_height_in"] - m["bottom"] + 0.12
    if foot.get("text"):
        box = slide.shapes.add_textbox(
            Inches(m["left"]), Inches(y),
            Inches(spec["slide_width_in"] * 0.6), Inches(0.3))
        run = box.text_frame.paragraphs[0].add_run()
        run.text = foot["text"]
        run.font.size = Pt(spec["type_scale_pt"]["footer"])
        run.font.color.rgb = RGBColor.from_string(spec["colors"]["muted"])
        set_fonts(run, spec["fonts"]["latin"], spec["fonts"]["east_asian"])
    if foot.get("show_page_number"):
        box = slide.shapes.add_textbox(
            Inches(spec["slide_width_in"] - m["right"] - 0.8), Inches(y),
            Inches(0.8), Inches(0.3))
        p = box.text_frame.paragraphs[0]
        p.alignment = 2  # right
        run = p.add_run()
        run.text = str(number)
        run.font.size = Pt(spec["type_scale_pt"]["footer"])
        run.font.color.rgb = RGBColor.from_string(spec["colors"]["muted"])
        set_fonts(run, spec["fonts"]["latin"], spec["fonts"]["east_asian"])


def adapt(source_path, template_path, spec, out_path, evidence=None):
    from pptx import Presentation
    from pptx.util import Inches
    src = Presentation(source_path)
    models = [extract_slide(s, i + 1) for i, s in enumerate(src.slides)]

    if template_path:
        prs = Presentation(template_path)
        # Remove template's own slides; keep master/theme/layouts.
        # Drop the part relationship too, else the saved package
        # contains duplicate slide parts.
        from pptx.oxml.ns import qn
        sld_id_lst = prs.slides._sldIdLst
        for el in list(sld_id_lst):
            prs.part.drop_rel(el.get(qn("r:id")))
            sld_id_lst.remove(el)
        inheritance = "target template master/theme/layouts inherited"
    else:
        prs = Presentation()
        inheritance = ("no template file: spec applied to default master "
                       "(deviation recorded; prefer --template)")
    prs.slide_width = Inches(spec["slide_width_in"])
    prs.slide_height = Inches(spec["slide_height_in"])

    m = spec["margins_in"]
    content_l, content_r = m["left"], spec["slide_width_in"] - m["right"]
    content_w = content_r - content_l
    report_slides, content_map = [], []
    page = 0
    for model in models:
        decisions = []
        has_media = bool(model["charts"] or model["tables"]
                         or model["pictures"])
        layout, score = choose_layout(prs, model["role"],
                                      bool(model["body"]))
        # Body geometry decides splitting before slides are created.
        chunks = [(model["body"], sized_body(model["body"], spec),
                   1.0, True)] if model["body"] else []
        body_w_in, body_h_in = content_w, \
            spec["slide_height_in"] - m["top"] - m["bottom"] - 1.15
        if has_media and model["body"]:
            body_w_in = content_w * 0.52
        if model["body"]:
            chunks = split_body(model["body"], body_w_in * 72,
                                body_h_in * 72, spec)
            if len(chunks) > 1:
                decisions.append(
                    f"body overflow at floor "
                    f"{spec['type_scale_pt']['floor']}pt: split into "
                    f"{len(chunks)} slides")
            for _, _, scale, ok in chunks:
                if scale < 1.0:
                    decisions.append(f"body shrunk to {scale:.0%} "
                                     "(floor respected)")
                if not ok:
                    decisions.append("a paragraph cannot fit alone at "
                                     "floor size; kept whole, flagged")
        target_indices = []
        n_chunks = max(len(chunks), 1)
        for ci in range(n_chunks):
            page += 1
            slide = prs.slides.add_slide(layout)
            target_indices.append(page)
            keep = set()
            title = model["title"] or ""
            if ci > 0:
                title = f"{title}（续）" if title else "（续）"
            if title:
                keep.add(id(fill_title(
                    slide, title, spec, decisions,
                    size_key="section" if model["role"] == "section"
                    else "title")))
            if model["subtitle"] and ci == 0:
                sub = find_placeholder(slide, ("SUBTITLE",))
                if sub is not None:
                    keep.add(id(sub))
                    sub.text_frame.word_wrap = True
                    sub.text_frame.text = ""
                    from pptx.util import Pt
                    from pptx.dml.color import RGBColor
                    run = sub.text_frame.paragraphs[0].add_run()
                    run.text = model["subtitle"]
                    run.font.size = Pt(spec["type_scale_pt"]["subtitle"])
                    run.font.color.rgb = RGBColor.from_string(
                        spec["colors"]["muted"])
                    set_fonts(run, spec["fonts"]["latin"],
                              spec["fonts"]["east_asian"])
                else:
                    decisions.append("subtitle has no placeholder; "
                                     "moved to speaker notes head")
                    model["notes"] = model["subtitle"] + "\n" + \
                        model["notes"]
            if chunks and ci < len(chunks):
                _, fitted, _, _ = chunks[ci]
                box = find_placeholder(slide, BODY_TYPES)
                if box is None:
                    box = slide.shapes.add_textbox(
                        Inches(content_l), Inches(m["top"] + 1.15),
                        Inches(body_w_in), Inches(body_h_in))
                    decisions.append("no body placeholder; safe-area "
                                     "textbox used (deviation recorded)")
                else:
                    box.left, box.top = Inches(content_l), \
                        Inches(m["top"] + 1.15)
                    box.width, box.height = Inches(body_w_in), \
                        Inches(body_h_in)
                keep.add(id(box))
                write_body(box, fitted, spec)
            if ci == 0 and has_media:
                if model["body"]:
                    area = (content_l + body_w_in + 0.3, m["top"] + 1.15,
                            content_w - body_w_in - 0.3, body_h_in)
                else:
                    area = (content_l, m["top"] + 1.15, content_w,
                            body_h_in)
                add_media(slide, model, spec, area, decisions)
            dropped = drop_empty_placeholders(slide, keep)
            if dropped:
                decisions.append(f"removed {dropped} empty placeholder(s) "
                                 "so no prompt text renders")
            if ci == 0 and model["notes"]:
                slide.notes_slide.notes_text_frame.text = model["notes"]
            add_footer(slide, spec, page, model["role"])
        report_slides.append({
            "source_slide": model["index"], "role": model["role"],
            "source_layout": model["source_layout"],
            "target_layout": layout.name, "layout_score": score,
            "target_slides": target_indices, "decisions": decisions,
        })
        content_map.append({
            "source_slide": model["index"], "role": model["role"],
            "title": model["title"], "subtitle": model["subtitle"],
            "body_texts": [p["text"] for p in model["body"]],
            "captions": model["captions"],
            "tables": model["tables"],
            "charts": [{"categories": c["categories"],
                        "series": c["series"]} for c in model["charts"]],
            "pictures": len(model["pictures"]),
            "notes_sha256": hashlib.sha256(
                model["notes"].encode()).hexdigest()[:16],
            "notes_chars": len(model["notes"]),
            "evidence_locator": (evidence or {}).get(
                str(model["index"])),
            "target_slides": target_indices,
        })
    prs.save(out_path)
    report = {
        "source": source_path, "template": template_path,
        "output": out_path, "inheritance": inheritance,
        "spec_summary": {k: spec[k] for k in
                         ("slide_width_in", "slide_height_in", "fonts",
                          "type_scale_pt", "colors", "margins_in")},
        "source_slides": len(models), "output_slides": page,
        "splits": sum(1 for s in report_slides
                      if len(s["target_slides"]) > 1),
        "slides": report_slides,
        "assumptions": spec.get("assumptions", []),
    }
    return report, content_map


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source")
    ap.add_argument("--template")
    ap.add_argument("--spec")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--report")
    ap.add_argument("--map", dest="map_path")
    ap.add_argument("--evidence")
    args = ap.parse_args()
    if args.template:
        from extract_spec import extract
        spec = extract(args.template)
        if args.spec:
            with open(args.spec, encoding="utf-8") as f:
                override = json.load(f)
            spec.update({k: v for k, v in override.items()
                         if k not in ("layouts", "source_template")})
    elif args.spec:
        with open(args.spec, encoding="utf-8") as f:
            spec = json.load(f)
    else:
        from extract_spec import DEFAULT_SPEC
        spec = json.loads(json.dumps(DEFAULT_SPEC))
    evidence = None
    if args.evidence:
        with open(args.evidence, encoding="utf-8") as f:
            evidence = json.load(f)
    report, content_map = adapt(args.source, args.template, spec,
                                args.out, evidence)
    for path, data in ((args.report, report),
                       (args.map_path, {"slides": content_map})):
        if path:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
                f.write("\n")
    print(f"{report['source_slides']} source slides -> "
          f"{report['output_slides']} adapted slides "
          f"({report['splits']} split) -> {args.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
