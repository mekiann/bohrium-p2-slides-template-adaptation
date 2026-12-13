---
name: presentation-template-adaptation
description: Migrate an academic presentation onto a target template for real — inherit the target master/theme/layouts, write content into matching placeholders, move slide size, safe-area margins, type scale, Latin+Eastern font pairing, colour mapping, chart/picture aspect and footer/page numbers together, with overflow shrink-to-floor then split (never unreadable type), batch consistency checks, content-loss verification and a render record. Use when a deck must be adapted to a specified template/layout, or a paper must be presented in a required template, and the result must stay editable and verifiable slide by slide.
---

# Presentation Template & Layout Adaptation — migrate, don't recolour

**Version 1.0.1** (2026-12-12). The failure this skill exists to prevent:
pasting old slides into a new template so only the cover looks
migrated — master/layout inheritance fake, text crushed below
readable size to fit, charts stretched, figure numbers orphaned,
page 4 onwards still in the old style, export quietly substituting
fonts. Every step below produces a checkable artefact instead.

## When to use

- A starting deck + a target template (`.pptx`/`.potx`) are given and
  the deck must come out *in* that template, still editable.
- A paper/material + a required template: build the deck directly
  into the template's layouts (Step 2b), same checks afterwards.
- Only a written template spec (sizes/fonts/colours) is given:
  `extract_spec.py --default` + edits, then spec-only mode (recorded
  as a deviation — no master to inherit).

Not for: inventing scientific content, restyling without a target,
or converting to PDF-only output.

## What you produce (per case, in `/app/output/`, work in `/app/work/`)

| File | What it is |
|---|---|
| `adapted.pptx` | Editable deck built from the target template; placeholders, native charts, notes. |
| `adapted.pdf` (+ PNGs if asked) | Real render for inspection (LibreOffice/PowerPoint). |
| `source-structure.json` / `adapted-structure.json` | `inspect_deck.py` output: size, masters/layouts/placeholders, fonts, colours, per-slide shapes/notes. |
| `template-spec.json` | The contract migrated to (see `resources/template-spec.schema.json`). |
| `adapt-report.json` | Per-slide layout choice + every decision (shrink, split, letterbox, deviation). |
| `content-map.json` | Migration对照清单： every source title/bullet/caption/table/chart/notes-hash → target slide(s), with evidence locator. |
| `check-report.json` | `check_deck.py` batch consistency verdict. |
| `verify-report.json` | `verify_migration.py` content-loss verdict. |
| `preview.html` / `preview.svg` | Geometry preview from structure JSON (not a pixel render). |
| `result.json` | Structured result (Step 7). |

Save an honest partial early (spec + structure + first adapted deck),
then improve. Budget: 64 model requests / 900 s — the scripts do the
mechanical work in seconds; spend requests on judgement (role
classification edge cases, evidence mapping, render inspection).

## Setup

```bash
pip install python-pptx   # only dependency; LibreOffice optional for render
```

Scripts live beside this file in `scripts/`; run them from there or
by path. They never modify their inputs.

## Workflow

### Step 0 — Discover the input (never assume)

1. Read `/input/case.json` and `task.md`. Record `case_id`
   (`case_id`, else `id`, else file stem), audience, time limit,
   required slide count, and every `output_contract` field — those
   fields must appear in `result.json` verbatim.
2. Locate the actual files: starting deck, target template, source
   paper/material. Read the real files; labels lie. If a PDF is the
   source, parse the actual PDF.
3. Note what is missing. Missing template → spec-only mode +
   limitation. Missing starting deck → Step 2b. Never fabricate a
   template, data, or a render you did not produce.
4. Create `/app/work/` and `/app/output/` immediately.

### Step 1 — Inspect both decks, extract the spec

```bash
python3 scripts/inspect_deck.py <source.pptx>   -o /app/work/source-structure.json
python3 scripts/inspect_deck.py <template.pptx> -o /app/work/template-structure.json
python3 scripts/extract_spec.py <template.pptx> -o /app/work/template-spec.json
```

Read the spec's `assumptions` — anything not discoverable from the
template (fonts/sizes living only in the theme) is named there.
Adjust the spec only for case requirements (footer text, floor,
slide count pressure) and record each change. Validate against
`resources/template-spec.schema.json` if you hand-edit.

### Step 2 — Adapt

```bash
python3 scripts/adapt_deck.py <source.pptx> --template <template.pptx> \
  -o /app/output/adapted.pptx \
  --report /app/output/adapt-report.json \
  --map /app/output/content-map.json \
  [--evidence evidence.json]   # {"<source slide>": "论文 §3.2, 图 2"}
```

What happens inside (decision rules, `resources/layout-mapping.md`):

- Output is built **from the template file**: its slides are removed
  (part relationships dropped, no duplicate parts), master/theme/
  layouts inherited. Slide size set from spec.
- Each source slide is classified title/section/content; the target
  layout is chosen by placeholder-signature scoring, recorded with
  its score. Content goes into real placeholders; unused empty
  placeholders are deleted so prompt text never renders.
- Type scale, Latin+East-Asian font pairing on every run, colour
  mapping (title→primary, body→text, emphasis→accent,
  caption/footer→muted) applied together — see
  `resources/font-color-rules.md`.
- **Overflow**: estimate fit (`scripts/textfit.py`, CJK-aware
  wrapping) → shrink proportionally to the floor (body 14 pt,
  title 24 pt) → still overflowing, split bullets onto a
  continuation slide （续）. A single paragraph that cannot fit alone
  is kept whole at floor size and flagged. Text is never truncated
  and never shrunk below the floor.
- **Media**: pictures letterboxed (aspect preserved, never
  stretched); charts rebuilt as native editable charts from
  extracted categories/series at source aspect; tables rebuilt
  cell-for-cell; captions placed under their figure. Body narrows
  to 52% beside media, all inside the safe area.
- Speaker notes copied verbatim; footer text + page numbers added
  per spec (not on the title slide by default).

### Step 2b — No starting deck (paper + template)

Extract the paper's main line first (research question → method →
results → limitations), design one claim per slide with its
evidence locator (section/figure/table), then write slides into the
template layouts with the same type/colour/overflow rules — reuse
`adapt_deck.py` by first building a plain source deck, or fill
placeholders directly and still run Steps 3–6. Facts, numbers and
figure references come from the paper only; uncertainty is stated
on the slide or in notes, never smoothed over.

### Step 3 — Batch consistency check (whole deck, not three pages)

```bash
python3 scripts/inspect_deck.py /app/output/adapted.pptx -o /app/output/adapted-structure.json
python3 scripts/check_deck.py /app/output/adapted.pptx \
  --spec /app/work/template-spec.json -o /app/output/check-report.json
python3 scripts/make_preview.py /app/output/adapted-structure.json \
  --html /app/output/preview.html --svg /app/output/preview.svg
```

Checks bounds/safe area, empty placeholders, floor size, estimated
overflow, page numbers, title-position variance, WCAG contrast.
Fix FAILs by changing spec/layout choices and re-running Step 2 —
do not hand-patch the output deck (the pipeline must stay re-runnable).

### Step 4 — Prove nothing was lost

```bash
python3 scripts/verify_migration.py <source.pptx> /app/output/adapted.pptx \
  --map /app/output/content-map.json -o /app/output/verify-report.json
```

Titles, every body paragraph verbatim, notes by hash, chart
categories/series values, table cells, picture count, captions, and
figure-number cross-references （图号 cited in text must resolve to a
caption). Any FAIL is a blocking defect: find where the item went
(split slide? notes? deviation?) before proceeding.

### Step 5 — Render check

Export a real render and inspect it; geometry previews do not count
as renders.

```bash
libreoffice --headless --convert-to pdf --outdir /app/output /app/output/adapted.pptx
pdftoppm -png -r 110 /app/output/adapted.pdf /app/output/render-slide  # if available
```

Verify: page count matches, no font substitution visibly reflowing
text, no missing/stretched images, chart labels legible, notes on
the right slides, nothing outside the slide. Record renderer,
version if known, and findings in `result.json`'s render record.
No renderer available → say so in limitations; do not claim a
render check happened.

### Step 6 — Evidence map

Every output slide must trace to its source: paper section/figure/
table, or source-deck slide. `content-map.json` carries
`evidence_locator` per slide (feed `--evidence` in Step 2, or fill
afterwards). Slides whose claim has no locator are flagged, not
quietly shipped.

### Step 7 — Assemble result.json

```bash
python3 scripts/assemble_result.py --case-id <case_id> --out-dir /app/output \
  --adapt-report /app/output/adapt-report.json \
  --check-report /app/output/check-report.json \
  --verify-report /app/output/verify-report.json \
  --content-map /app/output/content-map.json \
  [--contract-fields contract.json]
```

Fields: `case_id`, `status` (`complete` only if check+verify PASS
and render done; else `partial` with the limit named), `outputs`,
`editable_deck`, `evidence_map`, `render_record`, `metrics`
(source/output/split slides, issues, items verified), `sources`,
`uncertainty` (spec assumptions + missing artefacts), `limitations`,
`change_record` (every adaptation decision), plus all
`output_contract` fields verbatim.

## Exception handling

| Situation | Handling |
|---|---|
| Template has no suitable layout | Safe-area textbox fallback; deviation recorded per slide; master still inherited. |
| Placeholder missing (subtitle etc.) | Content moved to notes head, recorded; never dropped. |
| Text overflow | Shrink to floor → split slide → flag single-paragraph overflow. Never truncate, never sub-floor type. |
| Font missing at render | Latin+EA pairing set on every run; fallback chain in spec; render check reports substitution. |
| Chart type unsupported (scatter/combo) | Rebuilt as column only with explicit flag in report; values preserved; human check requested. |
| Picture source broken/missing | Slide kept with caption + placeholder note; listed in uncertainty; no substitute image invented. |
| Contrast < 4.5 | Check FAILs; flagged for human review, not silently recoloured. |
| Export/render fails | Deck + structure + previews still delivered; status `partial`, failure named. |
| Slide-count limit vs splits | Splits win over unreadable type; if the limit is hard, condense bullets with the change recorded in content-map, facts unchanged. |

## Limits (state them, don't hide them)

- Text-fit is an estimator (pessimistic metrics + 4% safety), not a
  renderer; Step 5 is the authority on overflow.
- Animations, transitions, SmartArt and embedded media are not
  migrated; their presence is reported from structure inspection.
- Theme-only styling (no explicit run fonts/sizes in layouts) is
  inherited at render but cannot be fully read into the spec;
  assumptions list says so.
- Chart rebuild covers category charts (column/bar/line/pie).

## Example

`examples/minimal-example.md` walks the bundled demo end to end:
7-slide 4:3 source + 16:9 template → 8 slides (one overflow split),
check PASS, verify PASS (7 titles / 24 body paragraphs / 7 notes /
1 chart / 1 table / 1 picture, figure refs resolved), LibreOffice
render 8 pages. Example outputs are labelled as examples and are
not formal case results.
