# Changelog

## 1.0 — 2026-12-11

Initial release for Bohrium Period 2, Academic Presentations track
（模板与版式适配）.

- `scripts/inspect_deck.py` — full structure extraction (masters,
  layouts, placeholders, fonts, colours, charts, tables, pictures,
  notes) as diffable JSON.
- `scripts/extract_spec.py` — target-template spec derivation with
  explicit assumptions; built-in 16:9 default spec.
- `scripts/adapt_deck.py` — migration built from the template file
  (real master/layout inheritance), placeholder-signature layout
  mapping, type/colour/font-pairing application, overflow
  shrink-to-floor then split, picture letterboxing, native chart
  rebuild, table rebuild, notes/footer/page numbers, per-slide
  decision report + content map.
- `scripts/textfit.py` — CJK-aware text-fit estimation and WCAG
  contrast, shared by adapt/check.
- `scripts/check_deck.py` — whole-deck consistency check.
- `scripts/verify_migration.py` — item-by-item content-loss proof,
  including figure-number cross-reference resolution.
- `scripts/make_preview.py` — HTML/SVG geometry preview from
  structure JSON.
- `scripts/assemble_result.py` — result.json from run artefacts,
  honest partial status.
- `scripts/make_demo_decks.py` — reproducible demo source/template.
- Verified end to end on the demo: 7→8 slides (1 split), check
  PASS, verify PASS, LibreOffice render 8 pages. See
  `examples/minimal-example.md`.
