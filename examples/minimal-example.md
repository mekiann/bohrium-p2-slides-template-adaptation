# Minimal example (示意，非正式案例结果）

A cramped 4:3 source deck (7 slides: title, background, an
overflowing methods slide, results with a native chart + caption,
a table, a picture + caption, conclusions — all with speaker notes)
migrated onto a 16:9 template. Demo decks are generated locally;
`.pptx` files are runtime artefacts and are not part of this package.

```bash
pip install python-pptx
python3 scripts/make_demo_decks.py /tmp/demo
python3 scripts/inspect_deck.py /tmp/demo/source.pptx -o examples/source-structure.json
python3 scripts/extract_spec.py /tmp/demo/template.pptx -o examples/template-spec.json
python3 scripts/adapt_deck.py /tmp/demo/source.pptx \
  --template /tmp/demo/template.pptx -o /tmp/demo/adapted.pptx \
  --report examples/adapt-report.json --map examples/content-map.json
python3 scripts/inspect_deck.py /tmp/demo/adapted.pptx -o examples/adapted-structure.json
python3 scripts/check_deck.py /tmp/demo/adapted.pptx \
  --spec examples/template-spec.json -o examples/check-report.json
python3 scripts/verify_migration.py /tmp/demo/source.pptx /tmp/demo/adapted.pptx \
  --map examples/content-map.json -o examples/verify-report.json
python3 scripts/make_preview.py examples/adapted-structure.json \
  --html examples/preview.html --svg examples/preview.svg
libreoffice --headless --convert-to pdf --outdir /tmp/demo /tmp/demo/adapted.pptx
```

Observed result (2026-12-11, python-pptx 1.0.2):

- `7 source slides -> 8 adapted slides (1 split)` — the methods
  slide overflowed at the 14 pt floor and split into
  实验方法 + 实验方法（续） instead of shrinking to unreadable type.
- Chart rebuilt native (column, 4 categories, 1 series) at
  4.02×3.02 in; table rebuilt 4×3 cell-for-cell; picture
  letterboxed 4.02×2.68 in with aspect 1.500 preserved.
- `check_deck.py`: **PASS**, 0 issues (2 warnings: title-position
  variance from the title slide; continuation slide has no notes
  by design).
- `verify_migration.py`: **PASS** — 7 titles, 24 body paragraphs,
  7 notes (hash-identical), 1 chart, 1 table, 1 picture,
  figure refs 图1/图2 cited and resolved, 0 missing.
- LibreOffice render: PDF produced, 8 pages.
- `examples/result.json` shows the assembled structured result
  (`status: complete` for this demo run).

All files in `examples/` are text (JSON/HTML/SVG/Markdown) so the
whole migration can be audited without opening a binary deck.
