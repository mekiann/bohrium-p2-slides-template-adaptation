# Adaptation checklist (per case, before declaring done)

## Inheritance is real
- [ ] Output built from the target template file (master/theme/
      layouts inherited), not recoloured source slides.
- [ ] Every content slide uses a target layout; deviations
      (safe-area textboxes) listed in `adapt-report.json`.
- [ ] No empty placeholder prompt text anywhere.

## Content integrity
- [ ] `verify_migration.py` PASS: titles, every body paragraph,
      notes (hash), chart categories/series, table cells, picture
      count, captions.
- [ ] Figure/table numbers cited in text resolve to captions
      (`figure_refs_unresolved` empty or explained).
- [ ] Numbers/units in text unchanged — migration never edits facts.

## Layout quality
- [ ] `check_deck.py` PASS: bounds, safe area, floor size,
      estimated overflow, page numbers, contrast.
- [ ] No body run below the floor; splits have （续） titles.
- [ ] Pictures letterboxed (aspect preserved), charts native and
      editable, axis/legend text ≥ 12 pt.
- [ ] Footer + page numbers consistent; title position variance
      explained (title/section slides differ legitimately).

## Render & record
- [ ] Real render exported (LibreOffice/PowerPoint PDF or PNG) and
      page count matches; fonts not substituted visibly, no missing
      images, notes on the right slides.
- [ ] `result.json` complete: case_id, status, evidence map,
      render record, metrics, uncertainty, change record.
- [ ] Partial results say so, with the exact limit named.
