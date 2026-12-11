# Presentation Template & Layout Adaptation (Skill)

Migrate an academic deck onto a target template for real: inherit
the target master/theme/layouts, write content into matching
placeholders, and move slide size, safe-area margins, type scale,
Latin+East-Asian font pairing, colour mapping, chart/picture
aspect and footer/page numbers together — with overflow
shrink-to-floor then split (never unreadable type), whole-deck
consistency checks, content-loss verification and a render record.

## Quick start

```bash
pip install python-pptx          # only dependency
# optional: LibreOffice for the PDF render check

python3 scripts/inspect_deck.py source.pptx   -o source-structure.json
python3 scripts/extract_spec.py template.pptx -o template-spec.json
python3 scripts/adapt_deck.py source.pptx --template template.pptx \
  -o adapted.pptx --report adapt-report.json --map content-map.json
python3 scripts/check_deck.py adapted.pptx --spec template-spec.json \
  -o check-report.json
python3 scripts/verify_migration.py source.pptx adapted.pptx \
  --map content-map.json -o verify-report.json
libreoffice --headless --convert-to pdf adapted.pptx
```

No template file? `python3 scripts/extract_spec.py --default` gives
a 16:9 spec; `adapt_deck.py --spec spec.json` applies it (recorded
as a deviation: no master to inherit).

Try the bundled demo: `examples/minimal-example.md`.

## Layout of this package

- `SKILL.md` — the skill: triggers, workflow, decision rules,
  exception handling, limits.
- `scripts/` — inspect / extract-spec / adapt / check / verify /
  preview / assemble-result, plus the demo-deck generator and the
  shared text-fit estimator. All plain Python + python-pptx.
- `resources/` — spec JSON Schema, default spec, layout-mapping
  rules, font/colour rules, adaptation checklist.
- `examples/` — text-only artefacts of a real demo migration
  (structure JSON, spec, reports, HTML/SVG preview, result.json).

## Design commitments

1. **Inheritance, not imitation** — output is built from the
   template file; placeholder relationships are inspectable.
2. **Readable or split** — body type never goes below the floor;
   overflow becomes a continuation slide.
3. **Nothing lost, provably** — every source item is accounted for
   in `content-map.json` and verified item by item.
4. **Whole deck, every run** — consistency checks cover all slides,
   and the pipeline is re-runnable end to end.

MIT licensed; see `LICENSE`.
