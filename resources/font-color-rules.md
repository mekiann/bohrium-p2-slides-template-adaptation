# Font & colour rules

## Type scale (spec `type_scale_pt`, defaults)

| Role | Size | Floor |
|---|---|---|
| Title | 32 pt | 24 pt |
| Section title | 36 pt | 24 pt |
| Subtitle | 20 pt | — |
| Body levels 0–3 | 20 / 18 / 16 / 14 pt | **14 pt, never below** |
| Caption | 12 pt | — |
| Footer / page number | 10 pt | — |

Hierarchy is preserved under shrinking: all levels scale by the
same factor, so a level-1 bullet never ends up larger than level-0.
When shrinking would cross the floor, the slide splits instead
(see SKILL.md Step 4). Unreadable type is a defect, not a solution.

## Font pairing

Every run gets both a Latin typeface and an East Asian typeface
(`a:latin` + `a:ea` in the run properties), default
Calibri + Microsoft YaHei. Setting only the Latin face is the
classic cause of Chinese text falling back to a different font at
render time and reflowing the layout. If the target template's
layouts carry explicit fonts, `extract_spec.py` adopts them; the
fallback chain is recorded in the spec.

## Colour mapping

- Titles → spec `primary`; body → `text`; captions/footer →
  `muted`; source runs with a non-neutral colour (emphasis) →
  `accent`, so emphasis survives migration without importing the
  old palette wholesale.
- Text/background contrast must be ≥ 4.5 (WCAG AA);
  `check_deck.py` fails the deck otherwise. A failing template is
  flagged for human review, never silently recoloured.
- Colour is never the only carrier of meaning: emphasis runs keep
  their bold/italic flags as well.
