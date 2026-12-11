# Layout mapping rules

How a source slide finds its home in the target template
(implemented in `scripts/adapt_deck.py: choose_layout`).

## 1. Classify the source slide by role, not by layout name alone

| Role | Signals (any) |
|---|---|
| `title` | first slide, or layout name contains "Title Slide" / 标题幻灯片 |
| `section` | layout name contains "section" / 节标题， or title with no body/media |
| `content` | everything else |

Layout names differ across templates and locales, so names are only
one signal; placeholder composition decides the rest.

## 2. Score every target layout by placeholder signature

- **title role**: +5 subtitle placeholder, +3 "title" in name,
  −4 if it has a body placeholder.
- **section role**: +6 "section" in name, +3 title-without-body,
  −2 per body placeholder.
- **content role**: +4 title, +4 at least one body/object
  placeholder, −2 per extra body placeholder, −3 subtitle.

Highest score wins; the score and chosen layout are recorded per
slide in `adapt-report.json` so the mapping is auditable.

## 3. Fallbacks (always recorded as deviations)

1. No title placeholder → title in a safe-area textbox; master art
   and theme are still inherited, placeholder inheritance is not.
2. No body placeholder → safe-area textbox at the same geometry the
   body would have had.
3. Subtitle with nowhere to go → prepended to speaker notes, never
   dropped.
4. Unused empty placeholders are deleted, so "Click to add title"
   prompt text can never render in the export.

## 4. Media slides

Body placeholder is narrowed to 52% of the content width; chart /
table / picture occupies the remaining column inside the safe area.
With no body, media is centred in the full content area. Pictures
are letterboxed (aspect preserved); charts are rebuilt native at
the source aspect, clamped to the media box with a minimum height
from the spec; tables are rebuilt cell-for-cell.
