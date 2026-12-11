#!/usr/bin/env python3
"""Text-fit estimation shared by adapt_deck.py and check_deck.py.

PowerPoint does the real layout, but a migration must decide *before*
saving whether a text block fits its new (often smaller) container.
This module estimates rendered height from first principles:

* character advance width: CJK/full-width glyphs ~1.00 em, Latin
  lowercase ~0.50 em, uppercase/digits ~0.62 em, spaces ~0.28 em,
  punctuation ~0.35 em (typical sans metrics, deliberately slightly
  pessimistic so estimates err toward "does not fit");
* greedy line wrapping per paragraph, honouring explicit line breaks;
* line height = font size * line_spacing (default 1.18);
* paragraph space_before/space_after and text-frame insets added.

It is an estimator, not a renderer: callers keep a safety margin
(default 4%) and record every shrink/split decision it drives, so a
human can audit why a font size changed.  No third-party deps.
"""
from __future__ import annotations

import unicodedata


def char_em(ch: str) -> float:
    """Advance width of one character, in em."""
    if ch == " ":
        return 0.28
    if ch == "\t":
        return 1.6
    if unicodedata.east_asian_width(ch) in ("W", "F"):
        return 1.0
    if ch.isupper() or ch.isdigit():
        return 0.62
    if ch in ".,;:!?()'\"|/\\-–—·•":
        return 0.35
    if ch in "iljtfI":
        return 0.32
    if ch in "mwMW":
        return 0.85
    return 0.50


def text_width_pt(text: str, size_pt: float, bold: bool = False) -> float:
    w = sum(char_em(c) for c in text) * size_pt
    return w * 1.04 if bold else w


def wrap_lines(text: str, size_pt: float, width_pt: float,
               bold: bool = False) -> int:
    """Estimated number of rendered lines for one paragraph."""
    if width_pt <= 0:
        return 10 ** 6
    lines = 0
    for hard in text.split("\n"):
        if hard == "":
            lines += 1
            continue
        # Greedy wrap: break at spaces when possible, else mid-token
        # (CJK text has no spaces, so character-level wrap is required).
        cur = 0.0
        count = 1
        token = ""
        tokens: list[str] = []
        for ch in hard:
            if ch == " ":
                tokens.append(token + " ")
                token = ""
            else:
                token += ch
        tokens.append(token)
        for tok in tokens:
            tw = text_width_pt(tok, size_pt, bold)
            if cur > 0 and cur + tw > width_pt:
                count += 1
                cur = 0.0
            if tw > width_pt:  # token longer than the line: hard-wrap it
                extra = int(tw // width_pt)
                count += extra
                cur = tw - extra * width_pt
            else:
                cur += tw
        lines += count
    return lines


def estimate_height_pt(paragraphs, width_pt: float,
                       line_spacing: float = 1.18,
                       inset_top_pt: float = 3.6,
                       inset_bottom_pt: float = 3.6) -> float:
    """paragraphs: iterable of dicts {text, size_pt, bold, level,
    space_before_pt, space_after_pt}.  Indent per level ~0.25 inch."""
    total = inset_top_pt + inset_bottom_pt
    for p in paragraphs:
        size = p.get("size_pt") or 18.0
        avail = width_pt - 7.2 - (p.get("level", 0) * 18.0)  # insets+indent
        n = wrap_lines(p.get("text", ""), size, max(avail, 10.0),
                       p.get("bold", False))
        total += n * size * line_spacing
        total += p.get("space_before_pt", 0.0) + p.get("space_after_pt", 0.0)
    return total


def fits(paragraphs, width_pt: float, height_pt: float,
         safety: float = 1.04, **kw) -> tuple[bool, float]:
    """Return (fits, estimated_height_pt)."""
    est = estimate_height_pt(paragraphs, width_pt, **kw)
    return est * safety <= height_pt, est


def shrink_to_fit(paragraphs, width_pt: float, height_pt: float,
                  floor_pt: float, step_pt: float = 1.0,
                  safety: float = 1.04):
    """Scale all paragraph sizes down (preserving hierarchy ratios)
    until the block fits or the largest size reaches floor_pt.

    Returns (new_paragraphs, scale, fits_bool, est_height_pt).
    Never goes below floor_pt for any paragraph: unreadable type is
    worse than a split slide, so the caller splits instead.
    """
    paras = [dict(p) for p in paragraphs]
    ok, est = fits(paras, width_pt, height_pt, safety)
    if ok:
        return paras, 1.0, True, est
    sizes = [p.get("size_pt") or 18.0 for p in paras]
    base = max(sizes) if sizes else 18.0
    scale = 1.0
    while base * scale > floor_pt:
        scale -= step_pt / base
        trial = []
        for p in paras:
            q = dict(p)
            q["size_pt"] = max(floor_pt, round((p.get("size_pt") or 18.0) * scale, 1))
            trial.append(q)
        ok, est = fits(trial, width_pt, height_pt, safety)
        if ok:
            return trial, scale, True, est
    final = []
    for p in paras:
        q = dict(p)
        q["size_pt"] = max(floor_pt, round((p.get("size_pt") or 18.0) * scale, 1))
        final.append(q)
    ok, est = fits(final, width_pt, height_pt, safety)
    return final, scale, ok, est


def contrast_ratio(hex_fg: str, hex_bg: str) -> float:
    """WCAG 2.x contrast ratio between two RRGGBB colours."""
    def lum(h: str) -> float:
        h = h.lstrip("#")
        rgb = [int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4)]
        rgb = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
               for c in rgb]
        return 0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]
    l1, l2 = sorted((lum(hex_fg), lum(hex_bg)), reverse=True)
    return (l1 + 0.05) / (l2 + 0.05)
