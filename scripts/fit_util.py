#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Deterministic text-fit estimation shared by both deck-building paths.

The estimator answers one question: does this list of paragraphs fit into
this box at this font size? It deliberately uses a simple, explainable
model (no rendering engine):

  - glyph advance width: CJK chars ~ 1.00 em, ASCII ~ 0.52 em,
    others ~ 0.80 em (empirical averages for common presentation fonts);
  - line height: 1.25 x font size;
  - paragraph spacing: 0.35 x font size between paragraphs;
  - indent per level: 0.30 in.

The model is conservative by ~10% (safety margin is added) so that a
"fits" verdict survives metric differences between PowerPoint and
LibreOffice rendering. Every decision is logged by callers, giving the
"explainable font-size ladder" the task asks for.

Stdlib only.
"""
import unicodedata

EMU_PER_PT = 12700
BODY_LADDER_PT = [20, 18, 16, 14, 12]      # never below 12 pt (readability)
TITLE_LADDER_PT = [32, 28, 24, 20]         # applied when title overflows
LINE_FACTOR = 1.25
PARA_SPACE_FACTOR = 0.35
LEVEL_INDENT_PT = 22.0                     # ~0.30 in per level
SAFETY = 1.10                              # conservative margin


def char_em(ch):
    if ch == "\t":
        return 2.0
    if ord(ch) < 128:
        return 0.52
    if unicodedata.east_asian_width(ch) in ("W", "F"):
        return 1.0
    return 0.8


def text_width_pt(text, size_pt):
    return sum(char_em(c) for c in text) * size_pt


def wrap_lines(text, size_pt, avail_w_pt, indent_pt=0.0):
    """Estimated display line count for one paragraph."""
    usable = max(avail_w_pt - indent_pt, size_pt * 4)
    lines, cur = 1, 0.0
    for ch in text:
        w = char_em(ch) * size_pt
        if ch == "\n":
            lines += 1
            cur = 0.0
            continue
        if cur + w > usable:
            lines += 1
            cur = w
        else:
            cur += w
    return lines


def block_height_pt(paragraphs, size_pt, avail_w_pt):
    """paragraphs: list of (text, level)."""
    h = 0.0
    for text, level in paragraphs:
        indent = LEVEL_INDENT_PT * max(level - 1, 0)
        n = wrap_lines(text, size_pt, avail_w_pt, indent)
        h += n * size_pt * LINE_FACTOR + size_pt * PARA_SPACE_FACTOR
    return h * SAFETY


def choose_size(paragraphs, box_w_pt, box_h_pt, ladder=BODY_LADDER_PT,
                start=None):
    """Return (size_pt or None, report). None means even the smallest
    ladder step does not fit; callers must then move content to notes or
    split the slide, never shrink below the ladder minimum."""
    sizes = list(ladder)
    if start and start in sizes:
        sizes = sizes[sizes.index(start):]
    for sz in sizes:
        need = block_height_pt(paragraphs, sz, box_w_pt)
        if need <= box_h_pt:
            return sz, {"size_pt": sz, "estimated_height_pt": round(need, 1),
                        "box_height_pt": round(box_h_pt, 1),
                        "rule": "first ladder step whose estimated block "
                                "height (x%.2f safety) fits" % SAFETY}
    need = block_height_pt(paragraphs, sizes[-1], box_w_pt)
    return None, {"size_pt": None,
                  "estimated_height_pt": round(need, 1),
                  "box_height_pt": round(box_h_pt, 1),
                  "rule": "no ladder step fits at minimum %d pt" % sizes[-1]}


def title_fits(title, box_w_pt, size_pt, max_lines=2):
    lines = wrap_lines(title, size_pt, box_w_pt)
    return lines <= max_lines, lines
