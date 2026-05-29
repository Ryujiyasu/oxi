# S434 — d77a page-9 cascade decisively localized to ONE boundary-wrap paragraph (item J)

**Date:** 2026-05-29 · **Type:** finding (no code change) · **Status:** localized; fix needs a minimal repro

## Decisive localization

The d77a `−18.8pt` page-9 cascade (S308 "table 7) cell computes one line less
than Word"; S433 confirmed via the cell matcher) is caused by **exactly one
paragraph** — item **J** (Word paragraph i=138), a CJK list item in the
single-cell box `para_idx=98`, cell (row0,col0), `cell_para_idx=6`.

Measured start-y gaps (= each paragraph's rendered height), Word vs Oxi:

| item | cell_para | Word gap | Oxi gap |
|------|-----------|----------|---------|
| I (i=137) → J | 5→6 | 36.0 (2 lines) | 36.0 (2 lines) ✓ |
| **J (i=138) → L** | **6→7** | **36.0 (2 lines)** | **18.0 (1 line)** ✗ |

I and L wrap to 2 lines in BOTH engines; **only J differs** — Word wraps it
to 2 lines, Oxi fits it on 1. Everything below J on page 9 then rides 18pt
(one line) too high, and the page-10 content inherits the opposite +18pt
residue. This is a **boundary-precision cell-wrap** issue: J's text is just
long enough to overflow Word's line-1 capacity but Oxi's line-1 holds ~1
more character, so it does not wrap.

## J's exact parameters (for the minimal repro)

- text: 43 chars, CJK, ends with `。` (fullwidth period) — kinsoku-relevant
- marker: **TAB** after the list marker (`<w:tab/>`, not a fullwidth space —
  the same cell mixes both marker styles)
- `<w:ind w:leftChars="202" w:left="564" w:hanging="140"/>` (left 28.2pt,
  hanging 7pt)
- font ＭＳ Ｐゴシック (MS PGothic), size inherits 10.5pt
- cell `<w:tcW w:w="9072">` (453.6pt), gridSpan 1, default cell margins
  (108tw L/R), docGrid linePitch=360 (18pt)

Oxi's count_cell_lines DOES subtract the left indent (mod.rs:10296) and
handles hanging (10304), so the estimate path is not obviously ignoring
indent — the discrepancy is at the ~1-character precision level (candidate
causes: 10tw char-width rounding, tab-stop advance width, or trailing-`。`
kinsoku line-end handling differing from Word at the wrap boundary).

## Why no fix shipped here

Cell wrap width/char-advance is the single most blast-radius-heavy layout
path (S402): a change to fit one fewer char per line on J would also re-wrap
I, L, and every other CJK cell paragraph in the corpus — exactly the
regression mode S430 demonstrated (a plausible cell change cratered b35123
0.92→0.45). d77a is also in the Phase-1-sensitive cell-content-height class.
A blind wrap-width change is not safe.

## Next step (focused session)

Build a **minimal repro**: single 1×1 table, `tcW=9072`, one paragraph with
J's exact text + `ind left=564 hanging=140` + tab marker, MS PGothic 10.5pt,
docGrid 360. Render with Oxi and COM-measure Word's line count. With Word as
ground truth on the repro, bisect the ~1-char wrap-width delta (char rounding
vs tab advance vs trailing-`。`), fix under the repro's protection, then
verify the full baseline (Phase 1 must hold 54/55; Phase 2 J→L gap → 36).

## Baseline (unchanged)

Phase 1 54/55 (0.9996); Phase 2 element_iou 0.9687; lib 142/0/6.
