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

## S435 update — root cause pinned to MS PGothic 10.5pt advance widths

Built the minimal repro (`tools/golden-test/repros/d77a_cellwrap/`,
generator `build_jw_repro.py`): a single 1×1 table holding item J verbatim,
swept by cell width. Oxi vs Word line counts:

| cell tw | Word | Oxi |
|---------|------|-----|
| 9072 | 1 | 1 |
| 8800 | 1 | 1 |
| 8600 | **2** | **1** |
| 8400 | 2 | 2 |

`JW_8600_nomar.docx` (cell margins forced to 0) is the canonical repro:
**Word 2 lines, Oxi 1 line.**

**Margin hypothesis RULED OUT.** The Word↔Oxi flip-point gap is ~200tw,
suspiciously close to the 216tw default cell L/R margins — but the
margin-zero repro *still* disagrees (Word wraps, Oxi doesn't), so it is not
a cell-margin subtraction issue.

**Root cause: Oxi's `com_twips_widths["MS PGothic"]["10.5"]` advance widths
are ~0.2pt/char too narrow vs Word.** J's 42-char body sums to **396.5pt**
in Oxi (9.44pt/char) but Word wraps it at a budget of ~402–412pt
(≈9.6–9.8pt/char) — so Oxi fits one extra char per line. All J chars ARE in
the override (no fallback); `format_size_key(10.5)="10.5"` matches; the
values themselves (from `measure_mspgothic_widths4.py`, 2026-04-24) simply
undershoot Word's true advance by ~0.2pt/char. The existing override comment
even claims it makes this exact カ paragraph wrap to 2 lines — it no longer
does, because the measured widths are marginally short.

**Fix (focused metrics session):** re-measure MS PGothic 10.5pt CJK advance
widths against Word's true rendered advance (the v4 method undershot), update
`com_tw_overrides.json`, verify on `JW_8600_nomar` (must become 2 lines) and
on the full baseline (Phase 1 hold 54/55; d77a pg9 J→L gap → 36; watch for
over-correction re-wrapping other MS PGothic cells — S430 blast-radius rule).
This is a metrics correction, lower-risk than a wrap-algorithm change and
verifiable on the repro.

## S436 CORRECTION — the S435 char-width root cause is FALSIFIED

Direct Word COM GetPoint measurement of MS PGothic 10.5pt advance widths
(consecutive-char x-delta over 15 repeats) shows the override values are
**correct, not narrow**:

| char | Word advance | override | diff |
|------|-------------|----------|------|
| 本 U+672C | 10.500 | 10.500 | 0.000 |
| 利 U+5229 | 10.500 | 10.500 | 0.000 |
| ル U+30EB | 10.500 | 10.500 | 0.000 |
| ー U+30FC | 10.100 | 10.000 | +0.100 |
| ウ U+30A6 | 9.900 | 10.000 | −0.100 |
| ェ U+30A7 | 7.800 | 8.000 | −0.200 |

Errors are ±0.1–0.2pt on a few katakana and roughly cancel — NOT a
systematic ~0.2pt/char undershoot. **S435's "re-measure the widths"
conclusion is wrong; the widths match Word.** (Caught before doing the
wasted metrics re-measurement — S424-style premise check.)

**Real cause is wrap GEOMETRY, not char width.** Per-char x measurement in
`JW_8600_nomar` (cell.Width=430pt, cell-left≈70.9pt, so cell-right≈500.9pt):
Word fits 40 body chars on line 1, last char "ま" ends ≈468pt, and wraps
"す。" to line 2 — i.e. Word's effective line-1 right boundary is ≈468pt,
about **33pt short of the cell-right edge**, while Oxi fits all 42 body chars
on one line. The 33pt right-side reserve (candidates: a cell right inset Word
applies that the margin-zero override didn't remove, the hanging-indent /
tab-stop interaction when the marker カ (8.5pt) overflows the 7pt hanging,
or kinsoku oikomi on the trailing "す。") is the open mechanism.

So: char widths are correct; Oxi's cell line-fit uses ~33pt more right-edge
room than Word. Status downgraded from "root cause known" to "mechanism is
wrap-geometry, exact factor still open." The minimal repro (`JW_8600_nomar`,
Word 2 / Oxi 1) remains valid and is the gate for whatever the real fix is.

**Do NOT re-measure MS PGothic widths** (they are correct). Next: instrument
Oxi's cell wrap right-boundary for this repro and compare to Word's ≈468pt
line-1 limit; bisect inset vs tab vs kinsoku.

## Baseline (unchanged)

Phase 1 54/55 (0.9996); Phase 2 element_iou 0.9687; lib 142/0/6.
