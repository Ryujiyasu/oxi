# S433 — first corpus scan with the structural cell matcher: no unblocked convergent win remains

**Date:** 2026-05-29 · **Type:** finding (no code change) · **Status:** confirmed

## Summary

Applied the S432 cell-aware metric (`cell_iou_diff.py`, which repairs the
S431 element_iou table artifacts) to scan all 51 real hex baseline docs
(excluding the 3a4f multi-cause outlier) for **real** per-element
misalignments — both table cells and body paragraphs, residual dy after the
per-(in_table) median correction, IoU < 0.7.

**Result: every remaining real misalignment cluster maps to an
already-documented hard class. There is no clean, unblocked, convergent
layout bug left to fix.** With reliable cell measurement now in hand, the
plateau that was *suspected* through element_iou's artifacts (S429) is
*confirmed*.

## The clusters and their known causes

Table cells (IoU < 0.7, residual dy):
- **ed025** — 37 cells, dominated by ONE row on page 6 (the (4)販売方法
  区分-table row 3) at −18pt: rows 1&2 render 7pt and 10pt short →
  `finding-cell-content-h-underestimate` class (cell content one line short).
  ed025 is Phase-1-sensitive (S305) and the subject of the 18-session
  S408–S421 chain; touching its row heights risks the Phase-1 PASS.
- **b5f706** — +8/+9 × 12: the −9pt grid-snap line-height issue (S430/S431),
  matcher-noisy (S417e), `finding-cell-content-h-underestimate` class.
- **31420af** — scattered: multi-col form COM noise (S429).
- **de6e32 / d4d126 / b35123** — small clusters, same cell-height class.

Body paragraphs (IoU < 0.7, residual dy):
- **d77a** — −19 × 7, +18 × 3: S308 cascade (table 7) cell computes one line
  fewer than Word → downstream body pulled up). Cell-height class.
- **b837** — +18 × 5: the S397/S429 per-line LRPB break (page-6→7 split one
  line early). **S397-blocked**: the length-filter fix lifts IoU but breaks
  Phase 1 (53→52); needs spec re-derivation, not a filter.
- **ed025** — page-cross (−158) + cascade residue.

## Conclusion

Remaining Phase-2 debt = { cell-content-height underestimate
(ed025/d77a/de6e32/d4d126/b5f706/b35123), b837 S397-LRPB, 3a4f multi-cause,
31420af COM-noise }. All are known, and all are either Phase-1-sensitive
(ed025/d77a) or spec-blocked (b837) or measurement-noise (31420af/3a4f).
Forcing a blanket fix regresses real docs (proven by S430: a plausible
row-height change cratered b35123 0.92→0.45). The genuine path is per-doc
COM-derived line-height-model work (multi-session, the S306–S308 deferral),
not a convergent quick win.

The cell matcher's value here is **negative-result certainty**: it rules out
a hidden easy win, so future sessions should not re-scan for one. The next
constructive step is the S432 v2 (vMerge-aware row-height alignment) to turn
cell_iou into a per-cell sub-gate, then attack one cell-height doc with a
COM-derived per-line rule under that sub-gate's protection.

## Baseline (unchanged)

Phase 1 54/55 (0.9996); Phase 2 element_iou 0.9687 (fresh Word reference,
S432); lib 142/0/6.
