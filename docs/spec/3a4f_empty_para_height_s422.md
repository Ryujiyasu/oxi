# 3a4f — empty-paragraph height model divergence (S422, 2026-05-29)

Continuation of the 3a4f arc (S186-S192). After the ed025 chain resolved
(S408/S419/S421, Phase 1 → 54/55), 3a4f is the LONE remaining Phase 1 fail
(0.9757) AND the largest Phase 2 IoU debt (0.7919, 1602 matched paras).

## Root cause (advances S190's single-para localization)

S190 localized the drift to pi=132 (one empty body paragraph, Oxi h=36 vs
Word 26.5, +9.5pt OVER). S422 shows the problem is SYSTEMIC, not a single
paragraph, and the sign has flipped in places after intervening fixes.

Phase 2 IoU debt breakdown (element_iou_diff/3a4f9fbe1a83.json):
- 1602 matched paras, mean iou_pos = 0.7919.
- **182 paras at iou_pos = 0** (|dy| > h, no Y overlap) — dominate the debt.
- 267 paras < 0.5 IoU; only 483 ≥ 0.99.
- **303 paras with |word_h − oxi_h| > 3pt — ALL on empty paragraphs.**
  149 Oxi-UNDER, 154 Oxi-OVER (not a uniform bias → model divergence).

Oxi empty-para height clusters at **72pt (= 4 × 18pt line)** while Word's
varies widely. Top mismatch signatures (word_h, oxi_h, count):
```
wh=90  oh=72  ×19   (Word 5 lines, Oxi capped 4)
wh=108 oh=72  ×11   (Word 6, Oxi 4)
wh=144.5 oh=72 ×6   (Word 8, Oxi 4)
wh=14  oh=72  ×10   (Word <1 line, Oxi 4 — OVER)
wh=43  oh=36  ×11
wh=29  oh=36  ×14   (OVER)
wh=18  oh=9   ×18   (table empty)
wh=47  oh=54  ×9    (OVER)
```

Interpretation: Oxi's empty-paragraph height computation does NOT match
Word's. Oxi appears to gravitate to 72pt (4 lines) for many multi-line
empty paras, whereas Word allocates the true empty-line count (5/6/8 lines
→ 90/108/144) in some cases and far less (14pt) in others. The cumulative
effect: on pages 11-12 Oxi runs ~53pt higher than Word (dy −17.5 → −53),
pushing content a page earlier (the 39 Phase 1 −1-delta paras), and the
non-uniform per-page residual tanks iou_pos (median_dy is only 0.5, so the
gate's median-offset correction barely helps — the drift is localized, not
global).

## Why no single fix

Both OVER (154) and UNDER (149) mismatches exist across 12+ distinct
(word_h, oxi_h) signatures. There is no toggle: Word's empty-para height
depends on factors Oxi models differently (explicit spacing before/after,
line rules, contextual line count, possibly bookmark/field-only paras).
A fix requires COM-measuring Word's empty-para height determinants across
the signature classes and rebuilding Oxi's empty-para height path to match.

## Matcher-artifact caveat (Phase 1)

The first Phase 1 −1 (word_i=243, page 12→11) is likely a matcher artifact
(ed025 S399 pattern): 243 "採用、異動については…" sits between d0 neighbors
241/245 on the same Word page 12, but matched an Oxi page-11 para with
similar "採用、異動" text (the diff shows word_i=243 oxi_y=740 dy=+584 — a
cross-page mis-pair). The REAL drift is the contiguous run at word_i
1130-1152 (pages 35-36 → 34-35), driven by the accumulated empty-para
under-allocation.

## Next (S423+, focused multi-session)

1. Map diff word_i → body paragraph (account for interspersed tables) so
   the mismatched empty paras can be inspected in the XML.
2. COM-measure Word's height for representative empty paras in each
   signature class (90/72, 108/72, 144/72, 14/72) — what pPr/spacing/line
   settings drive Word's value?
3. Rebuild Oxi's empty-para height computation to match; verify the
   page-11/12 and 35/36 drift closes (Phase 1 → 55/55) and Phase 2 IoU
   rises (3a4f is ~50% of total IoU debt per S185).

No layout change in S422. Baseline preserved: Phase 1 54/55 0.9996,
Phase 2 0.9651, oxidocs-core lib 142/0/6.
