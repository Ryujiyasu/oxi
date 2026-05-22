# IoU Debt Accounting — S185 Meta analysis

**Session 185, 2026-05-22** — diagnostic-only session. No layout change.
Baseline preserved (mean IoU 0.9400, Phase 1 53/55).

## Why this analysis exists

S179-184 produced 5 consecutive no-ship-layout sessions. Each
located a real bug class via the diagnostic infra (S177 positional
matcher + S181 RBM matrix + S182 taxonomy), but the fix-design step
hit per-paragraph-class spec-space tangles. Net IoU progress in 6
sessions since S178: +0 (S178 was the last ship at +0.0053).

This analysis quantifies WHERE the remaining gap to Phase 3 target
(mean IoU ≥ 0.99) actually lives, so S186+ can allocate effort to
the highest-ROI targets.

## Method

For each of 51 real baseline docs:
- `iou_debt = (1.0 - mean_iou) × n_matched_paras`
  = total paragraph-pts of IoU gap (i.e., how many full-paragraph
  "units" of IoU are missing). Sums across docs to a total debt.

- Cross-reference with positional matcher conf + med_dy + taxonomy
  features to classify each doc by bug pattern.

## Total IoU debt: 847.89 paragraph-pts

If all 51 docs were at IoU=1.0, total debt = 0. Current state is
847.89 paragraph-pts. To reach mean IoU 0.99 across 51 docs, total
debt must drop to ~168 (= 0.01 × ~16800 total matched paras), a
**80% reduction (= 680 paragraph-pts to close).**

## Top-10 docs by IoU debt

| doc          | iou    | n    | debt  | (share) | class            |
|--------------|--------|-----:|------:|--------:|------------------|
| **3a4f9fbe1a83** | 0.7313 | 1602 | **430.46** | **50.8%** | PG_BREAK_CASCADE |
| **ed025cbecffb** | 0.8327 | 709  | **118.62** | **14.0%** | LOW_CONF         |
| **e3c545fac7a7** | 0.8108 | 449  | **84.95**  | **10.0%** | BODY_NEG_DRIFT   |
| d77a58485f16 | 0.7611 | 144  | 34.40 | 4.1%  | BODY_POS_DRIFT   |
| d4d126dfe1d9 | 0.7618 | 140  | 33.35 | 3.9%  | LOW_CONF         |
| 29dc6e8943fe | 0.8035 | 111  | 21.81 | 2.6%  | CELL_PER_ROW_POS |
| b837808d0555 | 0.7447 | 71   | 18.13 | 2.1%  | BODY_POS_DRIFT   |
| b5f706e9f6ad | 0.9592 | 285  | 11.63 | 1.4%  | PG_BREAK_CASCADE |
| a1d6e4efa2e7 | 0.9215 | 143  | 11.23 | 1.3%  | LOW_CONF         |
| de6e32b5960b | 0.9221 | 142  | 11.06 | 1.3%  | SMALL_DY_OTHER   |

**Top 3 docs = 75% of total debt.** Top 10 = 92%.

## Debt accounting by bug class

| class                | docs | debt   | share |
|----------------------|-----:|-------:|------:|
| PG_BREAK_CASCADE     | 2    | 442.09 | 52.1% |
| LOW_CONF             | 4    | 164.01 | 19.3% |
| BODY_NEG_DRIFT       | 2    | 86.66  | 10.2% |
| BODY_POS_DRIFT       | 2    | 52.53  | 6.2%  |
| CELL_PER_ROW_POS     | 5    | 37.72  | 4.4%  |
| SMALL_DY_OTHER       | 12   | 37.65  | 4.4%  |
| MIXED                | 6    | 15.03  | 1.8%  |
| TBL_ROW_DRIFT_NEG    | 5    | 12.09  | 1.4%  |
| TINY (iou ≥ 0.99)    | 13   | 0.11   | 0.0%  |

## Class definitions

| class | criteria | meaning |
|-------|----------|---------|
| PG_BREAK_CASCADE | pos_conf < 0.5 | Page-break decisions off by N, large cascade |
| LOW_CONF | pos_conf 0.5-0.9 | Matcher can't reliably align — drift direction unknown |
| BODY_NEG_DRIFT | body, med_dy < -0.5 | Body paragraphs Oxi above Word |
| BODY_POS_DRIFT | body, med_dy > +0.5 | Body paragraphs Oxi below Word |
| CELL_PER_ROW_POS | tables + trH + med_dy > +0.5 | Cell rows accumulating +2pt drift |
| TBL_ROW_DRIFT_NEG | tables + trH + med_dy < -0.5 | trH rows under-advancing |
| SMALL_DY_OTHER | conf ≥ 0.9, ¦med_dy¦ < 0.5 | Per-paragraph noise, no dominant signal |
| MIXED | conf ≥ 0.9, mixed signatures | Multiple bug types in same doc |
| TINY | iou ≥ 0.99 | Essentially done |

## Strategic conclusions

### 1. Fix-effort to date has been low-ROI

S180/181/183 targeted CELL_PER_ROW + TBL_ROW_DRIFT (combined 5.8% of
debt). S184 targeted body 0.5pt offset (SMALL_DY_OTHER 4.4%).
**Combined target ≤ 10% of total debt.** Closing them ENTIRELY would
only move mean IoU by ≤ 0.05/51 = +0.001 mean IoU per doc on average,
nowhere near Phase 3 target.

### 2. 3a4f9fbe1a83 is the critical doc

**50.8% of all IoU debt** is in this single doc. Mean IoU 0.73 with
1602 matched paras = 430 debt. Pos_conf = 0.115 (matcher essentially
gives up). Class: PG_BREAK_CASCADE.

Without significantly improving 3a4f, mean IoU mathematically cannot
exceed ~0.95 regardless of what's done elsewhere.

### 3. ed025 + e3c545 are secondary critical docs

Together another 24% of debt (203 pp). ed025 is LOW_CONF (matcher
unreliable). e3c545 is BODY_NEG_DRIFT (n=449, the largest body-drift
doc).

### 4. CELL_PER_ROW family is well-characterized but small

CELL_PER_ROW_POS docs (29dc6e/b35/34140b/bd90b/de6e) total 37 debt =
**4.4%**. Even if S183-style fixes worked cleanly, this is a small
chunk. Worth tackling AFTER the big 3.

### 5. The "essentially done" tier exists

13 docs at IoU ≥ 0.99 (TINY) contribute 0.11 debt total. These don't
need work.

## Recommendations for S186+

### Priority A: 3a4f9fbe1a83 deep-dive

- Build a 3a4f-specific Phase A investigation
- Word/Oxi PNG comparison per-page (manual review of 6 pages)
- Identify the page-break decisions that go wrong
- Build minimal repros for each specific failure mode
- This is the single highest-ROI work available

Estimated impact: closing half of 3a4f's debt = +215 paragraph-pts =
**+0.025 mean IoU** (from 0.94 to 0.965).

### Priority B: e3c545fac7a7 body-neg-drift deep-dive

- BODY_NEG_DRIFT class, n=449 paragraphs
- med_dy = -0.75 (Oxi above Word by 0.75pt average)
- Find the systematic body-paragraph drift source
- Could be related to S184's +0.5pt finding but with opposite sign

Estimated impact: closing 80% = +0.012 mean IoU.

### Priority C: improve matcher for LOW_CONF docs

ed025 + d4d126 + a1d6 + 15076df are LOW_CONF. The matcher can't
align them well, so we can't trust dy direction. Either:
- Improve sliding-window resync to handle these
- Use paraId-based matching when available
- Treat them as a separate problem (per-doc deep-dive)

This unblocks ROI on ~21% of total debt.

### Deprioritize

- CELL_PER_ROW_POS / TBL_ROW_DRIFT_NEG / SMALL_DY_OTHER families:
  collectively ≤ 10% debt, S179-184 history shows they're hard to
  fix without regression. Defer until after Priority A/B.

## What ships

- `tools/metrics/iou_gap_analysis.py` — the analysis script
- `pipeline_data/iou_gap_analysis.json` (gitignored — regenerate)
- `docs/spec/iou_debt_accounting_s185.md` — this writeup
- Memory note

No layout change.

## Pointers

- `tools/metrics/iou_gap_analysis.py` — the script
- `tools/metrics/doc_feature_taxonomy.py` (S182) — feature data
- `tools/metrics/pagination_diff_positional.py` (S177) — pos signals
- Related: [[session184-body-exact-text-y-off-no-ship]],
  [[session182-doc-feature-taxonomy]],
  [[session178-empty-spacing-hds-ship]] (last clean ship)

## Cumulative session status

| session | result | mean IoU | top class targeted |
|---|---|---:|---|
| S178 | **SHIP** +0.0053 | 0.9400 | parser empty-spacing |
| S179 | no-ship | 0.9400 | parser styles symmetric |
| S180 | reverted | 0.9400 | CELL_PER_ROW_POS gate |
| S181 | infra-only | 0.9400 | TBL_ROW_DRIFT_NEG matrix |
| S182 | infra-only | 0.9400 | taxonomy |
| S183 | reverted | 0.9400 | TBL_ROW_DRIFT_NEG fix |
| S184 | mixed-revert | 0.9400 | SMALL_DY_OTHER (0.5pt body) |
| S185 | meta-analysis | 0.9400 | this debt accounting |

Pattern: 7 sessions targeted classes totaling ≤ 11% of debt. **80%
of debt remained untouched.** Pivot to Priority A (3a4f) in S186 is
the structural shift needed.
