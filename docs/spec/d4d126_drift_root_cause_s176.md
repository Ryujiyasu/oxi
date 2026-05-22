# d4d126 drift root cause — S176 Phase A correction

**Session 176, 2026-05-22** — corrects S173 hypothesis.
**Status**: investigation only, no code change. Baseline preserved
mean_iou 0.9347, Phase 1 53/55.

## TL;DR

S173 concluded d4d126's bug class is "Oxi splits paragraphs mid-line at
row-split; Word keeps paragraphs whole" — that conclusion was a
**measurement artifact** from the pagination text-prefix matcher. S176
re-checked against `pipeline_data/word_layout_truth/d4d126dfe1d9.json`
and per-page PNG visuals; Word **also** splits paragraph i=247 mid-line
across pages 4-5 (truth: `lines=[{p4 y=748}, {p5 y=73}, {p5 y=348}]`).
A surgical paragraph-aware row-split refactor will not improve d4d126.

The real signature is **accumulated per-row Y drift of ~-4pt** inside
table cells. The "○ 暴力団員…" series at row 22 col 1 in the outer
table lands at Oxi y=659.36 vs Word y=663.75, drifts ~-4pt; subsequent
rows compound.

## What S173 reported vs what S176 measured

### S173 claim
> Row 22 split (pg 4→5): cursor_y=344.06, row_height=434.60,
> row_bottom=778.66, split_y=page_bottom=769.90. Pre-shift first
> overflow text y=757.36, mid-paragraph content '利用して不適切な'
> (continuation of long para). **Word: same row's wi=247 (3-line)
> fits entirely on pg 4 at y=775.75**, then wi=248 (empty) at
> y=73.50 pg 5 + wi=249 content at y=108.

### S176 truth measurement
```
i=247: {"start_page": 4, "start_y": 747.75, "n_lines": 3,
        "lines": [{"page": 4, "y": 748.0, "x_start": 168.0},
                  {"page": 5, "y": 73.0,  "x_start": 168.0},
                  {"page": 5, "y": 348.0, "x_start": -1.0}],
        "text_prefix": "○　統計法令に基づく罰則の適用を受けている者…"}
i=248: {"start_page": 5, "start_y": 73.5, "n_lines": 1,
        "lines": [{"page": 5, "y": 348.0}],
        "text_prefix": ""}
```

i=247 line 1 is on pg 4 (y=748). i=247 line 2 is on pg 5 (y=73). That
is Word **splitting paragraph i=247 mid-line** between pages 4 and 5
— exactly what S173 claimed Word does not do. The `y=348` entries are
artifacts of Information(6) returning the active-end y for multi-line
ranges spanning two pages (the same R30-class measurement caveat
called out in `CLAUDE.md`).

### Source of S173's mistake
`tools/metrics/word_truth_diff.py:56-69` matches Oxi to Word by
**12-char text prefix on same-or-±2 page**. d4d126 has dozens of
short repeated paragraphs (`□`, `○`, "別紙のとおり", "時期 年 月",
empty cells). Once a prefix has multiple candidates within ±2 pages,
the matcher picks the FIRST it finds and reports `delta=0`. Hence
`pipeline_data/pagination_diff/d4d126dfe1d9.json` shows `score=1.0,
n_page_zero=140/140` while actual content is misaligned by line.

## What S176 actually measured

### Per-page content alignment (PNG inspection)
- **pg 1**: aligned (both end at 代理人 table).
- **pg 2**: Oxi ends with cell ④ (利用目的 ④事業の内容); Word ends
  with cell ⑤ (事業の実施期間). Oxi is **~1 cell behind**.
- **pg 3**: Oxi begins with ⑤, then ⑥-content but renders the
  marker as "⑧" (autoNum counter bug). Word pg 3 begins with ⑥.
  By bottom of pg 3 both have caught up to the (2)その他 / 確認 □ /
  (3)成果 region.
- **pg 4**: aligned. Both pages contain section 3 利用場所 / section 4
  利用者の範囲 / 反社条項 ○-paragraphs (Word i=244-247 at y=663.8-747.8,
  Oxi row=22 col=1 cpi=15-18 at y=659.4-743.4 → **-4pt drift in cell**).
- **pg 5-7**: did not exhaustively re-verify; per pagination_diff
  metadata they are within page_count_delta=0.

### Per-row Y drift inside the outer table

Comparing the four ○-paragraphs at the bottom of pg 4:

| word i | Word y | Oxi (row,col,cpi) | Oxi y   | drift |
|--------|--------|-------------------|---------|-------|
| 244    | 663.75 | (22,1,15)         | 659.36  | -4.39 |
| 245    | 705.75 | (22,1,16)         | 701.36  | -4.39 |
| 246    | 720.00 | (22,1,17)         | 715.36  | -4.64 |
| 247    | 747.75 | (22,1,18)         | 743.36  | -4.39 |

Constant **~-4.4pt per row** drift inside this cell. Aligns with the
S135 `tokumei_row_drift_fix` design doc finding (V100 cell-extent
mismatch: Word 20.1pt/row vs Oxi 17.35pt/row → 2.75pt missing per
row, plus the ~1.5pt cell-first-paragraph space_before subtraction
from `mod.rs:6302-6317` per-cell-emit, totalling ~4pt).

### Paragraph count parity

Word `Document.Paragraphs.Count = 365`. Oxi distinct
`(cell_row,cell_col,cell_para,para_idx)` text-bearing groups = 208.
The 157 difference is dominated by empty paragraphs Word reports
(empty cell paragraphs, end-of-cell trailing empty paragraphs) for
which Oxi emits zero text fragments. Not a primary bug source.

## Implications

1. **The S173 "paragraph-aware row-split" refactor is not warranted**
   for d4d126 — Word does the same split Oxi does. A surgical fix at
   `mod.rs:7799-7928` will not move d4d126's IoU.

2. **The dominant drift is the S135 tokumei per-row drift family**.
   d4d126 IoU 0.7618 reflects the compounding of -4.4pt × ~140 cell
   rows. The S135 design doc already identifies the locus
   (`mod.rs:6221-6224`, `mod.rs:6302-6317`) and the bug class
   (space_before subtraction during first-paragraph-in-cell emit).
   S135 work stalled because a clean fix regressed many other docs
   (S56 Fix A: −1.59 SSIM / 115 pages).

3. **Pagination matcher needs strengthening before any d4d126 fix
   can be merge-validated**. As long as text-prefix matching reports
   `score=1.0` for d4d126, both pagination_diff and word_truth_diff
   produce misleading "no change" signals — exactly how S173 reached
   the wrong conclusion. Stable identifiers (Word's `Document.Paragraphs(i)`
   sequence number matched against Oxi's in-order
   `(block_idx, cell_row, cell_col, cell_para)` enumeration) would
   give cause-attributable drift numbers.

4. **The "⑥ renders as ⑧" issue on Oxi pg 3** is an autoNum field
   counter bug, unrelated to row-split or row-drift. Worth filing as
   its own ticket — likely localised to autoNum field rendering, not
   table layout.

## Recommended next steps (for S177+)

### Option A — Pagination matcher strengthening (1-2 sessions)
- Re-author `word_truth_diff.py` (and `pagination_diff.py`) to
  enumerate Oxi by document order using
  `(block_idx, cell_row, cell_col, cell_para)` and align positionally
  with Word's i-sequence rather than text-prefix.
- Re-run on all 55 baseline docs; promote per-doc dy histograms to
  signal-grade. Unlocks d4d126 / e3c545 / b837 fix validation.
- Risk: low. Gain: measurement infra value — every future fix on
  multi-bug docs benefits.

### Option B — Tokumei per-row drift family (S135 unstuck)
- Re-open `docs/design/tokumei_row_drift_fix.md`. Build a 5-row × 3-col
  minimal repro that exhibits exactly the -4pt/row drift.
- The S135 work stalled because broad fixes regressed; an env-gated
  per-context fix (only when cell has no `<w:trHeight>` AND first-para
  has `<w:spacing w:before>`) may avoid the regression.
- Risk: medium (regression precedent in S56). Gain: d4d126 +
  de6e32b + 6514f + a1d6 family (4 docs × ~+0.10 IoU each = +0.008
  mean IoU if achievable).

### Option C — Pivot to mid-tier Phase A
- Pick from 29dc6e (0.80) / ed025 (0.80) / 31420af (0.82) / c7b923
  (0.86). Each represents a smaller bug class; gain ~+0.005-0.015 mean
  IoU per doc. Lower risk than B, no infra dependency.

Recommendation: **Option A first** (1 session) → enables B and C
to be validated faster. d4d126's gain depends on B but B can't be
trusted without A.

## Links

- [[session173_d4d126_phase_b1_vmerge_continuation]] — original
  (now-corrected) S173 finding.
- [[session135-phase2-tokumei-iou-confirmed]] — S135 tokumei design
  doc that already identified the per-row drift family.
- [`docs/design/tokumei_row_drift_fix.md`](docs/design/tokumei_row_drift_fix.md)
  — V100-V112 measurement, root-cause hypothesis at
  `mod.rs:6302-6317`.
- [`tools/metrics/word_truth_diff.py`](tools/metrics/word_truth_diff.py)
  — text-prefix matcher (12-char, ±2 page).
- [`tools/metrics/measure_pagination_oxi.py`](tools/metrics/measure_pagination_oxi.py).
- [`pipeline_data/word_layout_truth/d4d126dfe1d9.json`](pipeline_data/word_layout_truth/d4d126dfe1d9.json)
  — 365 paras, 7 pages.
- [`pipeline_data/element_iou_diff/d4d126dfe1d9.json`](pipeline_data/element_iou_diff/d4d126dfe1d9.json)
  — mean_iou 0.7618, median_dy_table -1.09, frac_iou_high 0.13.
- `CLAUDE.md` §Critical Rules — "Information(3/5/6) needs collapsed
  start range" / "Information(6) is not glyph top". Applies to the
  multi-page-paragraph artifact seen in i=247.
