# S431 — tokumei_08_01 form family: the −81.6pt element_iou signature is a matcher/COM artifact

**Date:** 2026-05-29 · **Type:** finding (no code change) · **Status:** confirmed

## Summary

The largest *convergent* Phase-2 element-IoU signature across the
`tokumei_08_01` form family — `a1d6e4`, `6514f2`, `d4d126`, `de6e32`
(also `b35123`, `87b29ca`: same template, different fill) — was
`dh = oxi_h − word_h ≈ −81.6pt`, appearing ×3 in each doc at page-2
y ≈ 67.5 (`oxi_h ≈ 2.9` vs `word_h ≈ 84.5`). It looked like a shared
structural cell rendered ~82 pt too short.

**It is a measurement artifact, not a layout bug.**

## Evidence

The matched `word_i` 94/95/96 are the **「名称」「年次」「ﾌｧｲﾙ数」
4-cell header row** (each ~14–22 pt tall). `pagination_word` reports
their COM `Information(6)` y as:

```
i=94 y=67.5  名称
i=95 y=67.5  年次
i=96 y=67.5  ﾌｧｲﾙ数
i=97 y=64.0  (empty)   <- backward
i=98 y=70.5  (empty)
```

i.e. same-y across the row, then jumping **backward** — the COM
cell-enumeration artifact (`doc.Paragraphs` walks cells row-major, but
per-paragraph y is not monotonic across a row). `element_iou_diff.py`
computes per-paragraph height as `next_different_y − this_y`; on
non-monotonic y this fabricates `word_h ≈ 84.5` for a ~22 pt header.

`OXI_DUMP_TABLE` confirms Oxi renders this row correctly:
`row=0 … estimate_runs_para 名称/年次/ﾌｧｲﾙ数 max_lh=14.0`, `row_h ≈ 22.73`
≈ Word's real ~22 pt. The “−81.6” is pure matcher garbage.

Same class as the `31420af` multi-col form COM noise (S429) and the
`b5f706` dense-doc matcher mismatch (S417e).

### Not a bug (side observation)

TBL_DUMP shows that header row's cell 0 `content_h = 49.300` but
`row_h = 22.730` (`max_actual_cell_h = 22.760`) — cell 0's tall content
is excluded from the row height. This is correct **vMerge-restart**
behaviour (cell 0 spans down into merged rows; this doc has 26 vMerge),
not a dropped cell.

## Recommendation

The remaining low-IoU **form-table** tail (tokumei family, `31420af`,
`3a4f`) is **metric-noise-bound, not layout-bound**. Chasing these
element_iou numbers is actively harmful — S430 proved a plausible layout
change tuned to such a signal craters a real doc (`b35` 0.92 → 0.45).

The real unblock is **structural cell matching**: align Word ↔ Oxi by
`(table_idx, row_idx, col_idx, para_in_cell)` instead of
`page + text-prefix + nearest-y`, so per-cell height/position is measured
like-to-like. Until that exists, do not treat form-table element_iou
deltas as real; prefer the genuinely-measurable mixed-size line-height
class (`b35`/`d77a`), which needs COM-derived per-line metrics.

## Baseline (unchanged)

Phase 1 54/55 (0.9996), Phase 2 mean_iou 0.9703, lib 142/0/6.
