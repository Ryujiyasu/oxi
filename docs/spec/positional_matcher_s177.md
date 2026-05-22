# Positional pagination matcher — S177 deliverable

**Session 177, 2026-05-22** — Option A from S176 (matcher strengthening).
No production code change. Baseline preserved mean_iou 0.9347,
Phase 1 53/55 (text-prefix gate intact).

## Background

S176 documented that `tools/metrics/pagination_diff.py` reports
`score=1.0` for d4d126 and a1d6 despite the IoU diff showing real
per-row drift. Cause: the 12-char text-prefix matcher with ±3-page
search radius collides on the many short repeated paragraphs (□, ○,
empty cells, "別紙のとおり") that d4d126-class docs contain.

S173 reached its (false) "Word keeps paragraphs whole" conclusion by
trusting the text-prefix matcher's report.

## What S177 changed

### 1. `tools/metrics/measure_pagination_oxi.py` — schema extension

`aggregate_dump()` now emits four additional fields per record:

| field            | source                                  |
|------------------|-----------------------------------------|
| `cell_para_idx`  | `LayoutElement.cell_paragraph_index`    |
| `cell_row_idx`   | `LayoutElement.cell_row_index`          |
| `cell_col_idx`   | `LayoutElement.cell_col_index`          |
| `para_idx`       | (was already present)                   |

These were collected by `aggregate_dump`'s internal `groups` dict
key for nested-table disambiguation since Day 33 / R7.32 / R7.44,
but the per-record output dropped them. Now preserved on disk.

Backwards-compatible — existing consumers (`pagination_diff.py`)
ignore the new fields.

### 2. `tools/metrics/pagination_diff_positional.py` — new tool

Walks Word's `Document.Paragraphs(i)` sequence and Oxi's document-order
enumeration of distinct `(para_idx, cell_row, cell_col, cell_para)`
tuples. Pairs them with a sliding-window resync (default window=5)
that handles small drifts where Word and Oxi diverge by one or two
paragraphs.

Filters both sides to non-empty paragraphs before alignment because
Word's `Paragraphs.Count` includes ~50-60% empty paragraphs (empty
cells, end-of-cell markers) that Oxi doesn't enumerate. On d4d126:
Word all=365 → non-empty=153; Oxi all=201 → non-empty=154.

Per-doc metrics emitted:

| metric                  | meaning                                 |
|-------------------------|-----------------------------------------|
| `n_match`               | aligned pairs (after window resync)     |
| `n_word_only`/`n_oxi_only` | drift-discarded items                |
| `n_prefix_ok`           | aligned pairs whose text prefixes agree |
| `n_page_zero`           | aligned pairs on same page              |
| `alignment_confidence`  | `n_page_zero ∩ prefix_ok / n_match`     |
| `y_diff_visual_*`       | per-pair Y delta stats (Oxi - Word)     |

Output:
- `pipeline_data/pagination_diff_positional/<doc_id>.json`
- `pipeline_data/pagination_diff_positional/_summary.json`

Does NOT touch `pipeline_data/pagination_diff/_summary.json` (the
Phase 1 gate file). The positional matcher is a diagnostic, not the
gate.

## Findings on the 55-doc baseline

49 docs (89%) have `alignment_confidence ≥ 0.9`. For those, the
positional matcher's `y_diff_visual_median` is a clean per-paragraph
signal:

| doc          | IoU    | pos_conf | med_dy_vis | matched      |
|--------------|--------|----------|------------|--------------|
| b837808d0555 | 0.7447 | 0.987    | +2.00      | 77/77        |
| d77a58485f16 | 0.7611 | 1.000    | +1.00      | 144/144      |
| b35123fe8efc | 0.7940 | 1.000    | **-6.25**  | 61/61        |
| 7ead52b63f0e | 0.7983 | 1.000    | -4.15      | 12/12        |
| 29dc6e8943fe | 0.8035 | 1.000    | +2.36      | 109/109      |
| e3c545fac7a7 | 0.8108 | 1.000    | -0.75      | 450/450      |
| 31420af1a08f | 0.8190 | 1.000    | -0.73      | 40/40        |
| 191cb5254cb2 | 0.9051 | 1.000    | **-6.57**  | 21/21        |

6 docs (11%) have `alignment_confidence < 0.9` — these are the docs
where the text-prefix matcher was producing misleading numbers:

| doc          | text-prefix matcher | positional matcher          |
|--------------|---------------------|-----------------------------|
| 3a4f9fbe1a83 | score=0.9925 (close to PASS) | conf=0.115, page deltas span -1 to +9 |
| b5f706e9f6ad | **PASS** score=1.0  | conf=0.275, 59 paras 1 page ahead     |
| d4d126dfe1d9 | **PASS** score=1.0  | conf=0.511, 26 paras 1-2 pages behind |
| a1d6e4efa2e7 | **PASS** score=1.0  | conf=0.525, 35 paras 1-2 pages behind |
| ed025cbecffb | score=0.9986 (close to PASS) | conf=0.668, page deltas span -1 to +4 |
| 15076df085f5 | **PASS** score=1.0  | conf=0.853, small text noise          |

The four PASS-but-actually-drifted docs (b5f706, d4d126, a1d6, 15076df)
are exactly where future per-row fixes need to be validated.

## How to use this in S178+

### Signal for an in-flight fix
After applying a per-row layout fix, re-run:
```
cd tools/oxi-gdi-renderer && cargo build --release
cd tools/oxi-dwrite-renderer && cargo build --release
rm -rf pipeline_data/oxi_png/<doc>/ pipeline_data/pagination_oxi/<doc>.json
python tools/metrics/measure_pagination_oxi.py <doc>
python tools/metrics/pagination_diff_positional.py <doc> --verbose
```

For high-conf docs: watch `y_diff_visual_stats.median` move toward 0.
For low-conf docs: watch `alignment_confidence` rise (means fewer
page-off paragraphs and matched text prefixes).

### Identifying which paragraphs to investigate
The `pairs` array in
`pipeline_data/pagination_diff_positional/<doc>.json` carries
`oxi_key = [para_idx, cell_row, cell_col, cell_para]` for every pair.
Filter to pairs with `prefix_ok=true && abs(y_diff_visual) > 3` to
get cause-attributable drift entries.

### Why not promote to merge gate
The text-prefix matcher is the Phase 1 gate (53/55 PASS). Promoting
positional to gate would currently mark 6 additional docs as FAIL,
including 4 that today are silently broken. That's an honest signal
but the gate threshold needs separate calibration (e.g., gate on
`alignment_confidence ≥ 0.7` rather than `score == 1.0`). Defer the
gate-promotion decision until after using positional as a
fix-validation tool for a few sessions.

## Limits / caveats

- **Sliding window = 5** — narrow. Long-distance drifts get carried
  forward and produce visible prefix mismatches; see d4d126
  `prefix_ok=70/137` (51%) — the matcher pairs many positionally but
  text differs because the alignment slipped earlier. The mismatches
  are themselves diagnostic (point at where Oxi adds/skips a
  paragraph relative to Word) but the y-diff stats over those pairs
  are unreliable.
- **Empty-paragraph filter is text-based** — Word paragraphs whose
  Range.Text is just `\r` count as empty. If a paragraph carries
  meaningful layout (border, shading) without text it's silently
  skipped. Likely fine for IoU validation; could matter for visual
  parity work.
- **Word truth file `i` is sequential per `Document.Paragraphs()`
  enumeration** — includes header/footer paragraphs in some Word
  versions. Currently treated identically; no doc in the baseline
  has reported issues from this.

## Pointers

- New: `tools/metrics/pagination_diff_positional.py`
- Extended: `tools/metrics/measure_pagination_oxi.py:101-131` (record schema)
- Outputs: `pipeline_data/pagination_diff_positional/_summary.json`
  and per-doc `*.json` files
- Companion docs: [[d4d126-drift-root-cause-s176]],
  `docs/spec/d4d126_drift_root_cause_s176.md`,
  [[session176-d4d126-phase-a-correction]]

## Recommendation for S178+

1. Use positional matcher as the fix-validation signal for d4d126,
   b837, e3c545, ed025, a1d6, b5f706 — these docs' real drift is
   invisible to the current gate.
2. For each fix session: target one of the high-conf docs whose
   `med_dy_vis` is large (b35123 -6.25, 191cb5 -6.57, 7ead52 -4.15).
   These have a single dominant per-row error that a targeted fix
   should reduce.
3. After two or three sessions of positional-matcher-validated fixes,
   re-evaluate gate promotion (currently text-prefix; could become
   text-prefix OR (positional conf ≥ 0.7 AND |med_dy_vis| ≤ 1)).
