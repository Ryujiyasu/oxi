# 3a4f9fbe1a83 Phase A — drift accumulation pattern

**Session 186, 2026-05-22** — Phase A investigation only. No layout
change. Baseline preserved.

## Why this doc matters

Per S185 IoU debt accounting: **3a4f alone = 50.8% of total IoU debt
(430 of 848 paragraph-pts)**. To meaningfully approach Phase 3 target
(mean IoU 0.99), this doc must improve substantially. No other single
doc has more than 14% share.

## Document structure

- **94 pages**, **2407 paragraphs** total (Word truth: 2515)
- **100 tables** (mostly nested — 8 nested under 2 top-level tables)
- 厚生労働省「モデル就業規則」(Model Work Rules) — form-heavy legal
  document with table-formatted 第N条 (Article N) sections
- 58 trH rows, has insideH borders, no explicit tcMar, grid="lines"
- pos_conf = 0.115 (matcher unreliable)
- mean IoU = 0.7313, n_matched=1602

## Page-by-page divergence analysis

Both Word and Oxi report 94 total pages, so no off-by-N at the doc
level. Per-page paragraph counts are similar (typically 20-30 paras
per page on both sides). But CONTENT drifts within the doc.

### Drift accumulation events

Tracking page_delta (oxi_page - word_page) along 200 prefix-matched
pairs (the trustable subset):

| k    | wi   | wp | op | Δ pages | text fragment |
|------|------|---:|---:|--------:|---------------|
|  126 |  179 |  8 |  9 |  **+1** | 第59条（健康診断）|
|  174 |  298 | 14 | 16 |  **+2** | 労働者が以下のいずれかの方法を希望した場合 |
|  291 |  487 | 23 | 27 |  **+4** | 第19条 労働時間 |
|  333 |  559 | 25 | 28 |  **+3** | ２ 業務の都合により会社が必要と認める場合 |
|  380 |  639 | 28 | 28 |  +0 (recover) | 日 |
|  749 | 1219 | 40 | 41 |  +1 | 年次有給休暇等 |
|  949 | 1492 | 50 | 54 |  **+4** | 基本給 |
| 1321 | 2056 | 71 | 77 |  **+6** | 解雇する場合 |
| 1414 | 2191 | 78 | 84 |  **+6** | ただし、無契約期間 |
| 1496 | 2311 | 83 | 91 |  **+8** | 安全衛生教育 |

Distribution (200 prefix_ok pairs):
- 177 pairs at page_delta = 0
- 23 pairs at page_delta ≠ 0 (the drift events)

Most paragraphs stay aligned. Drift is concentrated at SPECIFIC
boundaries — typically the start of a new table-formatted 第N条
section or a salary/leave table.

### Pattern

- Drift starts at +1, accumulates to +8 by mid-late doc
- Net 0 at end (94=94 pages), so reversals must occur (likely
  from text-prefix matcher false-matches reverting cumulative delta
  back to 0 elsewhere)
- **Bug class: page-break cascade across complex table boundaries**
  — same fundamental class as d4d126 (S173-S176)

## Why this is the dominant cost

For 1602 matched pairs with IoU debt 430:
- ~177 well-aligned pairs (low debt each)
- ~1425 pairs with poor IoU (either real Y-drift or matcher
  artifact)
- Debt per misaligned pair: 430 / 1425 ≈ 0.30 paragraph-pt
- That's an average IoU of ~0.70 per misaligned pair

Two possible mechanisms drive this:
- **Real Y-drift**: each drift event shifts ~50 subsequent paragraphs
  by ~1 page (cascade) → many paragraphs at page_delta ≠ 0 → IoU near
  0 for those pairs
- **Matcher artifact**: text-prefix match collides on repeated
  paragraph patterns (第1項、第2項、第N条 etc) → wrong pairs → poor IoU
  for those false matches

Likely both, mixed.

## Recommended S187+ approach

### Priority — pick ONE drift event for deep-dive

**Candidate A (earliest, easiest)**: k=126 at wi=179 = 第59条 (健康診断)
- Word pg 8 → Oxi pg 9 (+1 page)
- Single-paragraph shift, recovers to +0 by next pair
- Smallest scope → easiest to isolate

**Candidate B (largest immediate jump)**: k=174 at wi=298 = メール送信方法
- Word pg 14 → Oxi pg 16 (+2 pages)
- Persists for many subsequent pairs (until k=291 then +4)
- Higher impact if fix generalizes

**Candidate C (deferred)**: k=949 at wi=1492 = 基本給 (salary)
- +4 page jump in salary/wage table
- Likely involves complex nested table

### Phase A — deep dive on chosen candidate

1. Locate paragraph in Oxi/Word truth
2. Identify the OOXML block (paragraph, row, table) it belongs to
3. Compare Word PNG vs Oxi PNG for the page where drift happens
4. Hypothesize specific page-break decision difference
5. Build minimal repro that exhibits the same drift

### Phase B — fix

Per the S179-184 lesson: confirm fix on ≥ 3 real docs (the
"3-doc + minimal-repro" rule) before declaring. For 3a4f-specific
fix, the 3-doc test could be:
- The 3a4f document itself
- Another doc with similar table structure (d4d126 candidates? Need
  taxonomy check)
- The minimal repro

## What S186 ships

- `docs/spec/3a4f_phase_a_findings_s186.md` (this doc)
- Memory note
- No code change. Baseline preserved (mean IoU 0.9400, Phase 1 53/55).

## Pointers

- `pipeline_data/pagination_diff_positional/3a4f9fbe1a83.json` —
  positional pair data
- `pipeline_data/word_layout_truth/3a4f9fbe1a83.json` — Word truth
  (missing? regenerate via tools/metrics/measure_word_full_layout.py)
- `pipeline_data/word_png/3a4f9fbe1a83_001620506/` — Word renders
  (only first 8 pages currently)
- `pipeline_data/oxi_gdi_tmp/3a4f9fbe1a83_001620506_p*.png` — Oxi
  renders (94 pages)
- `pipeline_data/per_page_ssim/word_png/3a4f9fbe1a83_001620506_p{N}/`
  — per-page Word renders (1-94)
- Related: [[session185-iou-debt-accounting]] (why this doc),
  [[session176-d4d126-phase-a-correction]] (similar bug class
  investigated previously)

## Cumulative status

- S178 ship +0.0053
- S179-186 no-ship-layout
- Diagnostic infra: positional matcher + RBM matrix + taxonomy
  + gap analysis + this 3a4f characterization
- Baseline: mean IoU 0.9400, Phase 1 53/55 since fe1fabc

S186 is the structural pivot S185 recommended: stop optimizing the
wrong 11% of debt, focus on the 50% that 3a4f represents.
