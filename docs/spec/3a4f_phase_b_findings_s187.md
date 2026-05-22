# 3a4f Phase B — first drift event traced to 14pt bold TOC lines

**Session 187, 2026-05-22** — Phase B investigation continues from
S186. No layout change. Baseline preserved.

## Picked candidate

Per S186 recommendation: **k=126 第59条 (Word pg 8 → Oxi pg 9, +1)**.
Earliest drift event in the doc, isolated, recovers immediately.

## Trace

### Word pg 8 (last 10 paragraphs)

| wi | y | text | font/style |
|----|------:|------|------------|
| 170 | 533.5 | 第54条（退職金の支給） | 11pt regular |
| 171 | 551.5 | 第55条（退職金の額） | 11pt regular |
| 172 | 569.5 | 第56条（退職金の支払方法及び支払時期） | 11pt regular |
| 173 | 586.0 | (empty, pStyle="3" = heading 3) | Arial bold |
| 174 | 612.5 | 第9章　無期労働契約への転換………………………７７ | **sz=28 (14pt) bold MS Mincho** |
| 175 | 641.5 | 第57条（無期労働契約への転換） | 11pt regular |
| 176 | 659.5 | (empty) | |
| 177 | 684.5 | 第10章　安全衛生及び災害補償………………………７９ | **sz=28 (14pt) bold MS Mincho** |
| 178 | 713.5 | 第58条（遵守事項） | 11pt regular |
| 179 | 731.5 | 第59条（健康診断） | 11pt regular |

### Oxi pg 8 (last 8 records)

| pi | y | text |
|----|------:|------|
| 129 | 531.5 | 第54条 |
| 130 | 549.5 | 第55条 |
| 131 | 567.5 | 第56条 |
| 133 | **621.5** | 第9章 |
| 134 | **657.5** | 第57条 |
| 136 | **693.5** | 第10章 |
| 137 | **729.5** | 第58条 |
| — | — | 第59条 **(pushed to pg 9)** |

### Per-paragraph drift

| transition | Word advance | Oxi advance | Δ |
|------------|-------------:|------------:|-----:|
| 第54-55-56 (3 regular lines) | 18+18=36pt | 18+18=36pt | 0 |
| 第56 → 第9章 (via empty wi=173) | 43pt | 54pt | **+11pt** |
| 第9章 → 第57条 (via empty wi=176) | 29pt | 36pt | **+7pt** |
| 第57 → 第10章 | 43pt | 36pt | -7pt |
| 第10章 → 第58 | 29pt | 36pt | +7pt |

Cumulative drift at 第58条: +16pt below Word's position. 第59条
calculated at 729.5+18=747.5 — should fit before pg bottom (770pt),
but Oxi's per-row over-allocation has consumed the budget.

## Root cause hypothesis

**Oxi over-allocates line height for sz=28 (14pt) bold MS Mincho TOC
chapter title lines** by ~7pt per occurrence. With 5 章 transitions
on this page, the cumulative over-allocation pushes 第59条 off the
page.

The empty paragraph wi=173 with `<w:pStyle w:val="3"/>` (heading 3 =
Arial bold + numPr + outlineLvl=2) adds another ~4pt over-allocation
in the same transition.

## Why this matters beyond 3a4f

Per S185 taxonomy:
- Multiple docs have heading-styled paragraphs interleaved with
  body text (the TOC pattern with sz=28 章 titles is common in legal/
  policy docs)
- The over-allocation is per-line, accumulates across pages
- Fix could lift multiple docs

But: per S183/184 lessons, fix must be validated on ≥ 3 real docs +
minimal repro. The over-allocation hypothesis needs COM measurement
on a minimal repro (14pt bold MS Mincho line in isolation) before
attempting any layout code change.

## Recommended S188 approach

### Phase B-2: COM-measure 14pt MS Mincho bold line height

Build minimal repro:
- Doc 1: 5 paragraphs of body text + 1 sz=28 bold MS Mincho line +
  5 more paragraphs of body text
- Doc 2: Same but with 11pt instead of 14pt (control)
- Doc 3: Same with sz=28 but NOT bold (isolate bold effect)
- Doc 4: Same with Arial font (isolate font effect)

Measure each:
- Per-paragraph Word y (Information(6))
- Per-paragraph Oxi y (dump-layout)
- Compute line height for the sz=28 line specifically

If Oxi consistently over-allocates by ~7pt for 14pt bold MS Mincho,
the fix is localized to font metric lookup or line-height calc for
that specific (font, size, bold) tuple.

### Phase C: pre-validate on 3 real docs

Before fix code change:
- Find 3 docs (besides 3a4f) that use 14pt bold MS Mincho lines
- Estimate fix impact per doc using taxonomy / measurement
- Confirm no regression direction (most docs unaffected since
  most don't use 14pt bold lines)

### Phase D: fix

If pre-validation positive, apply env-gated fix to line_height
or font metric calc for the specific case.

## What S187 ships

- `docs/spec/3a4f_phase_b_findings_s187.md` (this doc)
- Memory note
- No code change. Baseline preserved.

## Pointers

- `pipeline_data/pagination_word/3a4f9fbe1a83.json` — Word pg 8 data
- `pipeline_data/pagination_oxi/3a4f9fbe1a83.json` — Oxi pg 8 data
- 3a4f document.xml: 第9章 TOC line at offset 216999, sz=28 bold ind
- 3a4f styles.xml: pStyle="3" (heading 3) = Arial bold + numPr + outlineLvl=2
- Related: [[session186-3a4f-phase-a-findings]],
  [[session185-iou-debt-accounting]],
  [[session178-empty-spacing-hds-ship]] (last clean ship)

## Cumulative status

- S178 ship +0.0053
- S179-187 no-ship-layout
- Diagnostic infra + 3a4f Phase A/B characterizations mature
- Baseline: mean IoU 0.9400, Phase 1 53/55 since fe1fabc

S187 is a continuation of S186's Phase A — the bug is now traced to
a specific font/size/style combination. S188 should build the
minimal repro per the workflow described above.
