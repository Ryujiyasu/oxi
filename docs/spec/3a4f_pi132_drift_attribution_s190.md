# 3a4f drift origin — pi=132 empty heading-3 — S190 attribution

**Session 190, 2026-05-22** — accumulated-effect investigation.
No layout change. Baseline preserved.

## Method

Per S189 strategic decision (continue 3a4f, different angle), traced
EVERY paragraph on pg 8 (the k=126 drift page) Word→Oxi side-by-side
to identify exact transitions contributing drift.

## Per-paragraph diff (pg 8)

| wi | pi | Word y | Oxi y | dy | text |
|----|----|--------|-------|------:|------|
| 150-158 | 109-117 | 101.5-245.5 | 99.5-243.5 | **-2.0** | 第42-50条 (regular) |
| 159 | 118 | 263.5 | 261.5 | -2.0 | (empty) |
| 160 | 119 | 288.5 | 279.5 | **-9.0** | **第7章 TOC** |
| 161-167 | 120-126 | 317.5-461.5 | 315.5-459.5 | -2.0 (recover) | 第51-53条 + 例 |
| 168 | 127 | 479.5 | 477.5 | -2.0 | (empty) |
| 169 | 128 | 504.5 | 495.5 | **-9.0** | **第8章 TOC** |
| 170-172 | 129-131 | 533.5-569.5 | 531.5-567.5 | -2.0 (recover) | 第54-56条 |
| **173** | **132** | **586.0** | **585.5** | **-0.5** | **(empty heading-3)** |
| 174 | 133 | 612.5 | 621.5 | **+9.0** ← SIGN FLIP | 第9章 TOC |
| 175 | 134 | 641.5 | 657.5 | +16.0 | 第57条 |
| 176 | 135 | 659.5 | 675.5 | +16.0 | (empty) |
| 177 | 136 | 684.5 | 693.5 | +9.0 | 第10章 TOC |
| 178 | 137 | 713.5 | 729.5 | **+16.0** | 第58条 |
| 179 | (pg 9) | 731.5 | (pg 9) | overflow | **第59条** |

## Key finding: pi=132 paragraph allocation

| paragraph | Word height | Oxi height | Δ |
|-----------|------------:|-----------:|------:|
| pi=118 (empty before 第7章) | 25pt | 18pt | -7pt |
| pi=127 (empty before 第8章) | 25pt | 18pt | -7pt |
| **pi=132 (empty heading-3 before 第9章)** | **26.5pt** | **36pt** | **+9.5pt** |
| pi=135 (empty before 第10章) | 25pt | 18pt | -7pt |

**Only pi=132 over-allocates.** It's the unique heading-3 styled
empty paragraph (`<w:pStyle w:val="3"/>` + bookmarks for TOC anchors).

Oxi dump confirms:
- pi=132: h=36, text_y_off=11.5, fs=10.5
- pi=118/127/135: h=18, text_y_off=2.5, fs=10.5

## Why per-row drift accumulates after pi=132

The +9.5pt over-allocation at pi=132 propagates:
1. **+9.5pt** at pi=132 → pi=133 (第9章) is +9pt below Word (close to expected)
2. Then chapter→body transition adds **+7pt** (per CT_G/H finding from S189)
3. Net **+16pt** by pi=134 (第57条)
4. pi=135 / 136 maintain offset (+16/+9)
5. pi=137 (第58条): +16pt below Word → 第59条 overflows pg 8

## Why CT_G repro showed DIFFERENT behavior

S189's CT_G/H (similar numPr-styled heading-3) showed Oxi treats
the empty heading-3 as **ZERO HEIGHT** (h=0). But 3a4f's pi=132
shows **h=36 (DOUBLE the regular height)**.

Different Oxi behavior in seemingly similar contexts. Possible
triggers in 3a4f vs CT_G:
- 3a4f has bookmarks: `<w:bookmarkStart w:id="92" w:name="_Toc..."/>` × 3
- 3a4f has linked character style `<w:link w:val="30"/>` on heading-3
- 3a4f's heading-3 style cascade may differ
- 3a4f document.xml may have other heading-related declarations

## Strategic value

Bug NOW has:
- Specific paragraph identified (3a4f pi=132)
- Specific anomaly: h=36 vs expected 18 (or Word's 26.5)
- Specific text_y_off anomaly: 11.5 vs regular 2.5
- Concrete +9.5pt drift contribution

But the **Oxi code path** that produces h=36 is still unknown.
S191 needs to instrument layout code to log line_height computation
for this specific paragraph.

## S191+ recommendations

### Option 1: Instrument Oxi's line_height calc
Add env-gated probe to log line_height + components when processing
empty heading-3 paragraphs. Re-run on 3a4f, locate the calc that
yields 36pt.

### Option 2: Bisect CT_G → 3a4f difference
Add bookmarks + linked character style to CT_G one at a time;
re-measure. When h flips from 0 to 36, the trigger is identified.

### Option 3: Direct OOXML modification
Edit a copy of 3a4f to remove bookmarks/links from pi=132 and
re-measure. If h changes, that's the trigger.

## What S190 ships

- `docs/spec/3a4f_pi132_drift_attribution_s190.md` (this writeup)
- Memory note
- No code change. Baseline preserved.

## Pointers

- `pipeline_data/pagination_word/3a4f9fbe1a83.json` — Word per-para data
- `C:/Users/ryuji/AppData/Local/Temp/3a4f_d.json` — Oxi dump (regenerate)
- 3a4f document.xml: pi=132 paragraph offset near "_Toc490569347" bookmark
- Related: [[session186-3a4f-phase-a-findings]],
  [[session187-3a4f-drift-traced-to-14pt-bold]] (correctly falsified),
  [[session188-chapter-title-repro-falsified]],
  [[session189-ct-g-h-numpr-zero-height]]

## Cumulative status

- S178 ship +0.0053
- S179-190 no-ship-layout (12 consecutive)
- 3a4f investigation: 5 sessions, root attributed to pi=132 h=36 anomaly
- Baseline: mean IoU 0.9400, Phase 1 53/55 since fe1fabc
