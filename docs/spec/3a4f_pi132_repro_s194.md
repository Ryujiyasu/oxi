# 3a4f pi=132 reproduced + fix attempt — S194

**Session 194, 2026-05-22** — Bug class corrected + minimal repro
reproduces it + fix attempt reverted. Baseline preserved.

## S193 was wrong — there's NO TOC field

S193 hypothesized 3a4f's drift was from dynamic TOC field expansion.
Wrong. 3a4f's OOXML is entirely static text — the 第N章 ... ページ番号
TOC-looking lines are just static paragraphs with fragmented runs
(each character or small group in its own `<w:r>` with separate rsid).

The 第9章 occurrence I "couldn't find" was simply broken across multiple
`<w:t>` elements, defeating my regex.

## ACTUAL pi=132 OOXML

Found in the gap between 第8章 (offset 121967) and 第13章 (offset 139704):

```xml
<w:p ...>
  <w:pPr>
    <w:ind w:left="210" w:hanging="210"/>
    <w:rPr><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>
  </w:pPr>
</w:p>
```

This is a simple empty paragraph with **inline pPr/rPr sz=28 bold**.
No pStyle="3". No bookmarks. No numbering.

The S190-193 analysis of "empty heading-3 with bookmarks" was for a
DIFFERENT paragraph (probably the actual chapter heading 第9章 in the
body text, not the TOC-section empty separator).

## CT_I/J — minimal repro REPRODUCES bug

Added CT_I/J variants matching the actual 3a4f pattern:

| variant | structure |
|---------|-----------|
| CT_I_inline_sz28_empty | empty inline sz28 bold + 14pt chapter |
| CT_J_inline_sz28_empty_11ch | empty inline sz28 bold + 11pt chapter |

### Measurements (pre-fix)

| variant | Word body→chap | Oxi body→chap | Δ per occurrence |
|---------|---------------:|--------------:|-----------------:|
| CT_I | +43.5pt | **+54pt** | **+10.5pt** |
| CT_J | +36pt | **+54pt** | **+18pt** |

Word allocates 18pt for the empty sz=28 paragraph (1 line).
Oxi allocates **36pt** (2 lines).

### Why Oxi gives 36pt

Grid-snap formula in `mod.rs:6088-6094`:
```rust
(((base + pitch * 0.5) / pitch) + 0.5).floor().max(1.0) * pitch
```

For 14pt MS Mincho empty paragraph:
- natural lh = ascent + descent = 15.576 + 2.549 = 18.125pt
- pitch = 18pt (linePitch=360tw)
- (18.125 + 9) / 18 + 0.5 = 1.507 + 0.5 = 2.007 → floor = 2
- 2 × 18 = **36pt** ← over-allocates

Word allocates 18pt for the same natural height (~0.7% over 1 cell).
Word's snap has a tolerance Oxi doesn't.

## Fix attempt (REVERTED)

Added 0.5pt tolerance to grid snap:
```rust
(((base - 0.5 + pitch * 0.5) / pitch) + 0.5).floor().max(1.0) * pitch
```

Validation:
- **CT_J: PERFECT** (drift 0pt across all paragraphs)
- CT_I: improved but residual -7.5pt (14pt chapter position
  redistribution, separate issue from S188 finding)

55-doc baseline:
- Phase 1: 53/55 unchanged ✓
- Phase 2 mean_iou: 0.9400 → **0.9241 (-0.0159)** ✗
- Only 3a4f changed: 0.7313 → **0.6082 (-0.1231)**

**Single doc regression of -0.12** on the very doc we tried to fix.
The other 50 docs were unaffected (only 3a4f has this specific pattern).

Reverted.

## Why the fix made 3a4f WORSE

The fix reduces Oxi over-allocation by 18pt per empty-sz=28 paragraph.
3a4f has ~5 such paragraphs (one before each chapter TOC line on
TOC pages). Total saved ~90pt across pages.

Expected: Oxi y-positions move closer to Word y → IoU improves.

Observed: IoU drops -0.12. Why?

Hypothesis: Page-break decisions cascade differently. With Oxi rows
becoming 18pt shorter at each empty-sz28 occurrence, content packs
tighter on early pages, pushing later content to EARLIER pages
than Word. The cumulative effect on page assignment hurts IoU more
than the per-paragraph y-improvement helps.

This is the **page-break cascade trap** S173/S180/S183 hit before:
local "correct" fix causes global pagination drift.

## Lessons

1. **Bug REPRODUCED in minimal repro after 9 sessions** — CT_I/J
   conclusively shows the 18pt over-allocation. The path of S186-194
   refined the bug class from "unknown" → "TOC chapter title" →
   "14pt bold line" (falsified) → "heading-3 numPr" (false direction)
   → "TOC field" (false) → "static OOXML empty sz=28 paragraph".

2. **Local fix can globally hurt**: 3a4f IoU dropped because page-break
   cascade is sensitive to per-paragraph height changes.

3. **The grid-snap tolerance approach is too broad** — it affects
   ALL paragraphs whose natural lh > pitch, not just the empty-sz=28
   case.

## Recommended S195+ approach

### Option A: Narrower fix gate
Apply tolerance ONLY when (paragraph is empty AND sz > pitch):
```rust
let empty_oversized = line.fragments.iter().all(|f| f.text.is_empty())
    && para_style.ppr_rpr.font_size > Some(pitch);
let tol = if empty_oversized { 0.5 } else { 0.0 };
```
This limits the change to the specific pattern.

### Option B: Page-break-aware fix
Don't change line_height; instead change how page-break decisions
treat oversized empty paragraphs (allow them to overlap).

### Option C: Accept the bug, document
3a4f's empty sz=28 over-allocation is real but isolated. The
diagnostic suite documented it. Fix attempts cascade — accept.

## What S194 ships

- Extended `tools/metrics/gen_chapter_title_repro.py` with CT_I/J
- `tools/golden-test/repros/chapter_title/CT_I/J.docx`
- `docs/spec/3a4f_pi132_repro_s194.md` (this writeup)
- No code change. Baseline preserved.

## Cumulative

- S178 ship +0.0053
- S179-194 no-ship-layout (16 consecutive)
- 3a4f investigation: 9 sessions — bug FULLY ATTRIBUTED with
  minimal repro, fix mechanism understood, but cascade trap prevents
  clean fix
- Baseline: mean IoU 0.9400, Phase 1 53/55 since fe1fabc

This is the deepest understanding achieved across the investigation.
The next step (narrower fix gate) may or may not work; the cascade
trap is real.
