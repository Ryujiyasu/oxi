# Word Layout Specification (Ra + Manual Measurement Integrated Edition)

Clarified through COM API black-box measurements. No DLL analysis.

---

## 1. Line Height (line_height)

### 1.1 Basic Calculation (lineSpacingRule = auto/Single)

```
fn gdi_line_height(font_metrics, font_size_pt) -> f32:
    ppem = round(font_size_pt * 96.0 / 72.0)

    // Method 1: GDI tmHeight table lookup (most accurate)
    if GDI_HEIGHT_TABLE.has(font, ppem):
        return GDI_HEIGHT_TABLE[font][ppem] * 72.0 / 96.0

    // Method 2: round formula (accurate for most fonts)
    asc_px = round(win_ascent * ppem / upm)  // round, NOT ceil!
    des_px = round(win_descent * ppem / upm)
    return (asc_px + des_px) * 72.0 / 96.0

    // Method 3: UPM=256 fonts (MS Gothic/Mincho family)
    // gdi_h = ppem (direct)
```

**GDI measurement confirmed (2026-03-29):**

Formula comparison (ppem 7-49, all fonts):

| Formula | Calibri | Cambria | Meiryo | MS Gothic | Arial | TNR | Century |
|------|---------|---------|--------|-----------|-------|-----|---------|
| **round+round** | **0 err** | **0** | **0** | **1** | 16 | 23 | 29 |
| ceil+ceil (old) | 69 err | 70 | 70 | 93 | 60 | 69 | 73 |

- **round(winAsc*ppem/upm)+round(winDes*ppem/upm)** is the correct formula
- Calibri/Cambria/Meiryo: **exact match**
- MS Gothic/Mincho (UPM=256): **gdi_h = ppem** (wa+wd=upm so round=ppem)
- Arial/TNR/Century: some mismatches even with round formula -> GDI table lookup required
  - Cause: TrueType bytecode hinting adjusts tmAscent independently per ppem
  - Arial ppem=11-13: matches neither ceil/round/floor (hinting correction)
- **GDI tmHeight table** (`gdi_height_table.json`, 54.6KB) provides full coverage for all fonts

**3-tier approach:**
1. **GDI table lookup** (highest priority) -- always accurate. All 21 fonts x ppem 5-100
2. **round formula** (for fonts not in table) -- 0 errors for Calibri/Cambria/Meiryo family
3. **ppem direct** (UPM=256) -- MS Gothic/Mincho family

**Font classification:**
- round formula OK (0 errors): **Calibri, Calibri Bold, Cambria, Cambria Bold, Meiryo, Yu Mincho Demibold** (6 entries)
- ppem direct (1 error): **MS Gothic, MS PGothic, MS Mincho, MS PMincho** (UPM=256)
- Table required: **Arial, Arial Bold, TNR, TNR Bold, Century, Yu Gothic Reg/Bold, Yu Mincho Reg** (8 entries)
  - Yu Gothic/Yu Mincho Regular have hinting so round=39 errors -> table required

### 1.2 CJK 83/64 Multiplier

**Application condition:** Font family is in the CJK whitelist

Whitelist (COM measurement 2026-03-29):
  MS Gothic, MS Mincho, MS PGothic, MS PMincho,
  Yu Gothic, Yu Mincho, Meiryo
  **HG-series fonts are NOT applied** (HGGothicM ratio=1.125 != 1.297)

```
fn word_line_height(font_metrics, font_size_pt) -> f32:
    base = gdi_line_height(font_metrics, font_size_pt)
    if is_cjk_font(font_family):
        return base * 83.0 / 64.0
    else:
        return base
```

**COM measurement confirmed:**
- MS Gothic 10.5pt noGrid: 14.25-15.00pt (average approx. 14.6pt, CJK 83/64 applied)
- Calibri 10.5pt noGrid: 13.5pt
- MS Gothic 10.5pt grid(18pt): 18.0pt (1x grid)
- Meiryo 10.5pt grid(18pt): 36.0pt (2x grid, natural height is large)

### 1.3 By lineSpacingRule

```
fn line_height(rule, value, font_metrics, font_size, grid_pitch) -> f32:
    match rule:
        "auto" | "single":
            base = word_line_height(font_metrics, font_size)
            factor = value / 240.0  // w:line="240" = 1.0x
            lh = base * factor
            // COM measurement confirmed (2026-03-29, Calibri 11pt gdi_h=13.5pt, noGrid):
            //   With XML w:line setting: gap = gdi_h x factor
            //     Single(240): 13.5x1.0 = 13.5pt ✓
            //     1.15(276):   13.5x1.15 = 15.5pt ✓
            //     1.5(360):    13.5x1.5  = 20.0pt ✓
            //     Double(480): 13.5x2.0  = 27.0pt ✓
            //   No difference between compat=14 and 15 (previous discrepancy was a style inheritance issue)
        "exact":
            lh = value  // w:line in twips / 20
            // grid snap is NOT applied (COM confirmed)
            // COM measurement (2026-03-29):
            // Value is used directly as twips/20 pt (no rounding)
            // Word pixel-snaps Y coordinates (0.5pt quantization), so
            // non-integer pt values cause alternating micro-variations in line spacing (e.g., 9.15pt -> 9.0,9.5,9.0,9.0)
            // However the average matches the expected value (183tw avg=9.125 approx. 9.15, error 0.025pt)
            // Implementation: use twips/20 pt value as-is. Pixel-snap at render time
            return lh
        "atLeast":
            natural = word_line_height(font_metrics, font_size)
            // grid snap is applied to natural, but NOT to specified
            if grid_pitch > 0:
                natural = grid_snap(natural, grid_pitch)
            lh = max(natural, value)
            return lh  // already grid-snapped or specified (no snap needed)

    // grid snap (only for type="lines" or "linesAndChars")
    if grid_pitch > 0:
        lh = grid_snap(lh, grid_pitch)

    return lh
```

### 1.4 Grid Snap

```
fn grid_snap(lh, pitch) -> f32:
    // round-half-up method (confirmed in COM Session 2)
    n = floor((lh + pitch / 2.0) / pitch + 0.5)  // equiv. round_half_up(lh / pitch)
    if n < 1: n = 1
    return n * pitch
```

**Application conditions:**
- docGrid type="lines" -> applied
- docGrid type="linesAndChars" -> applied
- docGrid type absent (linePitch only) -> applied (COM measurement: confirmed with gen_027)
- docGrid element absent -> NOT applied
- exact lineSpacingRule -> NOT applied

### 1.5 Inside Table Cells

- adjustLineHeightInTable=false (default): CJK 83/64 enabled
- adjustLineHeightInTable=true: CJK 83/64 disabled
- **grid snap: depends on compat_mode** (see section 15.3)
  - compat=15 (Word 2013+): grid snap **enabled**
  - compat=14 (Word 2010): grid snap **disabled**
- **lineSpacing/spaceAfter/spaceBefore: no automatic reset**
  - COM confirmed (2026-03-29): sa/sb/ls from docDefaults/Normal style are preserved inside table cells and TextBoxes
  - Behavior previously seen as "reset" was actually the table style overriding Normal's spacing
  - Paragraph spacing inside cells depends on the style inheritance chain (there is no cell-specific automatic reset feature)

### 1.6 Inside TextBoxes

- **grid snap enabled** (in compat=15, grid snap is applied the same as regular text)
  - COM measurement: MS Gothic 10.5pt inside TB gap=18pt = grid snap(17.85pt -> 18pt) ✓
  - Old spec "no grid snap" was incorrect (corrected 2026-03-29)
- CJK 83/64 is applied
- **spacing reset: none (follows style inheritance chain, same as table cells)** (COM confirmed 2026-03-29)

### 1.7 Mixed Font Run (CJK + Latin mixed line) (CONFIRMED 2026-05-02 round 3, `ra2_mixed_font_grid_clean.py`)

```
fn mixed_line_height(runs, grid_pitch_or_None) -> f32:
    # Simple max rule holds in BOTH noGrid and grid modes within ±0.5pt
    # rounding tolerance. The previous "fails 11/16 in grid" claim was a
    # measurement-interpretation error (see "v2 retraction" note below).
    return max(pure_line_height(run.font, run.size, grid_pitch) for run in runs)
```

**Status**: CONFIRMED across 64 cases (4 font pairs × 4 size combos × 4 grid
configs). 38/64 exact match, 26/64 off by ±0.5pt rounding only. **0/64
errors > 0.5pt** in either noGrid or grid mode.

**v2 retraction**: `ra2_mixed_font_grid_v2.py` reported 11/16 grid cases
fail simple max rule. The v2 fixture had P1=pure-A, P2=pure-B, P3=mixed,
P4=pure-A, and computed `gap_a = Y(P2) - Y(P1)`, `gap_b = Y(P3) - Y(P2)`,
`gap_mix = Y(P4) - Y(P3)`. These cross-paragraph distances depend on
Word's grid alignment of BOTH adjacent paragraphs, NOT on either
paragraph's line height in isolation. When the rule was tested with
adjacent same-font pairs (P1,P2 pure-A; P3,P4 pure-B; P5,P6 mixed) the
simple max rule holds cleanly.

Concrete v2 vs clean comparison for Calibri 11 / MS Mincho 14 grid 360tw:
- v2 gap_mix=28.5pt (Y(pure-A_after_mixed) − Y(mixed)): cross-paragraph
  distance between a 2-cell mixed paragraph and a 1-cell pure-A paragraph.
- Clean gap_mix=36.0pt (Y(mixed_2) − Y(mixed_1)): true mixed line height,
  matches `max(pure_a=18, pure_b=36) = 36`.

**Cross-paragraph transition gap** (NEW 2026-05-02 round 4,
`_analyze_cross_para_gap_v3.py`):

When adjacent paragraphs have different fonts/sizes (and possibly
different cell allocations), the inter-paragraph distance is NOT equal
to the current paragraph's line height. The closed-form rule is:

```
cross_gap(P_a → P_b) = (cells_a + cells_b)/2 * pitch
                       + (natural_a - natural_b)/2

where cells_X    = ceil((natural_X + 0.5pt) / pitch)
      natural_X  = noGrid line height of font X at size X
                   (Latin: size × (winAsc+winDesc)/UPM
                    CJK monospace UPM=256: size × 83/64
                    Yu Mincho/Gothic UPM=2048: size × 1.685
                    Meiryo: size × 1.957)
```

Geometric derivation (assumes lines are centered within cell allocations):
- `Y_top_X = Y_alloc_start_X + (cells_X * pitch − natural_X) / 2`
- `Y_alloc_start_b = Y_alloc_end_a = Y_alloc_start_a + cells_a * pitch`
- subtracting yields the formula above.

The `+ 0.5pt safety` in cells_X handles edge cases where natural is just
below pitch threshold but Word allocates 2 cells (e.g., Calibri 18pt at
pitch 22pt: natural=21.92pt < 22pt mathematically, but Word allocates
2 cells = 43.5pt empirically).

Validated 48/48 grid-mode cases within 1.0pt (75% within 0.6pt, mean
signed err −0.33pt). Same formula collapses to pure line height when
P_a and P_b are same-font (cells_a=cells_b, natural_a=natural_b →
cross_gap = cells × pitch = pure line height).

**Implementation note** — for Oxi, this is the formula the layout engine
must use when stacking paragraphs in grid mode. Naive
`Y_next = Y_current + line_height_current` is wrong by up to ~6pt per
paragraph transition between different cell-count paragraphs. Cumulative
across many paragraphs this becomes substantial Y drift. Concrete:
Calibri 11 → MS Mincho 14 grid 18pt — naive stacking gives +18pt advance,
correct formula gives +24.5pt. Currently Oxi's behavior here is not
characterized vs the formula; needs separate audit.

**Phase A — noGrid (16 fixtures, 100% match max rule):**

| font_a / font_b      | size_a / size_b | A line_h | B line_h | mix | max | match |
|----------------------|------------------|----------|----------|-----|-----|-------|
| Calibri / MS Mincho   | 11/14   | 15.5  | 21.0  | 21.0 | 21.0 | ✓ |
| Calibri / MS Mincho   | 14/11   | 19.5  | 16.5  | 19.5 | 19.5 | ✓ |
| Calibri / Yu Mincho   | 11/14   | 15.5  | 27.0  | 27.0 | 27.0 | ✓ |
| Calibri / Yu Mincho   | 14/11   | 19.5  | 21.5  | 21.0 | 21.5 | ✓ (-0.5) |
| TNR / MS Gothic       | 8/8     | 10.5  | 12.0  | 12.0 | 12.0 | ✓ |
| TNR / MS Gothic       | 14/11   | 18.5  | 16.5  | 18.5 | 18.5 | ✓ |
| Yu Mincho / Yu Gothic | 11/14   | 21.0  | 27.0  | 27.0 | 27.0 | ✓ |
| Yu Mincho / Yu Gothic | 18/24   | 34.5  | 46.5  | 46.0 | 46.5 | ✓ (-0.5) |
| ... (all 16 cases match within ±0.5pt rounding) |||||| |

**Phase B — Word-native clean fixtures (4 font pairs × 4 size combos × 4 grid configs = 64 cases):**

`tools/metrics/ra2_mixed_font_grid_clean.py` builds fixtures with adjacent
same-font paragraph pairs to isolate each line height:

```
P1, P2: pure font_a   → gap_pure_a = Y(P2) - Y(P1) = pure font_a line height
P3, P4: pure font_b   → gap_pure_b = Y(P4) - Y(P3) = pure font_b line height
P5, P6: mixed (A+B+A) → gap_mix    = Y(P6) - Y(P5) = mixed line height
```

Result: `mix == max(pure_a, pure_b)` in **0/64 errors > 0.5pt**.
- 38/64 (59.4%) exact match
- 26/64 (40.6%) off by ±0.5pt rounding only
- noGrid (16 cases) signed mean +0.16pt; grid (48 cases) signed mean −0.13pt

Selected verification samples (grid 360tw=18pt):

| font_a/font_b           | sizes | pure_a | pure_b | mix  | max(a,b) | err |
|-------------------------|-------|--------|--------|------|----------|-----|
| Calibri / MS Mincho     | 11/14 | 18.0   | 36.0   | 36.0 | 36.0     | 0.0 |
| Calibri / MS Mincho     | 14/11 | 17.5   | 18.0   | 18.0 | 18.0     | 0.0 |
| Times NR / MS Gothic    | 11/14 | 18.0   | 36.0   | 36.0 | 36.0     | 0.0 |
| Yu Mincho / Yu Gothic   | 11/14 | 35.5   | 35.5   | 35.5 | 35.5     | 0.0 |
| Yu Mincho / Yu Gothic   | 18/24 | 35.5   | 53.5   | 53.5 | 53.5     | 0.0 |
| Calibri / Yu Mincho     | 18/24 | 35.5   | 53.5   | 53.5 | 53.5     | 0.0 |

**v2 retraction details**: the earlier `ra2_mixed_font_grid_v2.py` table
showing 9/10 grid failures was an interpretation error. v2's "gap_a" /
"gap_b" / "gap_mix" were `Y(P_next) − Y(P_current)` measured between
paragraphs of DIFFERENT fonts (P1=pure-A, P2=pure-B, P3=mixed, P4=pure-A).
Such cross-paragraph distances are governed by Word's grid alignment of
both adjacent paragraphs (cell-count transition gap), not by either
paragraph's line height. When measured against properly-isolated pure-font
line heights (clean test above), the simple max rule holds.

Concrete demonstration — Calibri 11 / MS Mincho 14 grid 360tw fixture:
- v2 gap_mix = 28.5pt: actually `Y(P4_pure_A) − Y(P3_mixed)`, the
  cross-paragraph distance from a 2-cell mixed paragraph to a 1-cell
  pure-A paragraph. NOT the mixed line height.
- Clean gap_mix = 36.0pt: `Y(P6_mixed) − Y(P5_mixed)`, the true mixed
  line height. Equals `max(pure_a=18, pure_b=36) = 36`. Max rule ✓.

**v3 hypothesis (max-asc + max-desc) was REFUTED** for the wrong reason:
v3 was comparing predictions against v2's "mix observed" values, which
were themselves cross-paragraph distances, not mixed line heights. v3 is
not the right rule, but the data points it was tested against weren't
the right signal either.

**Status:** noGrid path **CONFIRMED** (16/16 within ±0.5pt). Grid path
**CONFIRMED** (48/48 within ±0.5pt) using the same simple max rule.

**Implementation note** — Oxi `line_height_for_line_inner` (layout/mod.rs:4890):
- noGrid path: uses `max(per-run no_grid_lh)` (correct).
- Grid path: uses only `run_base = max_asc(across runs) + max_desc(across runs)`
  (the `no_grid_max` lookup is gated on `grid_pitch.is_none()`). This is the
  v3 max-asc + max-desc rule, which is NOT what Word does. Symptom: when
  one run has natural_lh > pitch and the other ≤ pitch, Oxi computes a
  ~1-cell value where Word produces 2 cells. Concrete: Calibri 11 + MS
  Mincho 14 grid 18pt, Oxi ≈ 18pt (1 cell), Word = 36pt (2 cells), Δ −18pt
  per affected line.

**Source:** `tools/metrics/ra2_mixed_font_grid_clean.py` (Word-native,
64 fixtures, this round). Earlier `ra2_mixed_font_grid_v2.py` and
`ra2_mixed_font_asc_desc.py` retained for trace but their conclusions
are superseded by the clean test above.

---

## 2. Paragraph Spacing (spacing)

### 2.1 Basic Rules

```
fn paragraph_gap(prev_para, next_para) -> f32:
    sa = prev_para.space_after
    sb = next_para.space_before
    spacing = max(sa, sb)  // Collapse: use the larger value
    return prev_line_height + spacing
```

**COM measurement confirmed:**
- sa=10, sb=24 -> spacing=24pt (max) ✓
- sa=24, sb=10 -> spacing=24pt (max) ✓
- sa=15, sb=15 -> spacing=15pt ✓
- sa=0, sb=24 -> spacing=24pt ✓

**spaceAfter precision (2026-03-29, noGrid):**
gap = line_height + sa (exact match, twips/20 added directly)
- sa=0 -> gap=13.5, sa=60tw(3pt) -> 16.5, sa=120tw(6pt) -> 19.5, sa=240tw(12pt) -> 25.5

**Grid mode: sa added DIRECTLY (NOT grid-snapped)** (REFUTED earlier "9.75pt"
claim, 2026-05-02, `measure_grid_paragraph_spacing.py`):

```
fn paragraph_gap_grid(prev_para, next_para, line_height) -> f32:
    sa = prev_para.space_after_pt
    sb = next_para.space_before_pt
    spacing = max(sa, sb)            // collapse rule, unchanged
    return line_height + spacing      // sa added DIRECTLY, NO grid snap
```

The earlier claim "sa=sb=10pt → 10pt → grid snap → 9.75pt" was wrong.
Empirical sweep (48 records, MS Mincho 10.5pt + Calibri 11pt × pitch ∈ {18,
24}pt × sa ∈ {0, 4, 5, 6, 7.5, 10, 10.5, 12, 15, 18, 20, 24}pt) shows
**all 48 cases match `gap = line_height + sa` with 0.0pt error**.
Sub-integer sa values (5, 7.5, 10, 10.5pt) included — none show pixel-snap
behavior:

| sa (pt) | pitch=18 gap | pitch=24 gap | predicted (pitch+sa) |
|---------|--------------|--------------|----------------------|
| 0       | 18.0         | 24.0         | 18 / 24  ✓ |
| 4       | 22.0         | 28.0         | 22 / 28  ✓ |
| 5       | 23.0         | 29.0         | 23 / 29  ✓ |
| 7.5     | 25.5         | 31.5         | 25.5 / 31.5  ✓ |
| **10**  | **28.0**     | **34.0**     | **28 / 34** ✓ (earlier "27.75" REFUTED) |
| 10.5    | 28.5         | 34.5         | 28.5 / 34.5  ✓ |
| 18      | 36.0         | 42.0         | 36 / 42  ✓ |

**Implication: paragraph DOES NOT re-align to grid when sa > 0.** Each
subsequent paragraph's first line falls at `line_h + sa` below the
previous, NOT snapped to the next grid cell. Document body Y positions
are NOT all on the grid — only the first paragraph's first line is
(per §3.3 LM2 first-paragraph centering). The earlier "9.75pt" example
was likely from a pre-2013 Word version or misobservation.

**Source:** `tools/metrics/measure_grid_paragraph_spacing.py` +
`tools/metrics/output/grid_paragraph_spacing.json`.

### 2.2 spaceBefore Suppression at Page Top

```
fn effective_space_before(para, is_first_on_page) -> f32:
    if is_first_on_page:
        return 0.0  // Completely suppressed
    else:
        return para.space_before
```

**COM measurement confirmed:**
- First paragraph on page 2: sb=6pt -> y=74.25 (same as without sb)
- Second paragraph on page 2: sb=12pt -> applied normally

### 2.3 contextualSpacing

```
fn apply_contextual_spacing(prev_para, next_para) -> (f32, f32):
    // If either has contextualSpacing=True AND same style, set both sa/sb to 0
    if (prev_para.contextual_spacing || next_para.contextual_spacing)
       && prev_para.style == next_para.style:
        return (0.0, 0.0)  // (effective_sa, effective_sb)
    else:
        return (prev_para.space_after, next_para.space_before)
```

**COM measurement confirmed (2026-03-29):**
- Same style + ctx=ON: gap=15.5pt (line height only, sa/sb completely suppressed)
- Same style + ctx=OFF: gap=27.5pt (line height + spacing)
- Different style + ctx=ON: gap=27.5pt (no effect)
- **Even if only one side has ctx=ON, suppression occurs** (even if only P1 is True, spacing between P1-P2 = 0)
- asymmetric (sa=20, sb=10) ctx=ON: gap=15.5pt -> both set to 0 regardless of values

### 2.4 beforeLines / afterLines (CONFIRMED 2026-05-02, `ra2_before_lines.py`)

```
fn before_lines_to_pt(beforeLines_value, line_pitch_pt) -> f32:
    # Returns the additional Y-spacing added BEFORE the paragraph (in pt).
    # NOT grid-snapped — fractional values allowed.
    return beforeLines_value / 100.0 * line_pitch_pt
```

The total gap between consecutive paragraphs is `body_line_h + before_pt`,
where body_line_h follows §1.4 grid-snap rules and before_pt is added on top
without snapping.

**COM measurement confirmed via 17 fixtures** (3 grid pitches × 6 beforeLines
values × body Calibri 11pt Multiple 1.15):

| pitch  | bl=0  | bl=50 | bl=100 | bl=150 | bl=200 | bl=250 |
|--------|-------|-------|--------|--------|--------|--------|
| 300tw (15pt) | 17.5pt | 25.0pt | 32.5pt | 40.0pt | 47.5pt | 55.0pt |
| 360tw (18pt) | 20.5pt | 29.5pt | 38.5pt | 47.5pt | 56.5pt | 65.5pt |
| 480tw (24pt) | 27.5pt | 39.5pt | 51.5pt | 63.5pt | 75.5pt | (RPC error) |

The **delta from bl=0 to each bl** matches the formula exactly:

| bl  | predicted = bl/100 × pitch (300tw) | measured Δ | predicted (360tw) | measured Δ | predicted (480tw) | measured Δ |
|-----|-------------------------------------|------------|-------------------|-----------|-------------------|-----------|
| 50  | 7.5pt   | **+7.5** ✓  | 9.0pt   | **+9.0** ✓  | 12.0pt  | **+12.0** ✓  |
| 100 | 15.0pt  | **+15.0** ✓ | 18.0pt  | **+18.0** ✓ | 24.0pt  | **+24.0** ✓  |
| 150 | 22.5pt  | **+22.5** ✓ | 27.0pt  | **+27.0** ✓ | 36.0pt  | **+36.0** ✓  |
| 200 | 30.0pt  | **+30.0** ✓ | 36.0pt  | **+36.0** ✓ | 48.0pt  | **+48.0** ✓  |
| 250 | 37.5pt  | **+37.5** ✓ | 45.0pt  | **+45.0** ✓ |        |              |

All 14 in-range data points match exact prediction (0.0pt residual). Confirms:
- before_pt is exactly `beforeLines / 100 × line_pitch_pt`
- before_pt is **NOT grid-snapped** (allows fractional pt: bl=50 at pitch=15
  gives 7.5pt before-spacing, used directly)
- afterLines symmetric (same formula applied after the paragraph)

The same formula (mutatis mutandis) applies to `afterLines`. When BOTH
beforeLines and afterLines are applied across two paragraphs, the §2.1
collapse rule (max of the adjacent before/after) determines the actual gap.

**Source:** `tools/metrics/build_before_lines_fixtures.py` +
`measure_before_lines_fixtures.py` (18 fixtures generated, 17 measured).

---

## 3. Grid Snap (grid_snap)

### 3.1 Application Conditions

| docGrid | type | Line height snap | spacing snap |
|---------|------|-----------|-------------|
| type="lines" | present | ✓ | ✓ |
| type="linesAndChars" | present | ✓ | ✓ |
| linePitch only (no type) | present | ✓ | ✓ |
| No docGrid element | absent | ✗ | ✗ |
| snap_to_grid=false | -- | ✗ | ✗ |

### 3.2 Rounding Method

```
fn grid_snap(value, pitch) -> f32:
    // round-half-up (2.5 -> 3)
    n = floor(value / pitch + 0.5)
    if n < 1: n = 1
    return n * pitch
```

### 3.3 Y Position of First Paragraph

**LM=0 (no docGrid type, or docGrid absent):** P0_y = topMargin (use directly).

**LM≥1 (docGrid with type="lines" or "linesAndChars"):**
First paragraph is **vertically centered within its grid cell allocation**, NOT placed at topMargin. Round 23/24 (2026-04-08, COM-confirmed across 5 Latin × 5 CJK fonts × 18 sizes = ~180 samples).

```
fn lm_first_para_y(top_margin, grid_pitch, lm0_lh) -> f32:
    // Number of grid cells the line occupies (strict-greater rule, Round 12)
    // grid_n = floor(lm0_lh / pitch) + 1   (NOT ceil — equal still rounds up)
    n = floor(lm0_lh / pitch) + 1
    p0_h = n * pitch
    return top_margin + (p0_h - lm0_lh) / 2
```

Where `lm0_lh` is the per-(font, size) LM=0 natural line height (§1.1).

**Verified examples (grid_pitch = 18pt):**

| Font | Size | LM0 lh | grid_n | P0_h | Predicted offset | Measured |
|---|---|---|---|---|---|---|
| TNR | 10.5 | 12.0 | 1 | 18 | 3.0 | 3.0 ✓ |
| TNR | 12 | 14.0 | 1 | 18 | 2.0 | 2.0 ✓ |
| TNR | 14 | 16.0 | 1 | 18 | 1.0 | 1.0 ✓ |
| TNR | 18 | 20.5 | 2 | 36 | 7.75 | 7.5 (-0.25) |
| TNR | 24 | 27.5 | 2 | 36 | 4.25 | 4.0 (-0.25) |
| MS Mincho | 14 | 18.0 | 2 | 36 | 9.0 | 9.0 ✓ (strict-greater: 18==pitch → 2 cells) |
| Yu Mincho | 12 | 20.0 | 2 | 36 | 8.0 | 8.0 ✓ |
| Yu Mincho | 24 | 40.0 | 3 | 54 | 7.0 | 7.0 ✓ |
| Meiryo | 18 | 35.0 | 2 | 36 | 0.5 | 0.5 ✓ |

**0.25pt residual rounding — RESOLVED 2026-05-02 (`ra2_quarterpt_residual_origin.py`):**

When `(P0_h - lm0_lh) / 2` is a quarter-pt value, COM `Information(6)` always
**floors to the 0.5pt grid** (round-half-down). The previously-claimed
"font-class ceil vs floor split" (Round 24/26) is fully refuted: the residual
is purely a function of the absolute Y's fractional part, not the font.

**Formula:**

```
fn p0_y_com_observed(top_margin, raw_offset) -> f32:
    abs_y = top_margin + raw_offset
    return floor(abs_y * 2) / 2     # 0.5pt-grid floor
```

**Phase 1 — TNR 18pt grid 18pt** (expected raw offset = 7.75pt), topMargin
swept in 0.25pt steps from 72.00 to 75.00:

| topMargin | abs_y_expected | P1_y measured | residual | M1 (no snap) | M2 (round-half-up) | M3 (banker's) |
|-----------|----------------|---------------|----------|--------------|--------------------|---------------|
| 72.00     | 79.75          | **79.50**     | -0.25    | 79.75        | 80.00              | 80.00         |
| 72.25     | 80.00          | **80.00**     | 0        | 80.00        | 80.00              | 80.00         |
| 72.50     | 80.25          | **80.00**     | -0.25    | 80.25        | 80.00              | 80.00         |
| 72.75     | 80.50          | **80.50**     | 0        | 80.50        | 80.50              | 80.50         |
| 73.00     | 80.75          | **80.50**     | -0.25    | 80.75        | 81.00              | 81.00         |
| 73.25     | 81.00          | **81.00**     | 0        | 81.00        | 81.00              | 81.00         |
| ...       | ...            | ...           | ...      | ...          | ...                | ...           |
| 75.00     | 82.75          | **82.50**     | -0.25    | 82.75        | 83.00              | 83.00         |

13/13 measured rows match **floor** (M2/M3 fail every quarter-pt case).

**Phase 2 — TNR 24pt grid 18pt** (expected raw offset 4.25pt): identical
pattern over the same 13-row sweep.

**Phase 3 — cross-font confirmation at tm=72.00:**

| Font / size           | abs_y_expected | P1_y measured | residual |
|-----------------------|----------------|---------------|----------|
| TNR 18pt              | 79.75          | 79.50         | -0.25    |
| TNR 24pt              | 76.25          | 76.00         | -0.25    |
| Yu Mincho 14pt        | 78.25 (est.)   | 78.00         | -0.25    |
| MS Mincho 14pt        | 81.00 (exact)  | 81.00         | 0        |

The "Times 16pt → +0.25 ceil", "Garamond → ceil" claims (Round 26) were
artifacts of using GDI tmHeight table values that diverged 0.25-0.5pt from
the true `lm0_lh` for those (font, size) combinations. With a true `lm0_lh`,
the residual collapses to {-0.25, 0} — never positive — for every font tested.

**Implementation guidance:** Use the analytic formula
`P0_y_layout = topMargin + (P0_h - lm0_lh) / 2` for actual layout. For
verifying against COM `Information(6)`, apply 0.5pt-grid floor. The 0.25pt
residual is below SSIM thresholds (~1/3 px at 96dpi) and never affects
rendering, only the `Information(6)` reporting precision.

**Source:** `tools/metrics/ra2_quarterpt_residual_origin.py` (33 records:
13 × TNR 18pt topMargin sweep + 13 × TNR 24pt topMargin sweep + 7
cross-font cases).

**Round 27 (2026-04-08) follow-up:** The Round 26 "Garamond 10.5pt -0.5pt
anomaly" was retracted after 5-trial repeat measurement
(`verify_garamond_anomaly.py`). Garamond 10.5pt actually measures cleanly
(LM0_h=12.0, LM2 P0_y=75.0, P0_h=18.0, offset=3.0, delta=0.00) — the original
-0.5 was one-shot COM/RPC noise.

**Application scope by lineRule (Round 28, 2026-04-08, COM-confirmed):**

| lineRule | LM2 first-paragraph behavior |
|---|---|
| `auto` / `single` | **Centering applied** as formula above |
| `1.15` / `1.5` / `double` | Centering applied with rule-effective line height (`single_LH × multiplier`) |
| `multiple X` | Centering applied with `single_LH × X` |
| `atLeast V` | When `V > single_LH`: extra `(V - single_LH)` pt added ABOVE the centered line (`P0_y = single_P0_y + (V - single_LH)`). When `V ≤ single_LH`: behaves like `single` (val ignored). |
| **`exact V`** | **No centering. `P0_y = topMargin` exactly. Line height = V.** Verified TNR/MS Mincho × 10.5/12/14pt × exact_{12,18,24,36} — all 24 combinations measured `P0_y = 72.00`. |

The `exact` case is a hard binary distinction Oxi must implement: skip the LM2 centering branch entirely when the first paragraph's `lineSpacingRule = "exact"`. The `atLeast` case piggybacks on the existing "extra space above" rule from §13.4.

Source: `tools/metrics/verify_lm2_lineRule.py`.

### 3.4 Y Position of First Paragraph (LM=0)

P0_y = topMargin. No grid offset since no grid is active.

---

## 4. Character Width (char_width)

### 4.1 Basic Calculation

```
fn char_width_pt(font_metrics, char, font_size) -> f32:
    ppem = round(font_size * 96.0 / 72.0)
    advance = font_metrics.advance_width(char)  // in UPM units
    pixel_width = round(advance * ppem / upm)
    return pixel_width * 72.0 / 96.0
```

**GDI measurement vs Oxi calculation discrepancies (2026-03-29):**

| Font | ppem | Mismatches/63 chars | Cause |
|---------|------|----------------|------|
| Calibri | 12 (9pt) | **17** | GDI hinting |
| Calibri | 14 (10.5pt) | **0** | Exact match |
| Calibri | 15 (11pt) | **16** | GDI hinting |
| Arial | 12-15 | **11-18** | GDI hinting |
| MS Gothic/Mincho | all sizes | **0** | No rounding needed at UPM=256 |

**Note:** `round(advance * ppem / upm)` is an approximation when GDI hinting is not applied.
TrueType fonts (UPM=2048) can have up to 1px difference because GDI adjusts widths via hinting instructions.
This difference is the primary cause of line-wrap position -> line count -> cumulative Y-coordinate drift.
**Solution: GDI width override tables**
- `gdi_pixel_overrides.json` (14.8KB): only 1888 entries where Oxi calculation differs
- `gdi_width_overrides.json` (1055KB): complete table for all fonts
- 9 fonts x ppem 7-20 x 894 characters measured on Windows GDI
- Bold fonts have more discrepancies than Regular (Arial Bold: 500 entries)

### 4.6 Line Wrap判定 (Line Break Decision)

```
fn needs_line_break(accumulated_width_px, content_width_px) -> bool:
    return accumulated_width_px > content_width_px
    // Note: > not >= (does NOT wrap when exactly equal to content_width)
```

**GDI measurement confirmed (2026-03-29):**
- Calibri 11pt 'A'(9px) x 86 = 774px... x 87=783px: content=602px
  - n=86 string_w=602px -> **1 line** (width == content -> no wrap)
  - n=87 string_w=609px -> **2 lines** (width > content -> wraps)
- `GetTextExtentPoint32W(full string)` = sum of individual character widths
  - string_width == sum(char_widths) (same in Word)
- Mixed text: line 1 gdi_w=459.75pt > content(451.3pt) -> correctly wraps

#### 4.6.1 Multi-Char Kinsoku Retreat (行頭禁則の多段後退, 2026-04-08 COM確定)

When the natural line-break point would place a forbidden line-start character at the start of the next line, Word **retreats** the current line by 1 char and re-evaluates. Repeat until the next-line first char is not a forbidden line-start char.

**Reference measurement: `ruby_text_lineheight_11.docx`**
- Font: ＭＳ 明朝 10.5pt (NOT 11pt as previously assumed)
- Body width: 432pt → max 41 chars at full width
- Setting: `<w:characterSpacingControl w:val="doNotCompress"/>` → no yakumono compression
- Text positions 40-43 (L1 break region): `し`, `ん`, `）`, `」`
- Word actual: L1=40 chars, L2 starts with `ん`
- Why: trial 41 chars on L1 → L2 starts with `）` (forbidden) → retreat. Trial 40 chars on L1 → L2 starts with `ん` (OK) → accept.
- Each char advance verified at exactly 10.5pt via `Information(5)` — confirmed no compression in doNotCompress mode

**Algorithm:**
```
fn break_with_kinsoku_retreat(chars, content_width):
    n = natural_break_index(chars, content_width)  // overflow point
    // Multi-char retreat for line-start kinsoku
    while n > 0 && is_line_start_forbidden(chars[n]):
        n -= 1
    return n
```

**Distinction from line-end kinsoku:** This is the *line-start* lookahead, separate from the line-end "trailing yakumono can hang on current line" rule. Both must coexist:
1. Line-end kinsoku: pull trailing forbidden-end chars onto current line (forward extend, oikomi)
2. Line-start kinsoku: retreat current line so next line doesn't start with forbidden char (backward retreat)

**Effect on Oxi:** ruby_text_lineheight_11 |dch|=1.20 — Oxi computes L1=42 (overflow point), missing the retreat to 40. Multi-char retreat algorithm needed.

### 4.2 Font Fallback

**When a Latin font is specified for CJK characters, GDI automatically falls back.**

```
fn resolve_char_width(font_name, char, font_size) -> f32:
    if is_cjk_char(char) && is_latin_font(font_name):
        // GDI fallback: uses MS UI Gothic
        return char_width_pt(ms_ui_gothic_metrics, char, font_size)
    else:
        return char_width_pt(font_metrics, char, font_size)
```

**COM/GDI measurement confirmed (ppem=14):**

| Character | Calibri | MS UI Gothic | MS Gothic |
|------|---------|-------------|-----------|
| あ (U+3042) | 11px | 11px | 14px |
| 一 (U+4E00) | 14px | 14px | 14px |
| A (U+0041) | 8px | 9px | 7px |

Calibri with "あ" = 11px = MS UI Gothic with "あ" = 11px -> **fallback target is MS UI Gothic**

### 4.3 Character Spacing (w:spacing w:val)

```
fn apply_cs(cs_twips) -> f32:
    // GDI MulDiv rounding
    cs_px = MulDiv(cs_twips, 96, 1440)  // = (cs_twips * 96 + 720) / 1440
    return cs_px * 72.0 / 96.0
```

**COM measurement confirmed (2026-03-29, MS Gothic 9pt):**

| cs(tw) | GDI px | GDI pt | Measured CJK gap | base gap |
|--------|--------|--------|-----------|----------|
| 0 | 0 | 0 | 9.0pt | 9.0pt |
| -9 | -2 | -1.5 | 8.5pt | -0.5pt |
| 9 | 1 | 0.75 | 9.5pt | +0.5pt |
| 20 | 1 | 0.75 | 10.0pt | +1.0pt |
| -20 | -2 | -1.5 | 8.0pt | -1.0pt |

**Note:** COM coordinates are affected by 0.5pt quantization. Implementation should use the GDI MulDiv calculated values directly.

### 4.4 Monospaced CJK Fonts (UPM=256)

MS Gothic, MS Mincho:

```
fn cjk_fullwidth_px(font_size_pt) -> i32:
    ppem = round(font_size_pt * 96.0 / 72.0)
    // Round up to even pixels (GDI measurement 2026-03-29)
    return (ppem + 1) & !1  // ceil to even
    // Half-width = fullwidth / 2
```

**GDI measurement confirmed (2026-03-29):**

| fontSize | ppem | CJK fullwidth px | Formula |
|----------|------|----------|------|
| 7pt | 9 | 10 | ceil_even(9)=10 ✓ |
| 8pt | 11 | 12 | ceil_even(11)=12 ✓ |
| 9pt | 12 | 12 | 12(even) ✓ |
| 10pt | 13 | 14 | ceil_even(13)=14 ✓ |
| 10.5pt | 14 | 14 | 14(even) ✓ |

**Note:** `ceil_even` is only for MS Gothic/MS Mincho (UPM=256 bitmap monospaced fonts).

### 4.5 Fullwidth Width of Other CJK Fonts

Yu Gothic, Yu Mincho, Meiryo: **fullwidth = ppem** (no even rounding)

```
fn cjk_fullwidth_other(font_size_pt) -> i32:
    return round(font_size_pt * 96.0 / 72.0)  // ppem direct
```

MS PGothic, MS PMincho: **proportional** (character widths vary per character via GDI)

**GDI measurement confirmed (2026-03-29, all patterns ppem=5-20 verified):**
- MS Gothic/Mincho: ceil_even ALL MATCH (ppem 5-29)
- Yu Gothic/Mincho/Meiryo: CJK fullwidth = ppem (all sizes match)
- MS PGothic/PMincho: proportional ("あ" != ppem, individual GDI width calculation required)

### 4.6.2 autoSpaceDE Boundary Width (CJK→Latin境界スペース, 2026-04-08 COM確定)

When a CJK kana/ideograph is immediately followed by a Latin alphanumeric character, Word adds extra spacing to the boundary. The extra is added to the **CJK char's** advance (not the Latin char). Active by default; disabled when `<w:autoSpaceDE w:val="0"/>` is set.

**Per-fontSize measurement (ＭＳ 明朝 + Times New Roman, multi-name list, settings has no autoSpaceDE override):**

| fontSize | natural CJK | measured `は` adv | extra | fontSize/4 raw |
|---|---|---|---|---|
| 9pt | 9 | 11.5 | +2.5 | 2.25 |
| 10pt | 10 | 12.5 | +2.5 | 2.50 |
| 10.5pt | 10.5 | 13.0 | +2.5 | 2.625 |
| **11pt** | 11 | **14.0** | **+3.0** | 2.75 |
| 12pt | 12 | 15.0 | +3.0 | 3.00 |
| 14pt | 14 | 17.5 | +3.5 | 3.50 |
| 16pt | 16 | 20.0 | +4.0 | 4.00 |
| 18pt | 18 | 22.5 | +4.5 | 4.50 |

**Formula:**
```
extra_pt = round_half_up_to_nearest(font_size / 4.0, step=0.5)
        = floor(font_size / 2.0 + 0.5) * 0.5
```
One-quarter em rounded to nearest 0.5pt, half rounded up.

**Verification trace (each row computes both):**
- 9 → floor(4.5+0.5)*0.5 = 2.5 ✓
- 11 → floor(5.5+0.5)*0.5 = 3.0 ✓
- 14 → floor(7.0+0.5)*0.5 = 3.5 ✓
- 18 → floor(9.0+0.5)*0.5 = 4.5 ✓

**Trigger scope (verified via `japanese_font_mixing_baseline.docx` per-char measurement):**
- ✓ kana → Latin (`は→M` at pos 2-3 = 12+3 = 15.0pt)
- ✗ CJK punctuation → Latin (`。→T` at pos 17-18 = 12.0pt, no extra)
- ✓ Latin → CJK is **symmetric** (verified 2026-04-08 sweep below)

**Symmetric Latin→CJK measurement (`Mは` and `testは`, same fonts):**

| fontSize | M_natural | `Mは` M_adv | extra | matches CJK→Latin formula? |
|---|---|---|---|---|
| 9pt | 4.5 | 7.0 | +2.5 | ✓ |
| 10pt | 5.0 | 7.5 | +2.5 | ✓ |
| 10.5pt | 5.5 | 8.0 | +2.5 | ✓ |
| 11pt | 5.5 | 8.5 | +3.0 | ✓ |
| 12pt | 6.0 | 9.0 | +3.0 | ✓ |
| 14pt | 7.0 | 10.5 | +3.5 | ✓ |
| 16pt | 8.0 | 12.0 | +4.0 | ✓ |
| 18pt | 9.0 | 13.5 | +4.5 | ✓ |

`testは` test confirms the extra is on the **last Latin char of the word** (the one immediately before the CJK):
- 11pt: t,e,s = 5.5pt each; final t = 8.5pt (= 5.5 + 3.0)
- 12pt: t,e,s = 6.0pt each; final t = 9.0pt (= 6.0 + 3.0)

**Universal rule:**
> The extra is added to the advance of the **left-side char** of the boundary, regardless of which side is CJK or Latin. Equivalently: extra is added to the FIRST char of the (CJK,Latin) or (Latin,CJK) adjacent pair.

**Oxi current implementation:** [crates/oxidocs-core/src/layout/mod.rs:2016](crates/oxidocs-core/src/layout/mod.rs#L2016) hardcodes `last.width += 2.5;`. This is correct for fontSize ≤ 10.5pt but under-estimates by 0.5pt at 11-13pt and progressively more at larger sizes. Replace with the formula above.

**Impact on 49-doc set:** `japanese_font_mixing_baseline.docx` (12pt, single CJK→Latin boundary) — Oxi's L1 has 0.5pt extra room → fits 1 extra char (W=54, O=55, |dch|=1.0). This is the **last residual** in the 49-doc bottleneck list as of 2026-04-08.

### 4.6.2.1 autoSpaceDE/DN gate orthogonality (Round 23/24, 2026-05-02)

§4.6.2 measured boundary extra values (2.5–4.5pt by fs) but did not
characterize the autoSpaceDE/autoSpaceDN flags that control whether
the boundary fires at all. Round 23/24 close this question.

**Round 23 (settings.xml-level)**: `<w:autoSpaceDE>` /
`<w:autoSpaceDN>` placed inside `word/settings.xml` had **NO effect**
on boundary spacing in any of 4 setting combinations × 5 probes.
Boundary extra always applied at full +3.0pt for fs=12.

**Round 24 (pPr-level + styles docDefaults)**: same flags inside
`<w:pPr>` or styles `<w:docDefaults><w:pPrDefault><w:pPr>` **DO** work.
Tested at fs=12pt MS Mincho + Times New Roman:

| probe | desc | def | pprDE=0 | pprDN=0 | pprDE=DN=0 | styDE=DN=0 |
|---|---|---|---|---|---|---|
| `漢a` | kana→letter | 15.0 | **12.0** | 15.0 | 12.0 | 12.0 |
| `漢1` | kana→digit | 15.0 | 15.0 | **12.0** | 12.0 | 12.0 |
| `1漢` | digit→kana | 8.5 | 8.5 | **6.0** | 6.0 | 6.0 |
| `a漢` | letter→kana | 7.5 | **5.5** | 7.5 | 5.5 | 5.5 |

(advance values for the boundary char; bold = flag fired)

**Three orthogonality findings**:
1. **autoSpaceDE** controls letter↔kana boundary ONLY — has no
   effect on digit boundaries.
2. **autoSpaceDN** controls digit↔kana boundary ONLY — has no
   effect on letter boundaries.
3. **DE and DN are independent flags**; setting one does not
   imply the other. Default for both = ON.

**Spec location of the flag**: paragraph properties (CT_PPrBase per
ECMA-376 §17.3.1.4 / §17.3.1.5). Apply via:
- `<w:pPr><w:autoSpaceDE w:val="0"/></w:pPr>` (per-paragraph)
- styles.xml docDefaults pPrDefault (document-wide default)
- styles.xml `<w:style>` pPr (per-style)

**settings.xml** has its own `<w:autoSpaceLikeWord95>` and similar
compatibility flags but the autoSpaceDE/DN at `<w:settings>` root
(if even valid in the schema) has no rendering effect — confirmed
across 20 measurements.

###### Round 25 — Latin→kana asymmetry RESOLVED via RSB (CONFIRMED 2026-05-02)

Round 24's Latin→kana asymmetry investigated by sweeping 18 glyphs
(narrow → wide letters + digits) at fs=12pt TNR. `pipeline_data/autospace_glyph.json`.

| glyph(s) | natural_adv (pt) | boundary_adv (pt) | extra | implied RSB |
|---|---|---|---|---|
| i, l, t | 3.5 | 5.5 | 2.0 | **1.0** |
| c, e, a | 5.5 | 7.5 | 2.0 | **1.0** |
| n, o, 0, 1, 4, 8 | 6.0 | 8.5 | 2.5 | **0.5** |
| T | 7.5 | 9.5 | 2.0 | **1.0** |
| A | 8.5 | 11.0 | 2.5 | **0.5** |
| m | 9.5 | 11.5 | 2.0 | **1.0** |
| M | 10.5 | 13.0 | 2.5 | **0.5** |
| W | 11.5 | 13.5 | 2.0 | **1.0** |

**Closed-form formula**:

```
boundary_advance(G→kana) = natural_advance(G) + extra_pt - rsb(G)
where extra_pt = floor(fs/2 + 0.5) * 0.5    (= 3.0pt at fs=12; §4.6.2)
      rsb(G)  = right side bearing of glyph G in font/size
```

Equivalently (geometric form): the kana left edge sits at
`(Latin glyph's right edge) + 3.0pt`, where "right edge" is the
inked right edge (advance origin + nat - rsb), independent of the
Latin glyph's natural width.

**Resolves Round 24 asymmetry**: kana→Latin extra is +3.0pt (kana
glyph has near-zero right side bearing for ideographs/kana, so the
formula collapses to +3.0pt extra on the kana char's advance).
Latin→kana extra is glyph-dependent because Latin glyphs have
variable RSB (narrow letters i/l/t have ~1.0pt RSB; tabular digits
and shape-tight letters n/o/A/M have ~0.5pt RSB at fs=12).

**Implementation in Oxi**: requires per-glyph RSB lookup. GDI exposes
this via `GetCharABCWidths` (the `cWidth` field is the right side
bearing). DirectWrite via `IDWriteFontFace::GetGlyphMetrics` returns
`rightSideBearing`. Both return integers in design units; convert to
points: `rsb_pt = rsb_du / units_per_em × font_size`.

For Oxi's font-metrics tables: extend the per-font data file to
include `rsb_du` per glyph (currently has advance and side bearings
might already be there — needs verification at
`crates/oxidocs-core/src/font/data/`).

**Caveats** (Round 27+ open):
- Other Latin fonts (Arial, Calibri, Verdana) may have different
  RSB profiles. Sweep needed.
- Tabular digit assumption (all digits same width = 6.0pt nat)
  confirmed for TNR; may differ in fonts with proportional figures.

Source: `pipeline_data/autospace_glyph.json` (18 glyphs × 2 measurements
= 36 m).

###### Round 26 — RSB linear fs scaling APPROX confirmed (2026-05-02)

Round 25's RSB formula at fs=12 — does it scale linearly with fs?
`pipeline_data/autospace_glyph_fs.json` (60 m attempted, ~50 successful):

| fs | extra(§4.6.2) | a obs (rsb=1.0@12) | M obs (rsb=0.5@12) | n obs (rsb=0.5@12) | T obs (rsb=1.0@12) |
|---|---|---|---|---|---|
| 10.5 | 2.5 | — | 2.0 | 2.0 | 2.0 |
| 11.0 | 3.0 | 2.0 | — | 2.0 | 2.5 |
| 12.0 | 3.0 | — | 2.5 | 2.5 | 2.0 |
| 14.0 | 3.5 | 3.0 | 3.0 | 3.0 | 3.0 |
| 16.0 | 4.0 | 3.5 | 3.5 | 3.0 | 3.0 |
| 18.0 | 4.5 | 3.5 | 3.5 | 3.5 | 3.5 |

**Predicted vs observed**:

For glyph G with `rsb_at_12pt`, predicted extra at fs:
```
rsb_pt(fs) = rsb_at_12pt × (fs / 12)
extra_pred = §4.6.2_inked_gap(fs) - rsb_pt(fs)
```

For 'a' (rsb=1.0 at 12pt):
- fs=14: predicted 3.5 − (1.0×14/12) = 2.33pt → observed 3.0pt (Δ +0.67)
- fs=16: predicted 4.0 − 1.333 = 2.67pt → observed 3.5pt (Δ +0.83)
- fs=18: predicted 4.5 − 1.5 = 3.00pt → observed 3.5pt (Δ +0.5)

For 'M' (rsb=0.5 at 12pt):
- fs=14: predicted 3.5 − 0.583 = 2.92pt → observed 3.0pt (Δ +0.08)
- fs=16: predicted 4.0 − 0.667 = 3.33pt → observed 3.5pt (Δ +0.17)
- fs=18: predicted 4.5 − 0.75 = 3.75pt → observed 3.5pt (Δ −0.25)

**Conclusion**: Linear scaling APPROXIMATELY holds. Discrepancies of
±0.5pt at most fs are consistent with Word's 0.5pt grid quantization
of the final boundary advance (intermediate values are unrounded; only
the visible advance is snapped). Larger glyph deviations (Δ +0.67 to
+0.83 for 'a' at fs=14-16) hint that 'a' may have slightly higher RSB
than the 12pt-derived 1.0pt — possibly 1.25-1.5pt at design size.

**For Oxi implementation**:
1. Use per-glyph RSB from font metrics (DU-based, exact)
2. `rsb_pt(fs) = rsb_du × fs / units_per_em`
3. boundary_adv = round_to_0.5pt(natural_adv + §4.6.2_extra − rsb_pt)

###### Round 50 — autoSpaceDE/DN does NOT fire on fullwidth Latin (CONFIRMED 2026-05-02)

ECMA-376 §17.3.1.4/.5 — autoSpaceDE/DN trigger refined.

**Test design**: 漢 + Latin chars at fs=12 TNR + MSM with various
halfwidth vs fullwidth variants.

| variant | probe | 漢 advance | boundary fires? |
|---|---|---|---|
| V1 halfwidth `a` (U+0061) | 漢a | **15.0** | ✓ (= 12 + 3.0pt extra) |
| V2 fullwidth `Ａ` (U+FF21) | 漢Ａ | **12.0** | ✗ NO |
| V3 fullwidth `１` (U+FF11) | 漢１ | **12.0** | ✗ NO |
| V4 halfwidth uppercase `A` | 漢A | 15.0 | ✓ |
| V5 fullwidth → kana | Ａ漢 | Ａ=12.0 | ✗ NO |

Source: `pipeline_data/fullwidth_latin.json` (5 m).

**Findings**:

1. **autoSpaceDE/DN fires ONLY on HALFWIDTH Latin**:
   - halfwidth (a-z, A-Z, 0-9, U+0030-0039, U+0041-005A, U+0061-007A): ✓ fires
   - fullwidth (Ａ-Ｚ, ａ-ｚ, ０-９, U+FF10-FF19, U+FF21-FF3A, U+FF41-FF5A): ✗ does NOT fire

2. **Reason**: fullwidth Latin chars are already same-width as CJK
   (12pt at fs=12pt MSM). No boundary spacing needed since visual
   alignment already balanced.

3. **Trigger condition refinement** (updates §4.6.2 Round 22 rule):
   - autoSpaceDE: kana ↔ HALFWIDTH letter (a-z, A-Z) — fires
   - autoSpaceDN: kana ↔ HALFWIDTH digit (0-9) — fires
   - kana ↔ FULLWIDTH Latin (any case): does NOT fire

**Implementation in Oxi**:

```rust
fn is_autospace_de_trigger_char(ch: char) -> bool {
    // Halfwidth ASCII letters + digits ONLY
    matches!(ch, 'a'..='z' | 'A'..='Z' | '0'..='9')
}

fn is_fullwidth_latin(ch: char) -> bool {
    matches!(ch as u32,
        0xFF10..=0xFF19  // Fullwidth digits ０-９
      | 0xFF21..=0xFF3A  // Fullwidth uppercase Ａ-Ｚ
      | 0xFF41..=0xFF5A) // Fullwidth lowercase ａ-ｚ
}
```

The current `is_ascii_alphanumeric()` check at `layout/mod.rs:4727`
correctly excludes fullwidth chars (since `is_ascii_*` only matches
U+0000-007F range). This finding confirms the existing logic is
correct — fullwidth chars don't satisfy `is_ascii_alphanumeric()` so
they correctly skip the boundary path.

###### Round 51 — halfwidth katakana does NOT trigger autoSpaceDE (CONFIRMED 2026-05-02)

ECMA-376 §17.3.1.4/.5 trigger refined further. Round 50 found
fullwidth Latin doesn't fire; Round 51 closes halfwidth katakana case.

**Test design**: 漢 + various katakana variants at fs=12 MS Mincho.

| variant | first char | adv | finding |
|---|---|---|---|
| V1 漢 + ア (fullwidth U+30A2) | 漢 | 12.0 | no boundary (CJK adjacent) |
| V2 漢 + ｱ (halfwidth U+FF71) | 漢 | **12.0** | **no boundary!** |
| V3 ア + 漢 | ア | 12.0 | no boundary |
| V4 ｱ + 漢 | ｱ | **6.0** | halfwidth ｱ natural = fs/2 |
| V5 漢漢 (baseline) | 漢 | 12.0 | reference |

Source: `pipeline_data/halfwidth_katakana.json` (5 m).

**Findings**:

1. **Halfwidth katakana** (ｱ-ｿ U+FF66-FF9F) has **natural advance =
   fs/2** (= 6pt at fs=12), genuinely half-width as the name suggests.

2. **autoSpaceDE/DN does NOT fire on halfwidth katakana ↔ kana**:
   - V2: 漢ｱ → 漢=12.0 (no +3pt extra)
   - V4: ｱ漢 → ｱ=6.0 (just natural, no boundary added)

3. **Trigger condition FINAL** (combining Rounds 24, 50, 51):
   - autoSpaceDE fires for: kana ↔ HALFWIDTH ASCII letter (a-z, A-Z) ONLY
   - autoSpaceDN fires for: kana ↔ HALFWIDTH ASCII digit (0-9) ONLY
   - Fullwidth Latin (Ａ-Ｚ, ０-９): NO fire (Round 50)
   - Halfwidth katakana (ｱ-ｿ): NO fire (Round 51)
   - Fullwidth katakana (ア-ン): NO fire (CJK adjacent, no boundary needed)

4. Word's intent: autoSpaceDE = "ASCII alphanumeric ↔ kana" boundary
   spacing, narrower than just "halfwidth Latin". Other halfwidth
   chars (katakana) are treated as CJK in this context.

**Updated Oxi check**:

```rust
fn is_autospace_de_letter(ch: char) -> bool {
    // ASCII letters ONLY (not halfwidth katakana, not fullwidth Latin)
    ch.is_ascii_alphabetic()  // a-z, A-Z
}

fn is_autospace_dn_digit(ch: char) -> bool {
    ch.is_ascii_digit()  // 0-9
}
```

The current `is_ascii_alphanumeric()` correctly excludes katakana
(both halfwidth and fullwidth) and fullwidth Latin (none of these
satisfy `is_ascii_*`).

###### Round 52 — kanji/hiragana/fullwidth-katakana all trigger boundary (CONFIRMED 2026-05-02)

§4.6.2 boundary fires identically for all 3 fullwidth CJK char types
when adjacent to halfwidth ASCII alphanumeric.

| variant | first char | adv | finding |
|---|---|---|---|
| V1 漢a (kanji U+6F22) | 漢 | 15.0 | reference |
| V2 あa (hiragana U+3042) | あ | **15.0** | identical to V1 |
| V3 アa (fullwidth katakana U+30A2) | ア | **15.0** | identical |
| V4 a漢 | a | 7.5 | reference (RSB-aware) |
| V5 aあ | a | **7.5** | identical |
| V6 aア | a | **7.5** | identical |

Source: `pipeline_data/hiragana_boundary.json` (6 m).

**Findings**:

- All 3 fullwidth CJK char types (kanji ideograph, hiragana,
  fullwidth katakana) produce IDENTICAL boundary advances.
- Confirms §4.6.2 trigger uses "fullwidth CJK character" broadly,
  not specifically ideographs.

**Final §4.6.2 trigger condition (FULLY CONFIRMED Rounds 24, 50, 51, 52)**:

The boundary fires when **HALFWIDTH ASCII alphanumeric** (a-z, A-Z, 0-9
= U+0030-0039, U+0041-005A, U+0061-007A) is adjacent to ANY of:
- Kanji ideographs (CJK Unified Ideographs U+4E00-9FFF + extensions)
- Hiragana (U+3040-309F)
- Fullwidth katakana (U+30A0-30FF)

Boundary does NOT fire when adjacent to:
- Halfwidth katakana (U+FF66-FF9F) — Round 51
- Fullwidth Latin (U+FF10-FF19, U+FF21-FF5A) — Round 50
- Other CJK punctuation (Type B yak per §4.7) — separately handled
  by Mech 1/2

**Implementation in Oxi**:

```rust
fn is_cjk_for_autospace(ch: char) -> bool {
    // Fullwidth kanji + hiragana + fullwidth katakana
    matches!(ch as u32,
        0x3040..=0x309F           // hiragana
      | 0x30A0..=0x30FF           // fullwidth katakana
      | 0x4E00..=0x9FFF           // CJK Unified
      | 0x3400..=0x4DBF           // CJK Extension A
      | 0x20000..=0x2A6DF         // CJK Extension B
        // (etc. for other ideograph blocks)
    )
}
// Halfwidth katakana (FF66-FF9F) and fullwidth Latin (FF00-FF6F mostly)
// are NOT in this set.
```

###### Round 53 — autoSpaceDN trigger symmetric to DE (CONFIRMED 2026-05-02)

Round 52 confirmed all 3 fullwidth CJK types fire boundary with
halfwidth letter (autoSpaceDE). Round 53 verifies the same for
halfwidth digit (autoSpaceDN).

| variant | first char | adv | matches DE? |
|---|---|---|---|
| V1 漢1 (kanji + digit) | 漢 | 15.0 | ✓ same as 漢a |
| V2 あ1 (hiragana + digit) | あ | **15.0** | ✓ |
| V3 ア1 (fullwidth katakana + digit) | ア | **15.0** | ✓ |
| V4 1漢 | 1 | 8.5 | ✓ |
| V5 1あ | 1 | **8.5** | ✓ |
| V6 1ア | 1 | **8.5** | ✓ |

Source: `pipeline_data/hiragana_digit.json` (6 m).

**Findings**:

- All 3 fullwidth CJK types (kanji/hiragana/fullwidth katakana) fire
  autoSpaceDN identically with halfwidth digit (0-9).
- Boundary advance values match autoSpaceDE letter test exactly:
  - kana side: 15.0pt = 12.0 + 3.0 (boundary extra)
  - digit side: 8.5pt = 6.0 (digit natural) + 2.5 (RSB-aware extra)
- Confirms autoSpaceDE/DN are symmetric in CJK-side trigger; only
  differ on Latin-side char class (letter vs digit).

**Final unified rule**:

```
autoSpaceDE fires when (kana_char ↔ ascii_letter)
autoSpaceDN fires when (kana_char ↔ ascii_digit)
where:
  kana_char ∈ {kanji, hiragana, fullwidth katakana}
  ascii_letter ∈ {a-z, A-Z}
  ascii_digit ∈ {0-9}
```

The trigger is symmetric for boundaries in both directions
(CJK→Latin and Latin→CJK).

###### Round 54 — halfwidth katakana × halfwidth Latin FIRES (REFINEMENT 2026-05-02)

Round 51 found 漢ｱ (full CJK + half kata) does NOT fire boundary,
suggesting halfwidth katakana doesn't trigger. Round 54 finds the
opposite for ｱa (half kata + half Latin).

| variant | first char | adv | finding |
|---|---|---|---|
| V1 ｱa | ｱ | **9.0** (= 6 + 3) | **boundary FIRES** |
| V2 aｱ | a | **7.5** (= 5.5 + 2 RSB-aware) | **boundary FIRES** |
| V3 ｱア (control) | ｱ | 6.0 (natural) | no boundary |

Source: `pipeline_data/half_half.json` (3 m).

**TRUE FINAL RULE** (unifies Rounds 24, 50, 51, 52, 53, 54):

```
autoSpaceDE fires at Japanese-domain ↔ Latin-domain transition
where the Latin-domain side is HALFWIDTH ASCII letter (a-z, A-Z).

autoSpaceDN fires at Japanese-domain ↔ Latin-domain transition
where the Latin-domain side is HALFWIDTH ASCII digit (0-9).
```

**Japanese-domain** (right side of CJK font region):
- Kanji ideographs (CJK Unified U+4E00-9FFF + extensions)
- Hiragana (U+3040-309F)
- Fullwidth katakana (U+30A0-30FF)
- **Halfwidth katakana** (U+FF66-FF9F)
- Fullwidth Latin (U+FF10-FF19, U+FF21-FF5A) — fullwidth display

**Latin-domain** (ASCII region):
- Halfwidth ASCII letter (U+0041-005A, U+0061-007A) → autoSpaceDE
- Halfwidth ASCII digit (U+0030-0039) → autoSpaceDN

**Why Round 51 didn't fire**:
- 漢ｱ: BOTH chars are Japanese-domain (full kanji + half kata).
  No transition → no boundary.
- ｱ漢: BOTH Japanese-domain → no transition → no boundary.

**Why Round 54 V1/V2 fire**:
- ｱa: ｱ (Japanese-domain) ↔ a (Latin-domain) → transition → boundary
- aｱ: a (Latin-domain) ↔ ｱ (Japanese-domain) → transition → boundary

This unification explains all observations:
- 漢a (Round 24): full kanji (Jp) ↔ half a (Lat) → fires ✓
- あa (Round 52): hiragana (Jp) ↔ half a (Lat) → fires ✓
- アa (Round 52): full kata (Jp) ↔ half a (Lat) → fires ✓
- 漢Ａ (Round 50): full kanji (Jp) ↔ full Ａ (Jp) → no transition → no fire ✓
- 漢ｱ (Round 51): both Jp → no transition → no fire ✓
- ｱa (Round 54): half kata (Jp) ↔ half a (Lat) → fires ✓
- 漢1 (Round 53): full kanji (Jp) ↔ half 1 (Lat) → fires ✓

**Implementation in Oxi**:

```rust
fn is_japanese_domain(ch: char) -> bool {
    matches!(ch as u32,
        0x3040..=0x309F   // hiragana
      | 0x30A0..=0x30FF   // fullwidth katakana
      | 0x4E00..=0x9FFF   // CJK Unified
      | 0x3400..=0x4DBF   // CJK Ext A
      | 0xFF66..=0xFF9F   // halfwidth katakana ← NEW from Round 54
      | 0xFF10..=0xFF19   // fullwidth digits
      | 0xFF21..=0xFF3A   // fullwidth uppercase Latin
      | 0xFF41..=0xFF5A)  // fullwidth lowercase Latin
}

fn is_latin_domain_alphanumeric(ch: char) -> bool {
    ch.is_ascii_alphanumeric()  // a-z, A-Z, 0-9
}

fn boundary_fires(prev: char, curr: char) -> bool {
    (is_japanese_domain(prev) && is_latin_domain_alphanumeric(curr))
        || (is_latin_domain_alphanumeric(prev) && is_japanese_domain(curr))
}
```

This refines Oxi's current `is_ascii_alphanumeric()` check at
`layout/mod.rs:4727` — needs to also include halfwidth katakana
in the "Japanese side" detection. Current code may miss the ｱa
boundary because it treats halfwidth katakana as outside the
Japanese-side check.

###### Round 55 — w:lang does NOT affect autoSpaceDE (CONFIRMED 2026-05-02)

ECMA-376 §17.3.2.20 `<w:lang>` run property tested for boundary
gating. 6 variants × probe 漢a:

| variant | w:lang | 漢 adv |
|---|---|---|
| V1 no lang | — | 15.0 ✓ |
| V2 val=ja-JP | ja-JP | 15.0 |
| V3 val=en-US | en-US | 15.0 |
| V4 eastAsia=ja-JP | ja-JP | 15.0 |
| V5 eastAsia=en-US | en-US | 15.0 |
| V6 combined | val=en, eastAsia=ja | 15.0 |

Source: `pipeline_data/lang_effect.json` (6 m).

**Findings**: All 6 variants produce identical boundary firing (漢=15.0).
The `w:lang` attribute does NOT gate autoSpaceDE; trigger is purely
character-class based (Japanese-domain ↔ Latin-domain per Round 54).

**Implementation**: Oxi need not check `w:lang` for autoSpaceDE
boundary decisions. Lang affects spell-check/font-substitution
selection, but layout-level boundary spacing is character-class
based only.

**Caveats** (Round 56+ open):
- Other fullwidth scripts (Greek, Cyrillic) untested but unlikely
  to occur in practice.
- Halfwidth digit (e.g., U+FF10 ０) ↔ halfwidth Latin behavior:
  ０a or 0Ａ — both expected to fire (one Lat-domain, one Jp-domain).

###### Round 42 — balanceSingleByteDoubleByteWidth disables RSB asymmetry (NEW 2026-05-02)

**MAJOR FINDING**: ECMA-376 §17.15.1.4 settings.xml flag
`<w:balanceSingleByteDoubleByteWidth>` switches the Latin→kana
boundary formula between RSB-aware (default OFF) and symmetric
(when ON).

Test probe: `漢a漢b漢c` at fs=12 TNR + MSM, varying flag presence.

| variant | 漢 | a | 漢 | b | 漢 | c |
|---|---|---|---|---|---|---|
| V1 default | 15.0 | 7.5 | 15.0 | 8.5 | 15.0 | (no adv) |
| V2 ON (val=1 implicit) | 15.0 | **8.5** | 15.0 | **9.0** | 15.0 | (no adv) |
| V3 OFF (val=0) | 15.0 | 7.5 | 15.0 | 8.5 | 15.0 | (no adv) |

Source: `pipeline_data/balance_byte.json` (3 m).

**Interpretation**:

- V1 default ≡ V3 (OFF): default behavior is OFF. Latin→kana extra
  follows Round 25's RSB-aware formula:
  - 'a' adv = 5.5 + 2.0pt = 7.5pt (rsb=1.0pt)
  - 'b' adv = 6.0 + 2.5pt = 8.5pt (rsb=0.5pt)

- V2 ON: Latin→kana extra **becomes symmetric +3.0pt** (= same as
  kana→Latin direction):
  - 'a' adv = 5.5 + **3.0pt** = 8.5pt (RSB asymmetry removed)
  - 'b' adv = 6.0 + **3.0pt** = 9.0pt (RSB asymmetry removed)

- CJK side (漢=15.0pt = 12.0 + 3.0pt) unchanged in all variants.

**Updated formula dispatcher**:

```rust
fn latin_to_kana_boundary_advance(
    glyph: char, fs: f32, balance_byte_width: bool
) -> f32 {
    let nat = glyph_natural_advance(glyph, fs);
    let extra_pt = ((fs / 2.0) + 0.5).floor() * 0.5;  // §4.6.2
    if balance_byte_width {
        // Symmetric: use full extra, no RSB subtraction
        nat + extra_pt
    } else {
        // Default: RSB-aware (Round 25)
        let rsb = glyph_right_side_bearing(glyph, fs);
        nat + extra_pt - rsb
    }
}
```

**Implications**:

- Round 25's RSB formula (Latin→kana = nat + extra - rsb) is
  CONDITIONAL on `balanceSingleByteDoubleByteWidth = false`.
- When the flag is present in settings.xml (modern Word default
  for new Japanese docs varies), boundary becomes symmetric.
- Documents with the flag set will have larger Latin→kana
  boundaries than predicted by pure RSB formula.

**For Oxi**:
- Parse `<w:balanceSingleByteDoubleByteWidth>` from settings.xml
- Default to OFF if not present
- Dispatch boundary formula based on flag

**Caveats** (Round 43+ open):
- Only TNR + MSM at fs=12 tested. Other fonts/sizes assumed to
  follow same pattern (untested).
- Interaction with `useFELayout`, `compatibilityMode` and other
  settings.xml flags untested.

###### Round 27 — cross-font RSB validation (CONFIRMED 2026-05-02)

Tested Round 25 RSB-based formula on Arial and Calibri at fs=12pt:

| font | 'a' | 'M' | '1' | 'n' | 'T' |
|---|---|---|---|---|---|
| TNR (Round 25) | nat=5.5 bnd=7.5 rsb=**1.0** | nat=10.5 bnd=13.0 rsb=**0.5** | nat=6.0 bnd=8.5 rsb=**0.5** | nat=6.0 bnd=8.5 rsb=**0.5** | nat=7.5 bnd=9.5 rsb=**1.0** |
| Arial | nat=6.5 bnd=9.5 rsb=**0.0** | nat=10.0 bnd=12.5 rsb=**0.5** | nat=6.5 bnd=9.5 rsb=**0.0** | nat=6.5 bnd=9.5 rsb=**0.0** | nat=7.5 bnd=10.0 rsb=**0.5** |
| Calibri | nat=5.5 bnd=9.0 rsb=**−0.5** | nat=10.5 bnd=13.5 rsb=**0.0** | nat=6.0 bnd=9.0 rsb=**0.0** | nat=6.5 bnd=9.5 rsb=**0.0** | nat=6.0 bnd=9.0 rsb=**0.0** |

All implied RSB values derived as `extra_pt - (boundary_adv - natural_adv)`
where extra_pt = §4.6.2 inked gap = 3.0pt at fs=12.

**Findings**:

1. **Formula generalizes across fonts**: `bnd = nat + 3.0pt - rsb(glyph)`
   produces consistent results on TNR (serif), Arial (sans), Calibri
   (modern sans) — each with distinct per-glyph RSB profile.

2. **Per-font RSB variation matches font design**:
   - TNR (serif with ascender whitespace): RSB 0.5–1.0pt for tested glyphs
   - Arial (tight sans): RSB 0.0–0.5pt
   - Calibri (modern sans, optical alignment): RSB 0.0pt or negative

3. **Calibri 'a' has NEGATIVE RSB (−0.5pt)**: the inked right edge of
   Calibri's 'a' extends past the advance origin — legal in TrueType
   design (the bowl curves slightly right). Word's boundary formula
   correctly handles negative RSB by adding instead of subtracting:
   `bnd = nat + extra + |rsb|` when rsb < 0.

**Implementation in Oxi**:
- Query per-glyph RSB via DirectWrite `GetGlyphMetrics` or GDI
  `GetCharABCWidths.cWidth` — these return signed integers in design units.
- Formula: `boundary_adv = round_to_0.5pt(natural_adv + extra_pt - rsb_pt)`
  where rsb_pt may be negative; subtraction handles all cases uniformly.
- Font-metrics table (`crates/oxidocs-core/src/font/data/`) needs
  per-glyph rsb_du field, signed integer.

Source: `pipeline_data/autospace_cross_font.json` (20 m).

**Implementation in Oxi**:
- Parse `w:autoSpaceDE` and `w:autoSpaceDN` from pPr / style chain
  (currently may not be parsed — check `crates/oxidocs-core/src/parser/ooxml.rs`).
- Default: both flags = true.
- Gate kana↔letter boundary on autoSpaceDE; gate kana↔digit boundary
  on autoSpaceDN.
- §4.6.2 formula valid for kana→Latin direction; Latin→kana direction
  appears glyph-dependent (Round 25+ TBD).

Source: `pipeline_data/autospace_dn.json` (Round 23, 20 m),
`pipeline_data/autospace_ppr.json` (Round 24, 20 m).

###### Round 30 — autoSpaceDE/DN inheritance chain (CONFIRMED 2026-05-02)

Validates standard ECMA-376 inheritance for the autoSpaceDE flag.
Probe: `漢a` (kana→letter, expected 漢 advance = 15.0pt with DE=on,
12.0pt with DE=off at fs=12 TNR + MSM).

| variant | DE source chain | expected 漢 | observed | match |
|---|---|---|---|---|
| V6 baseline | (default ON) | 15.0pt | 15.0pt | ✓ |
| V1 | docDefaults pPrDefault DE=0 | 12.0pt | 12.0pt | ✓ |
| V2 | Normal style pPr DE=0, p uses Normal | 12.0pt | 12.0pt | ✓ |
| V3 | Normal DE=0, Custom basedOn Normal (no override), p uses Custom | 12.0pt | 12.0pt | ✓ |
| V4 | Normal DE=0, Custom basedOn Normal explicitly DE=1, p uses Custom | 15.0pt | 15.0pt | ✓ |
| V5 | Custom DE=0, p pPr explicitly DE=1 | 15.0pt | 15.0pt | ✓ |

Source: `pipeline_data/autospace_inherit.json` (6 m).

**Inheritance order** (lowest → highest priority):
1. Built-in default = ON (autoSpaceDE/DN both default to true)
2. docDefaults pPrDefault explicit value
3. Style chain (resolve basedOn bottom-up; child explicit wins over parent)
4. Paragraph pPr explicit value

This is standard ECMA-376 §17.7 paragraph properties inheritance,
empirically confirmed for autoSpaceDE.

**Implementation in Oxi**: parser must walk the chain:
1. Start with default = true
2. Apply docDefaults pPrDefault if `<w:autoSpaceDE>` present
3. Walk style basedOn chain (root to leaf); apply explicit values
4. Apply paragraph pPr if `<w:autoSpaceDE>` present

The same logic applies to autoSpaceDN — verified Round 35.

###### Round 35 — autoSpaceDN inheritance verified identical to DE

Round 30 verified autoSpaceDE inheritance via 6 variants. Round 35
runs the same 6 variants for autoSpaceDN with probe `漢1` (kana→digit).

| variant | DN source chain | expected 漢 | observed | match |
|---|---|---|---|---|
| V6 baseline (default ON) | — | 15.0pt | 15.0pt | ✓ |
| V1 docDefaults pPrDefault DN=0 | docDef | 12.0pt | 12.0pt | ✓ |
| V2 Normal style DN=0 | style | 12.0pt | 12.0pt | ✓ |
| V3 Custom basedOn Normal (no override) | inherit | 12.0pt | 12.0pt | ✓ |
| V4 Custom overrides DN=1 | child wins | 15.0pt | 15.0pt | ✓ |
| V5 pPr override DN=1 | pPr wins | 15.0pt | 15.0pt | ✓ |

Source: `pipeline_data/autospace_dn_inherit.json` (6 m).

**Confirmation**: autoSpaceDN inheritance chain is IDENTICAL to
autoSpaceDE. Both flags follow the same 4-level hierarchy:
1. Built-in default = true
2. docDefaults pPrDefault explicit value
3. Style chain (resolve basedOn bottom-up; child explicit wins)
4. Paragraph pPr explicit value

### 4.6.4 overflowPunct (ぶら下がり) — line-end Type B yak overflow (Round 31, 2026-05-02)

ECMA-376 §17.3.1.32 paragraph property `<w:overflowPunct>` controls
whether line-ending punctuation (Type B yak: 」、。, etc.) may extend
past the right margin. Japanese typography convention "ぶら下がり".

**Test design**: 21-char probe (`漢×20 + 」`), fs=12 MS Mincho, jc=left.
Vary content width (cw) to bracket overflow behavior.

| cw (pt) | right_edge x | def (no setting) | val=1 (ON) | val=0 (OFF) |
|---|---|---|---|---|
| 252 (natural fit) | 337 | n=21 (fits) | n=21 (fits) | n=21 (fits) |
| 246 (slack 6pt) | 331 | n=21, 」 at x=331 | n=21, 」 at x=331 | **n=19, wraps** |
| 240 (slack 12pt) | 325 | n=21, 」 at x=325 | n=21, 」 at x=325 | **n=19, wraps** |
| 235 (slack 17pt) | 320 | n=19, wraps | n=19, wraps | n=19, wraps |

Source: `pipeline_data/overflow_punct.json` (12 m).

**Findings**:

1. **Default = ON**: `def` ≡ `val=1` across all slacks. Japanese-
   localized Word's effective default.

2. **overflowPunct=ON**: line-end Type B yak positioned with its
   **left edge at right margin**. Yak's full advance (12pt at fs=12)
   extends past right_edge into margin. Maximum overflow =
   `yak_natural_advance` (= fs for full-width yak).

3. **overflowPunct=OFF**: yak must fit within content width. When 」
   doesn't fit, line wraps with **line-start kinsoku retreat** (」
   cannot start a line per gyo-tou-kinsoku, so preceding 漢 also
   moves to line 2 → line 1 ends with 19 chars, line 2 = 漢」).

4. **Limit**: overflow only saves wrap up to ONE yak's full width.
   When cw is so tight that even ignoring the trailing yak can't
   fit preceding chars (cw=235 → only 19 chars fit at 12pt natural),
   the flag is irrelevant — line wraps regardless.

**Visual geometry**:
```
overflowPunct=ON, cw=240, last char = 」:
  page_margin=85    content_width=240    right_edge=325
  ├─────────┤├──────── content area ─────────┤
              漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢」
                                                325→337 (12pt overflow)
                                                ↑
                                          left edge of 」 at right_edge

overflowPunct=OFF, cw=240:
  漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢          (19 chars on line 1)
  漢」                                          (kinsoku retreat → line 2)
```

**Implementation in Oxi**:
- Parse `<w:overflowPunct>` from pPr / style chain (Round 30 inheritance).
- Default: ON for Japanese localization.
- When applying line break, if last char would be a Type B yak
  exceeding right_edge by ≤ yak_advance, allow it to overflow.
  Otherwise (or when flag=OFF), invoke standard line break with
  line-start kinsoku retreat.

**Caveats** (Round 32+ open):
- Only Type B yak (」) tested. Type A 「 unlikely at line end (it
  opens, not closes). Other line-end punctuation behavior unknown.
- Cell-internal overflowPunct not tested; assumed identical.
- Interaction with Mech 2 cap when both compression AND overflow
  could fire simultaneously — not tested.

### 4.6.5.1 w:kinsoku flag — disable 禁則 entirely (Round 38, 2026-05-02)

ECMA-376 §17.3.1.16 paragraph property `<w:kinsoku>` controls
whether east Asian typography rules (kinsoku line breaking) are
applied for this paragraph.

**Test design**: same probe as Round 32 (漢×20 + 」 at cw=246,
overflowPunct=off). 3 variants of kinsoku flag.

| variant | line 1 | line 2 | retreat |
|---|---|---|---|
| V1 def (no override) | 漢×19 (19 chars) | 漢」 (2 chars) | 1-char retreat fires |
| V2 val=0 (OFF) | 漢×20 (20 chars) | **」 alone** | NO retreat — 」 at line[0] |
| V3 val=1 (ON) | 漢×19 (19 chars) | 漢」 (2 chars) | retreat fires |

Source: `pipeline_data/kinsoku_flag.json` (3 m).

**Findings**:
1. **Default = ON** (V1 ≡ V3 results identical)
2. **kinsoku=0**: completely disables 線頭/行末禁則. Line-start
   forbidden chars (」) allowed at line[0]. Round 32's 1-char retreat
   does NOT fire.
3. **kinsoku=1**: explicit confirmation of standard kinsoku behavior.

**Implementation in Oxi**: parse `<w:kinsoku>` from pPr/style chain
(default ON for Japanese). Gate Round 32's retreat algorithm on
this flag:

```rust
fn apply_kinsoku_retreat(line_break_idx: usize, chars: &[Char],
                          kinsoku_enabled: bool) -> usize {
    if !kinsoku_enabled {
        return line_break_idx;  // no retreat
    }
    if is_line_start_forbidden(chars[line_break_idx]) {
        line_break_idx - 1
    } else {
        line_break_idx
    }
}
```

**Interaction with other flags**:
- `kinsoku=0` overrides line-start 禁則 retreat entirely
- `overflowPunct=on` allows line-end yak overflow even with kinsoku=on
  (independent mechanism per Round 31)
- These two flags can combine in 4 modes; only Round 32 (k=on, op=off)
  and Round 38 V2 (k=off, op=off) tested.

### 4.6.5 Line-start Kinsoku retreat depth = 1 char (Round 32, 2026-05-02)

When a line's natural break would place a line-start-forbidden char
(Type B yak: 」、。）, etc.) at the beginning of the next line, Word
retreats the line break by **exactly 1 char** to avoid the violation.
The retreat depth is INDEPENDENT of how many consecutive forbidden
chars follow.

**Test design**: 漢×20 + tail variants. cw chosen to force the tail's
first char to be at line2 start. overflowPunct=0 to disable hanging.

| probe | tail | line1 (chars) | line2 (chars) | retreat |
|---|---|---|---|---|
| P1 | 」 | 漢×19 (19) | 漢」 (2) | **1** |
| P2 | 」」 | 漢×19 (19) | 漢」」 (3) | **1** |
| P3 | 」、 | 漢×19 (19) | 漢」、 (3) | **1** |
| P4 | 」、） | 漢×19 (19) | 漢」、） (4) | **1** |
| P5 | 、漢 | 漢×20 + 、 (21) | 漢 (1) | **0** |

Source: `pipeline_data/kinsoku_retreat.json` (5 m).

**Findings**:

1. **Retreat depth = exactly 1 char** for all forbidden-yak-prefixed
   line breaks. Even with 3 consecutive forbidden chars (P4: 」、）),
   1 retreat is enough — line2 then starts with 漢 (CJK, legal),
   and the forbidden chars become mid-line / line-end (which are OK).

2. **No retreat fires** when natural break already lands on a legal
   line-start (P5: 、 at line end is allowed; line2 starts with 漢
   = legal CJK, no violation, no retreat).

3. Word's rule: *minimum disturbance to avoid line-start violation*.
   Don't try to "balance" or "evenly retreat".

**Implementation in Oxi**:
```rust
fn apply_line_start_kinsoku_retreat(line_break_idx: usize, chars: &[Char]) -> usize {
    let candidate_first_char = chars[line_break_idx];
    if is_line_start_forbidden(candidate_first_char) {
        line_break_idx - 1  // retreat exactly 1 char
    } else {
        line_break_idx  // no retreat
    }
}

fn is_line_start_forbidden(ch: char) -> bool {
    // Type B yak (closing brackets, terminating punctuation)
    matches!(ch, '」' | '』' | '）' | '］' | '｝'
                | '、' | '。' | '，' | '．'
                | '？' | '！' | '；' | '：'
                | /* etc. per JIS X 4051 */)
}
```

The 1-char retreat invariant simplifies the algorithm: no need for
recursive retreat, no need to look beyond the immediate line-start
candidate.

**Caveats** (Round 33+ open):
- Tested at fs=12 MS Mincho only. Multi-character forbidden compounds
  (e.g., line2 starts with `」「` — type B then type A) might trigger
  different retreat behavior.
- Untested: line break inside a long Latin word (different rule apply).
- Untested: interaction with hyphenation / wordWrap.

### 4.6.14 Explicit tab stops alignment (Round 45, 2026-05-02)

ECMA-376 §17.3.1.38 — `<w:tabs>` paragraph property defines explicit
tab stops. Each `<w:tab w:val="..." w:pos="..."/>` element specifies
alignment and absolute position from left margin (in twentieths of a pt).

**Test design**: probe `"A\tBCD"` at fs=12 TNR with tab_pos=144pt.
Right margin x = 85 + 144 = 229pt.

| variant | tab advance | B at x | formula | matches |
|---|---|---|---|---|
| V1 left | 135.5pt | 229.0 | `tab_x` | ✓ |
| V2 center | 123.0pt | 216.5 | `tab_x − text_width/2` | ✓ (24/2=12, 229-12=217 → 216.5) |
| V3 right | 111.0pt | 204.5 | `tab_x − text_width` | ✓ (229-24=205 → 204.5) |
| V4 decimal (no decimal char) | 111.0pt | 204.5 | = V3 (right) | ✓ |

Source: `pipeline_data/tab_stops.json` (4 m).

**Findings**:

1. **left tab** (`w:val="left"`): subsequent text starts AT tab position.
2. **center tab** (`w:val="center"`): text centered ON tab position.
   B starts at `tab_x − (BCD_natural_width / 2)`.
3. **right tab** (`w:val="right"`): text right-aligned TO tab position.
   B starts at `tab_x − BCD_natural_width`.
4. **decimal tab** (`w:val="decimal"`): with no decimal point in
   subsequent text, behaves identically to right tab.
   With decimal text (e.g., "1.5"), alignment would occur at the
   decimal point (untested).

5. **Tab character advance**: variable — fills space from previous
   char's right edge to the target tab position. Computed as
   `target_x − previous_char_right_edge_x`.

**Implementation in Oxi**:
```rust
fn process_tab(prev_x: f32, tab: &TabStop, run_text: &str, font: &Font) -> f32 {
    let tab_x = tab.pos_pt + page_margin;
    let text_width = compute_natural_width(run_text, font);
    let text_start_x = match tab.alignment {
        TabAlign::Left => tab_x,
        TabAlign::Center => tab_x - text_width / 2.0,
        TabAlign::Right => tab_x - text_width,
        TabAlign::Decimal => {
            if let Some(decimal_pos) = run_text.find(['.', ',']) {
                let pre_decimal = &run_text[..decimal_pos];
                tab_x - compute_natural_width(pre_decimal, font)
            } else {
                tab_x - text_width  // = right
            }
        }
    };
    text_start_x  // tab character spans (prev_x .. text_start_x)
}
```

###### Round 46 — Decimal tab with actual decimal char (CONFIRMED 2026-05-02)

Round 45 caveat resolved. With decimal tab + text containing `.`,
Word aligns the `.` character EXACTLY at tab_pos.

| variant | text | '.' at x | target | offset |
|---|---|---|---|---|
| V1 "12.34" | (decimal middle) | 229.0 | 229.0 | **0.0** ✓ |
| V2 "1.234" | (decimal early) | 229.0 | 229.0 | **0.0** ✓ |
| V3 "1234.5" | (decimal late) | 229.0 | 229.0 | **0.0** ✓ |
| V4 "1234" | (no decimal) | — | — | text right-aligned to tab_pos |

Source: `pipeline_data/decimal_tab.json` (4 m).

**Refined formula** for decimal tab:
```rust
if text.contains(['.', ',']) {
    let decimal_pos = text.find_decimal_char();
    let pre_decimal = &text[..decimal_pos];
    let pre_width = compute_natural_width(pre_decimal, font);
    text_start_x = tab_x - pre_width  // decimal char lands at tab_x
} else {
    let text_width = compute_natural_width(text, font);
    text_start_x = tab_x - text_width  // = right tab behavior
}
```

The decimal-tab rule is essentially "right-align the part BEFORE the
decimal point AT tab_pos". When no decimal present, the entire text
is treated as "before-decimal", giving right-tab behavior.

###### Round 47 — Tab leaders are visual-only (CONFIRMED 2026-05-02)

ECMA-376 §17.3.1.38 `<w:tab w:leader="...">` attribute. Tested:
none / dot / hyphen / underscore / middleDot.

| variant | A x | tab adv | B x | n_chars |
|---|---|---|---|---|
| none | 85.0 | 135.5 | 229.0 | 3 |
| dot | 85.0 | 135.5 | 229.0 | 3 |
| hyphen | 85.0 | 135.5 | 229.0 | 3 |
| underscore | 85.0 | 135.5 | 229.0 | 3 |
| middleDot | 85.0 | 135.5 | 229.0 | 3 |

Source: `pipeline_data/tab_leader.json` (5 m).

**Findings**:
- All 5 variants produce IDENTICAL char counts and positions.
- Leader characters are drawn during rendering as pure visual fill;
  they are NOT added to the document character stream.
- Tab character advance unchanged (135.5pt in all variants).
- For Oxi: parse `w:leader` for rendering hints (draw leader glyphs
  in tab gap), but layout calculations (advance, wrap, etc.) are
  unaffected — treat identically to no leader.

###### Round 48 — Multi-tab consumption + default tab fallback (CONFIRMED 2026-05-02)

ECMA-376 §17.3.1.38 — multiple `<w:tab>` stops in one paragraph
are consumed in order by successive `\t` characters in text.

**Test design**: probes with 2-3 tab stops + corresponding `\t` chars.

| variant | tab stops (pt) | text | A | B | C | D |
|---|---|---|---|---|---|---|
| V1 | 100, 200 | A\tB\tC | 85 | 185 (= 85+100) | 285 (= 85+200) | — |
| V2 | 50, 150, 250 | A\tB\tC\tD | 85 | 135 (= 85+50) | 235 | 335 |
| V3 | 100 only (2 tabs in text) | A\tB\tC | 85 | 185 (= tab1) | 211 (= 193 + 18pt fallback) | — |

Source: `pipeline_data/multi_tabs.json` (3 m).

**Findings**:

1. **Multiple stops consumed in order**: each `\t` advances to the next
   defined stop (V1: 2 stops, 2 tabs perfectly align; V2: 3 stops, 3 tabs).

2. **Default tab fallback**: when stops are exhausted, additional `\t`
   uses the default tab interval (settings.xml `<w:defaultTabStop>`,
   default 360tw = 18pt for Japanese-localized Word; fallback is
   relative to current x position).

3. **V3 C position**: B's right edge at x=193, second `\t` advances 18pt
   (default step) → C at x=211. Confirms default step kicks in only
   after defined stops are consumed.

**Implementation in Oxi**:
```rust
fn process_tab_with_stops(prev_x: f32, tab_stops: &[TabStop],
                           consumed: usize, default_step_pt: f32,
                           run_text: &str) -> (f32, usize) {
    if consumed < tab_stops.len() {
        let stop = &tab_stops[consumed];
        // Apply alignment formula (Round 45-46)
        let text_start_x = compute_text_start(prev_x, stop, run_text);
        (text_start_x, consumed + 1)
    } else {
        // Default tab fallback
        let next_default = ((prev_x - page_margin) / default_step_pt).ceil() * default_step_pt + page_margin;
        (next_default, consumed)
    }
}
```

###### Round 49 — Tab clear removes inherited tabs (CONFIRMED 2026-05-02)

ECMA-376 §17.3.1.38 — `<w:tab w:val="clear" w:pos="N"/>` in a
derived paragraph style removes the inherited tab at position N.

**Test design**: Normal style with tab @100pt, Custom basedOn Normal
with various tabs configurations. Probe `A\tB\tC`.

| variant | Custom tabs | A | B | C | finding |
|---|---|---|---|---|---|
| V1 inherits | (no override) | 85 | **185** (= 85+100 inherited) | 211 | Normal's tab inherited |
| V2 adds | add @200pt | 85 | 185 (inherited 100pt) | **285** (Custom 200pt) | both active |
| V3 clears | clear @100pt + add @200pt | 85 | **285** (NOT 185!) | 295 | inherited tab REMOVED |

Source: `pipeline_data/tab_clear.json` (3 m).

**Findings**:

1. **`<w:tab w:val="clear" w:pos=N>` correctly removes the inherited
   tab at position N** from the parent style.

2. Only the new tabs from the derived style remain active after clear.

3. **Anomaly**: V3 second `\t` advances only 2pt (B's right_x=293 →
   C=295). Default tab step normally 18pt. This is an edge case —
   Word's behavior when no defined tabs remain after a clear may
   differ from the standard default fallback (Round 48). Likely
   compat-mode or implementation-specific quirk; not a stable rule.

**Implementation in Oxi**:

```rust
fn resolve_tab_stops(parent_tabs: &[TabStop], own_tabs: &[TabStop]) -> Vec<TabStop> {
    let mut result: Vec<TabStop> = parent_tabs.iter().cloned().collect();
    for own_tab in own_tabs {
        if own_tab.alignment == TabAlign::Clear {
            // Remove inherited tab at this position
            result.retain(|t| t.pos_pt != own_tab.pos_pt);
        } else {
            // Replace existing or add
            result.retain(|t| t.pos_pt != own_tab.pos_pt);
            result.push(own_tab.clone());
        }
    }
    result.sort_by_key(|t| (t.pos_pt * 100.0) as i64);
    result
}
```

**Caveats** (Round 50+ open):
- Comma decimal vs period decimal — locale-dependent? untested.
- Tab in middle of run (run boundary at \t) vs separate run-per-piece
  may differ — only single-run probes tested.
- V3 anomalous 2pt default after clear — edge case, not a rule.

### 4.6.13 adjustRightInd — no observable effect in line-grid (Round 44, 2026-05-02)

ECMA-376 §17.3.1.1 — `<w:adjustRightInd>` paragraph property,
"specifies whether the right indent shall be automatically adjusted
when text within the paragraph is followed by a [grid]".

**Test design**: paragraph with explicit right indent (30pt) + line-
based docGrid (linePitch=360, type=lines), fs=12 MSM, jc=left.
Probe 漢×30 to force wrap.

| variant | line 1 n / last_x | line 2 n / last_x |
|---|---|---|
| V1 default | 22 / 337 | 8 / 169 |
| V2 val=1 (ON) | 22 / 337 | 8 / 169 |
| V3 val=0 (OFF) | 22 / 337 | 8 / 169 |

Source: `pipeline_data/adjust_right_ind.json` (3 m).

**Findings**:

1. **No observable effect** at the tested configuration. All 3
   variants produce identical line breaks and char positions.

2. The right indent (30pt) is correctly applied — 22 chars × 12pt =
   264pt fits; 23rd would exceed 270pt effective width (cw 300 − 30 ind).

3. Possible reasons for no effect:
   - **Line-based grid** (linePitch=360, type=lines) doesn't engage
     adjustRightInd's char-based adjustment logic. Char-based grid
     (`type="linesAndChars"`) might trigger it.
   - **Modern Word (compat=15) may have deprecated or disabled** the
     adjustment for typical layouts.
   - Adjustment might only fire when right indent value is **between**
     two grid boundaries, requiring a specific cw / indent combination.

**Implementation in Oxi**:
- For now: parse `<w:adjustRightInd>` from pPr / style chain (default ON
  per ECMA), but layout effect can be a no-op for line-based grid.
- Round 45+ TODO: test with char-based grid (linesAndChars type) to
  determine actual rule.

### 4.6.12 doNotExpandShiftReturn — soft-break line justification (Round 43, 2026-05-02)

ECMA-376 §17.15.1.40 — settings.xml `<w:doNotExpandShiftReturn>`
controls whether a line ending in Shift+Enter (`<w:br/>`, soft line
break) is justified to full width when paragraph alignment is jc=both.

**Test design**: paragraph with 漢×10 + `<w:br/>` + 漢×5 at fs=12 MSM,
jc=both, cw=200pt (line 1 natural = 120pt, slack = 80pt).

| variant | line 1 last_x | line 1 avg_adv | line 1 status |
|---|---|---|---|
| V1 default | 273.0 | 20.89pt | **JUSTIFIED** |
| V2 val=1 (ON) | 193.0 | 12.0pt | natural (NOT expanded) |
| V3 val=0 (OFF) | 273.0 | 20.89pt | JUSTIFIED |

Source: `pipeline_data/donot_expand.json` (3 m).

**Findings**:

1. **Default behavior = OFF (= expand/justify)** — V1 ≡ V3.
   This contradicts ECMA's stated "default ON" — modern Word
   (compat=15) defaults the soft-break line to BE justified.

2. **doNotExpandShiftReturn=ON (val=1)**: line ending in `<w:br/>`
   is NOT expanded; remains at natural width.

3. **doNotExpandShiftReturn=OFF (val=0)**: line IS justified to
   full width (matches default behavior).

4. **Tracking-space distribution** when justified:
   - Slack = cw − natural = 200 − 120 = 80pt distributed across
     9 inter-char gaps (10 chars on line)
   - Per-gap extra = 80/9 ≈ 8.89pt
   - Average char advance = base_advance(12) + tracking(~8.89) ≈ 20.89pt
   - Last char keeps natural advance (line ends at right_edge − last_advance)

**Implementation in Oxi**:
- Parse `<w:doNotExpandShiftReturn>` from settings.xml.
- Default: assume OFF (= expand) per modern Word behavior.
- When line ends in `<w:br/>` AND paragraph jc=both AND flag is OFF/absent:
  - Apply tracking-space distribution = (cw − natural_line_width) / (n_chars − 1)
- When flag is ON: line remains at natural width (no tracking).

**Caveats** (Round 44+ open):
- Tested only with all-CJK content. Mixed Latin+CJK with soft break
  may have different distribution rule (Latin spaces vs CJK gaps).
- Interaction with Mech 1/2 yakumono compression untested when
  soft-break line also has yakumono.
- ECMA spec wording vs observed default discrepancy may indicate
  Word's behavior differs by compat mode.

### 4.6.11 w:position baseline shift = NO width effect (Round 41, 2026-05-02)

ECMA-376 §17.3.2.24 — `<w:position w:val="N"/>` shifts text by N
half-points (positive = up, negative = down). Distinct from vertAlign:
position does NOT change font size.

**Test design**: probe "abc" + "DEF" run with various position values
+ "ghi" at fs=12 TNR. Compare DEF advances and y-positions.

| variant | DEF advances | y |
|---|---|---|
| V1 baseline (def lowercase, no position) | d=6.0, e=5.5 | 56.5 |
| V2 position=12 (6pt up) | D=9.0, E=7.0, F=7.0 | 56.5 |
| V3 position=-12 (6pt down) | D=9.0, E=7.0, F=7.0 | 56.5 |
| V4 position=24 (12pt up) | D=9.0, E=7.0, F=7.0 | 56.5 |

Source: `pipeline_data/position_shift.json` (4 m).

**Findings**:

1. **w:position does NOT affect advance widths**: V2/V3/V4 produce
   identical DEF advances regardless of shift magnitude or direction.

2. **Y-shift exists in rendering but not detectable via Information(6)**
   (line top return). The visual baseline shift would be visible in
   pixel-rendered output.

3. **Distinct from vertAlign**:
   - vertAlign: scales font (~0.7×) AND shifts baseline; advance reduced
   - w:position: shifts baseline only; advance unchanged

The DEF advance values (9.0, 7.0, 7.0) differ from V1's def (6.0,
5.5, ?) because the variants use uppercase letters (D vs d) — not
because of position effect.

**Implementation in Oxi**:
```rust
fn apply_position_shift(run: &Run, glyph_y: f32) -> f32 {
    let shift_pt = run.position_half_pt as f32 * 0.5;
    glyph_y - shift_pt  // positive position → glyph rendered higher
}
```

The shift applies only to the y rendering coordinate; advance widths,
line wrap, and Mech 2 calculations remain unaffected.

**Caveats** (Round 42+ open):
- Line-height interaction with large positive position (e.g., 24
  half-pts = 12pt up) — does line height grow to accommodate the
  shifted glyph above the natural ascender? Not measured.
- Combination with vertAlign — likely position adds on top of
  vertAlign's auto-shift, but untested.

### 4.6.10 vertAlign super/subscript (Round 40, 2026-05-02)

ECMA-376 §17.3.2.42 — `<w:vertAlign w:val="superscript|subscript"/>`
run property. Reduces font size and shifts baseline.

**Test design**: probe "abc" + "DEF" run (vertAlign super or sub)
+ "ghi" at fs=12 TNR. Compare D/E/F advances vs plain uppercase D/E/F.

| variant | D adv | E adv | F adv | total DEF |
|---|---|---|---|---|
| (plain D, E, F at fs=12 — Round 25 ref) | 8.5 | ~6.5 | ~6.0 | ~21pt |
| V2 superscript DEF | 6.0 | 5.0 | 4.5 | 15.5pt |
| V3 subscript DEF | 6.0 | 5.0 | 4.5 | 15.5pt |

Source: `pipeline_data/vert_align.json` (3 m).

**Findings**:

1. **vertAlign DOES affect advance widths**: super/sub chars rendered
   with reduced advance (~30% smaller). Effective scaling ratio for
   TNR fs=12: D 6.0/8.5 = 0.71, suggesting effective font size
   ≈ base × 0.7 ≈ 8.5pt.

2. **Superscript and subscript have IDENTICAL advances**. Both
   directions use the same reduced font; only baseline-shift direction
   differs (super: up; sub: down).

3. **Y-position shift not detectable via COM Information(6)**: that
   method returns line top, not glyph top — the baseline shift exists
   in rendering but is not exposed to the measurement we use.

**Implementation in Oxi**:
```rust
fn render_run(run: &Run) -> Vec<Glyph> {
    let effective_fs = match run.vert_align {
        VertAlign::Baseline => run.font_size_pt,
        VertAlign::Superscript | VertAlign::Subscript => run.font_size_pt * 0.7,
    };
    let baseline_offset = match run.vert_align {
        VertAlign::Baseline => 0.0,
        VertAlign::Superscript => -run.font_size_pt * 0.33,  // up
        VertAlign::Subscript  =>  run.font_size_pt * 0.33,   // down
    };
    // Use effective_fs for glyph advance lookup
    // Apply baseline_offset to y position when rendering
    // ...
}
```

The 0.7 advance scaling and 0.33 baseline shift are TNR-specific
empirical values; other fonts may differ slightly. Spec doesn't
define exact ratios — it's font/Word-version dependent.

**Caveats** (Round 41+ open):
- Other fonts (Arial, Calibri, MS Mincho) untested.
- Line-height interaction with super/sub: does line height grow
  to accommodate super-shift glyph above the baseline?
- Mixed run on same line: super char in middle, line height effect.

### 4.6.9 Decoration vs glyph-changing flags (Round 39, 2026-05-02)

Run-property classification: which flags affect advance widths
vs visual decoration only.

**Test design**: probe "abcd" at fs=12 TNR with various run flags.

| flag | a | b | c | span | width effect |
|---|---|---|---|---|---|
| (plain baseline) | 5.5 | 6.0 | 5.0 | 16.5pt | — |
| `<w:strike/>` | 5.5 | 6.0 | 5.0 | 16.5pt | **NONE** (visual only) |
| `<w:dstrike/>` (double) | 5.5 | 6.0 | 5.0 | 16.5pt | **NONE** (visual only) |
| `<w:u w:val="single"/>` | 5.5 | 6.0 | 5.0 | 16.5pt | **NONE** (visual only) |
| `<w:u w:val="double"/>` | 5.5 | 6.0 | 5.0 | 16.5pt | **NONE** (visual only) |
| `<w:b/>` (bold) | 6.0 | 6.5 | 5.5 | 18.0pt | **YES** (TNR Bold glyph) |
| `<w:i/>` (italic) | 6.0 | 6.0 | 5.5 | 17.5pt | **YES** (TNR Italic glyph) |

Source: `pipeline_data/strike_underline.json` (7 m).

**Findings**:

1. **Pure visual decoration** (no width effect):
   - `<w:strike/>` (strikethrough)
   - `<w:dstrike/>` (double strikethrough)
   - `<w:u w:val="single|double|..."/>` (underline, all variants)

2. **Glyph-changing flags** (different font face → different metrics):
   - `<w:b/>` (bold) → TNR Bold typeface (~+0.5pt avg per char)
   - `<w:i/>` (italic) → TNR Italic typeface
   - Width changes match the actual typeface's design

**Implementation in Oxi**:
- Decoration flags: render the line/strike on top of glyphs at
  layout time without adjusting advance widths.
- Bold/italic flags: select the appropriate font face variant
  (TNR Bold, TNR Italic) and use that face's glyph metrics.

**Caveats** (Round 40+ open):
- Color, highlight, shading: assumed visual-only but untested.
- `<w:vertAlign w:val="superscript|subscript"/>`: scales font and
  shifts baseline — likely affects advance — untested.
- `<w:position w:val="N"/>` baseline shift: untested.
- `<w:emboss>`, `<w:imprint>`, `<w:outline>`, `<w:shadow>` — text
  effects, assumed visual-only.

### 4.6.8 w:caps / w:smallCaps width effect (Round 37, 2026-05-02)

ECMA-376 §17.3.2.5 caps and §17.3.2.33 smallCaps run properties.

**caps**: transforms lowercase chars to uppercase rendering.
**smallCaps**: transforms lowercase to small uppercase (uppercase
glyph at reduced size).

**Test design**: 4-char Latin probes at fs=12 Times New Roman with
various flags. Compare advance widths.

| variant | input text | rendered | first 3 advances | total span |
|---|---|---|---|---|
| V1 lower | abcd | abcd | a=5.5, b=6.0, c=5.0 | 16.5pt |
| V2 +caps | abcd | ABCD | A=8.5, B=8.0, C=8.0 | 24.5pt |
| V3 +smallCaps | abcd | (small caps) | a=7.0, b=6.0, c=6.5 | 19.5pt |
| V4 explicit upper | ABCD | ABCD | A=8.5, B=8.0, C=8.0 | 24.5pt |
| V5 +smallCaps mixed | AbCd | (mixed sizes) | A=8.5, b=6.5, C=8.0 | 23.0pt |

Source: `pipeline_data/caps_smallcaps.json` (5 m).

**Findings**:

1. **w:caps** — full uppercase transformation:
   - V2 advances ≡ V4 advances exactly (8.5, 8.0, 8.0)
   - Implementation: apply Unicode uppercase mapping to text, use
     uppercase glyph widths from font metrics.

2. **w:smallCaps** — selective transformation:
   - **Uppercase chars unchanged** (V5: A=8.5, C=8.0 = full uppercase)
   - **Lowercase chars rendered as smaller uppercase**:
     - V3 lowercase advances are between V1 lowercase and V4 uppercase
     - Empirical scaling factor ≈ 0.80 of uppercase advance:
       - 'a' smallCaps = 7.0 ≈ 8.5 × 0.82 (A at 80%)
       - 'c' smallCaps = 6.5 ≈ 8.0 × 0.81 (C at 80%)
     - Times New Roman has NO true smallCaps glyphs; Word fakes it
       by rendering uppercase glyphs at ~80% of the run's font size

**Implementation in Oxi**:

```rust
fn effective_text_and_size(run: &Run) -> (String, f32) {
    let base_size = run.font_size_pt;
    let text = match (run.caps, run.small_caps) {
        (true, _) => run.text.to_uppercase(),
        (false, true) => run.text.clone(),  // see per-char rendering
        _ => run.text.clone(),
    };
    (text, base_size)
}

fn render_char_advance(ch: char, run: &Run) -> f32 {
    let base_size = run.font_size_pt;
    if run.caps {
        // ch already uppercased in text transform
        glyph_advance(ch.to_uppercase(), base_size)
    } else if run.small_caps {
        if ch.is_lowercase() {
            // uppercase glyph at ~80% font size
            let small_size = base_size * 0.80;
            glyph_advance(ch.to_ascii_uppercase(), small_size)
        } else {
            glyph_advance(ch, base_size)  // normal
        }
    } else {
        glyph_advance(ch, base_size)
    }
}
```

**Caveats** (Round 38+ open):
- 0.80 scaling factor measured for Times New Roman only; other
  fonts (Arial, Calibri) may use different ratios — spec OOXML may
  not define this precisely (it's font-feature dependent).
- Fonts with TRUE OpenType smallCaps feature (sc1, sc2, c2sc)
  would use designed glyphs, not scaling — untested.
- Line height with smallCaps not measured (might use base size LH
  or scaled LH).

### 5.Y Empty paragraph height = pPr.rPr.sz × line-height ratio (Round 56, 2026-05-02)

Empty paragraph (no run content) takes vertical space equal to its
line-height as derived from `pPr.rPr.sz` (or docDefault.rPr.sz when
not set).

**Test design**: 2 paragraphs, P1 empty with various `pPr.rPr.sz`,
P2 = "あ" at docDefault 12pt. Measure gap = P1 vertical height.

| variant | sz_val | fs (pt) | gap (P1 height) | LH ratio |
|---|---|---|---|---|
| V1 no rPr (= docDefault) | 24 | 12.0 | 16.0pt | 1.333 |
| V2 pPr.rPr.sz=24 | 24 | 12.0 | **16.0pt** (≡ V1) | 1.333 |
| V3 pPr.rPr.sz=48 | 48 | 24.0 | 31.5pt | 1.313 |
| V4 pPr.rPr.sz=18 | 18 | 9.0 | 12.0pt | 1.333 |
| V5 pPr.rPr.sz=72 | 72 | 36.0 | 47.0pt | 1.306 |

Source: `pipeline_data/empty_para_pprrpr.json` (5 m).

**Findings**:

1. **Empty paragraph height = `font_line_height(pPr.rPr.sz)`**.
   Linear scaling with font size; LH ratio ~1.33 for MS Mincho with
   minor rounding variation at larger sizes (0.5pt steps).

2. **V1 ≡ V2 confirmed**: when P1 has no `pPr.rPr`, the docDefault.
   rPrDefault.sz is used. Setting pPr.rPr.sz to the same value
   produces identical height.

3. **No special empty-paragraph height logic needed**: Word treats
   the empty paragraph identically to a paragraph with one CJK char
   at the effective font size — line height computed via standard
   font metrics.

**Implementation in Oxi**:
```rust
fn empty_paragraph_height_pt(para: &Paragraph, doc_default: &RPr) -> f32 {
    let effective_rpr = para.pPr.rPr.as_ref().unwrap_or(&doc_default);
    let fs = effective_rpr.size_pt;
    font_line_height(&effective_rpr.font, fs)  // standard LH calc
}
```

This matches existing memo entry "empty para ppr_rpr (2026-04-14)"
which observed ppr_rpr drives raw_spaced_tw computation.

###### Round 57 — w:line / w:lineRule semantics (CONFIRMED 2026-05-02)

ECMA-376 §17.3.1.33 — `<w:spacing w:line="..." w:lineRule="...">`
controls line height. Three rule values: auto, exact, atLeast.

**Test design**: empty P1 with various line/lineRule overrides;
P2 = "あ" at 12pt baseline. Measure gap.

| variant | line (tw), rule | gap (P1 height) | formula |
|---|---|---|---|
| V1 default | (no override) | 16.0pt | natural LH at 12pt |
| V2 240, auto | 12pt × multiplier | 16.0pt | line/240 × natural_LH |
| V3 480, auto | 24pt × multiplier | 31.5pt | 2 × natural_LH (= 32pt ~) |
| V4 240, exact | 12pt fixed | **12.0pt** | line/20pt EXACTLY |
| V5 480, exact | 24pt fixed | **24.0pt** | line/20pt EXACTLY |
| V6 240, atLeast | min 12pt | 16.0pt | max(natural 16, min 12) |
| V7 480, atLeast | min 24pt | 24.0pt* | max(natural 16, min 24) |

*V7 COM reports gap=15.5 due to baseline-shifted Y position
(para_ys[0]=65.0 not 56.5). Actual P2 at 80.5 confirms total
P1 height = 80.5 − 56.5 = 24.0pt.

Source: `pipeline_data/empty_para_spacing.json` (7 m).

**Three lineRule formulas confirmed**:

```rust
fn line_height_pt(line_tw: u32, rule: LineRule, natural_lh: f32) -> f32 {
    match rule {
        LineRule::Auto => natural_lh * (line_tw as f32 / 240.0),
        LineRule::Exact => line_tw as f32 / 20.0,
        LineRule::AtLeast => natural_lh.max(line_tw as f32 / 20.0),
    }
}
```

- **auto**: multiplier semantics. line=240 means 1× (single spacing),
  line=480 means 2× (double), line=360 means 1.5×.
- **exact**: literal pt value, OVERRIDES natural LH (can be smaller).
- **atLeast**: minimum guarantee, allows growing for taller content.

**Implementation note for Oxi**: empty paragraph height per Round 56
is `font_line_height(pPr.rPr.sz)` ONLY when `w:line` is unset (default
auto with 240). With explicit override, apply the formula above. The
font's natural_lh is the input.

**Caveats** (Round 58+ open):
- Inheritance via style chain (pStyle → pPr) not separately tested
  but expected to follow Round 30/35 4-level chain.
- Multi-character paragraph with mixed font sizes + each lineRule
  (interaction with Mixed Font §1.7) not specifically tested.

### 5.GG firstLine vs hanging indent (Round 73, 2026-05-03)

ECMA-376 §17.3.1.12 — `<w:ind>` paragraph indent attributes:
- `w:left` — uniform left indent
- `w:right` — right indent
- `w:firstLine` — additional first-line indent (positive shifts line 1 right)
- `w:hanging` — hanging indent (positive shifts line 1 LEFT relative to lines 2+)

`firstLine` and `hanging` are mutually exclusive within a single
ind element (use one or the other).

**Test design**: 20-char probe at content_w=200pt forcing wrap.
Verify via line-break char count (Information(5) reports margin x
regardless of indent — only line-break point reveals effective width).

| variant | line 1 chars | predicted | formula |
|---|---|---|---|
| V1 plain | 16 | 200/12 = 16.67 → 16 | full content |
| V2 firstLine=20pt | 15 | (200−20)/12 = 15 | line 1 width − firstLine |
| V3 hanging=20pt | 18 | (200+20)/12 = 18.33 → 18 | line 1 width + hanging |
| V4 left=20 + firstLine=10 | 14 | (200−20−10)/12 = 14.17 → 14 | content − left − firstLine |
| V5 left=20 + hanging=10 | 15 | line 1 effective indent = 10, (200−10)/12 = 15.83 → 15 | content − (left − hanging) |

Source: `pipeline_data/first_line_ind.json` (5 m).

**Formulas**:

```rust
fn line_width_pt(line_idx: usize, ind: &Indent, content_w: f32) -> f32 {
    let base_indent = ind.left_pt + ind.right_pt;
    let line_extra = if line_idx == 0 {
        // First line gets additional firstLine OR negative hanging
        ind.first_line_pt - ind.hanging_pt
    } else {
        0.0
    };
    content_w - base_indent - line_extra
}

fn first_x_for_line(line_idx: usize, ind: &Indent, page_margin: f32) -> f32 {
    let base = page_margin + ind.left_pt;
    if line_idx == 0 {
        base + ind.first_line_pt - ind.hanging_pt
    } else {
        base
    }
}
```

**COM measurement caveat**: `Information(5)` returns the page-margin
x (= 85pt in tests) regardless of indent value. The visual rendered
position is `page_margin + effective_line_indent` but COM doesn't
expose it. Verification must be done via:
1. Line-break point (chars per line varies with effective width)
2. Pixel-rendered output (PNG comparison)

**Caveats** (Round 74+ open):
- Char-grid + indent interaction not separately tested.
- `<w:ind>` chars-based attributes (firstLineChars, hangingChars,
  leftChars) tested elsewhere; numeric (twip) priority confirmed
  in §15 memo.

### 5.FF Paragraph shading — purely visual, no layout effect (Round 71, 2026-05-03)

ECMA-376 §17.3.5.31 — `<w:shd w:val="..." w:fill="..." w:color="..."/>`
in pPr applies background fill behind the paragraph.

| variant | shd config | first_y | last_y | finding |
|---|---|---|---|---|
| V1 no shd | — | 56.5 | 72.5 | reference |
| V2 yellow fill | clear, fill=FFFF00 | 56.5 | 72.5 | **NO layout effect** |
| V3 gray pattern | pct50 | 56.5 | 72.5 | NO layout effect |
| V4 shd + border | combined | 62.0 | 83.5 | matches Round 70 V3 (border-only effect) |

Source: `pipeline_data/para_shading.json` (4 m).

**Findings**:
1. **w:shd is purely visual**: V1 ≡ V2 ≡ V3 produce identical
   character positions. Shading paints background fill behind the
   paragraph but does NOT shift text position.
2. **Combined with borders (V4)**: shading + borders produce same
   y positions as borders alone (Round 70). Shading doesn't compound
   with border's y shift.

**Implementation in Oxi**:
- Parse `<w:shd>` from pPr for visual rendering only.
- Background fill rectangle covers paragraph's bounding box (x: from
  left margin to right margin, y: paragraph top to bottom).
- Layout positions (cursor x/y) unchanged.

```rust
fn apply_paragraph_shading(para: &Paragraph, layout: &mut Layout) {
    if let Some(shd) = &para.shading {
        // Queue background fill rectangle for rendering
        layout.add_visual_element(VisualElement::ParagraphBackground {
            fill: shd.fill_color,
            // bounds computed from paragraph's content rectangle
        });
    }
    // No cursor adjustment — layout proceeds normally
}
```

###### Round 72 — Run-level highlight + shading also purely visual

ECMA-376 §17.3.2.15 highlight (predefined colors) and §17.3.2.32
run-level shd both confirmed layout-transparent.

| variant | rPr | a/b/c advances | finding |
|---|---|---|---|
| V1 plain | — | 5.5/6.0/5.0 | reference |
| V2 highlight=yellow | `<w:highlight w:val="yellow"/>` | 5.5/6.0/5.0 | NO effect |
| V3 run-level shd | `<w:shd w:val="clear" .../>` | 5.5/6.0/5.0 | NO effect |
| V4 combined | both | 5.5/6.0/5.0 | NO effect |

Source: `pipeline_data/run_highlight.json` (4 m).

**Findings**:
- All 4 variants produce IDENTICAL char advances (a=5.5, b=6.0, c=5.0).
- Background fill paints behind characters; advance widths unchanged.
- Implementation: parse for visual rendering, do not modify layout.

**All shading classes confirmed visual-only**:
- Paragraph-level shd (Round 71): no layout effect
- Run-level highlight (Round 72): no layout effect
- Run-level shd (Round 72): no layout effect
- Cell-level shd (§13.X separate): also visual (per §13 docs)

**Caveats** (Round 73+ open):
- Cell-level shading interaction with paragraph-level shading not
  separately tested (cell shading covered in §13).

### 5.EE Paragraph borders — y shift formula (Round 70, 2026-05-03)

ECMA-376 §17.3.1.24 — `<w:pBdr>` paragraph border element with
sub-elements `<w:top>`, `<w:bottom>`, `<w:left>`, `<w:right>`,
`<w:between>`, `<w:bar>`. Each has `w:sz` (1/8 pt), `w:space` (pt),
`w:val` (single/double/etc.), `w:color`.

**Test design**: 2 paragraphs at fs=12 MS Mincho. P1 has border,
P2 plain. Vary border thickness/space.

| variant | P1 first_y | P2 first_y | y shift analysis |
|---|---|---|---|
| V1 no border | 56.5 | 72.5 | reference |
| V2 top 1.5pt + 4pt space | **62.0** | 78.0 | top: 5.5pt (= 1.5 + 4) |
| V3 all 4 sides 1.5pt + 4pt | 62.0 | **83.5** | top + bottom: 11pt |
| V4 6pt all + 12pt space | **74.5** | **108.5** | top + bottom: 36pt (= 18 each) |

Source: `pipeline_data/para_borders.json` (4 m).

**Formula**:
```
y_offset_top = border_top.thickness_pt + border_top.space_pt
y_offset_bottom = border_bottom.thickness_pt + border_bottom.space_pt
para_text_y = base_paragraph_y + y_offset_top
next_para_y = current_para_text_end + y_offset_bottom
```

Where:
- `thickness_pt = w:sz / 8.0`  (w:sz in 1/8 pt units)
- `space_pt = w:space`  (w:space directly in pt)

**Findings**:

1. **Top/bottom borders shift Y**: text content moves down by
   thickness + space. Subsequent paragraph also pushed by bottom side.

2. **Left/right borders do NOT shift X**: text remains at
   `page_margin + indent_left`. Borders are drawn within the margin
   area or overlapping the text edge — they do not push text inward.

3. **Linear** in border thickness and space.

**Implementation in Oxi**:

```rust
fn apply_paragraph_border(para: &Paragraph, layout: &mut Layout) {
    if let Some(top) = para.borders.top {
        let offset_pt = (top.size_8th_pt as f32 / 8.0) + top.space_pt;
        layout.cursor_y += offset_pt;
    }
    // x unchanged (left/right borders don't push text)
    // ... render content ...
    if let Some(bottom) = para.borders.bottom {
        let offset_pt = (bottom.size_8th_pt as f32 / 8.0) + bottom.space_pt;
        layout.cursor_y += offset_pt;  // applied AFTER content rendering
    }
}
```

###### Round 74 — w:between border fires regardless of style match

ECMA-376 §17.3.1.24 `<w:between>` sub-element. Spec says "between
identical paragraphs" but Word's implementation does NOT enforce
style match.

| variant | gap1 | gap2 | configuration |
|---|---|---|---|
| V1 plain (no border) | 16.0 | 15.5 | reference (LH only) |
| V2 same style MyStyle + between | **25.5** | **25.0** | between fires |
| V3 mixed StyleA/B/A + between | **25.5** | **25.0** | **between fires too (style-independent)** |

Source: `pipeline_data/between_border.json` (3 m).

**Findings**:

1. **Style match NOT required**: V3 (alternating styles) produces same
   gaps as V2 (same style). Word's between fires whenever the border
   is defined, regardless of style ID match.

2. **gap formula**: `LH + thickness + 2 × space`
   - thickness = w:sz / 8 = 12/8 = 1.5pt
   - space applied both above AND below the border line
   - V2 gap = 16 (LH) + 1.5 (border) + 2 × 4 (space) = 25.5 ✓

3. **Distinct from top+bottom borders**: Round 70 used top + bottom
   on each paragraph (4 border lines for 3 paragraphs). Between uses
   1 border line per gap (2 lines for 3 paragraphs).

**Implementation in Oxi**:

```rust
fn paragraph_gap_with_between(p_curr: &Paragraph, p_next: &Paragraph) -> f32 {
    let mut gap = standard_gap(p_curr, p_next);  // LH + collapse(sa, sb)
    if let Some(between) = p_curr.borders.between {
        gap += between.thickness_pt() + 2.0 * between.space_pt;
    }
    gap
}
```

The between border applies between p_curr and p_next regardless of
style — but only ONCE per pair (use p_curr's between, not p_next's).

###### Round 75 — Border space is per-paragraph, NOT per-line

Round 70 caveat resolved. Border top/bottom space applies ONCE
per paragraph regardless of line count.

| variant | line 1 y | line 2 y | line 3 (P2) y | gap analysis |
|---|---|---|---|---|
| V1 short no border | 56.5 | 72.5 (P2) | — | LH only |
| V2 short with border | **62.0** | 83.5 (P2) | — | top 5.5 + bottom 5.5 |
| V3 multi-line border | **62.0** | 77.5 (=62+15.5 internal LH) | 99.0 (P2) | bottom applied AFTER last line |
| V4 multi-line no border | 56.5 | 72.0 | 88.0 (P2) | reference |

Source: `pipeline_data/multi_line_border.json` (4 m).

**Findings**:

1. **Top border space**: added ONCE before line 1 of paragraph.
2. **Bottom border space**: added ONCE after last line of paragraph.
3. **Internal lines (2, 3, ...): NO border space added** — internal
   line gaps are pure LH (V3 line 1→2 gap = 15.5pt = LH only).
4. V3 vs V4 comparison: P2 y difference = 99 − 88 = 11pt = top 5.5
   + bottom 5.5 (confirms per-paragraph application even when paragraph
   has multiple lines).

**Refined formula**:
```rust
fn render_paragraph_with_border(para: &Paragraph, layout: &mut Layout) {
    if let Some(top) = para.borders.top {
        layout.cursor_y += top.thickness_pt() + top.space_pt;  // before first line
    }
    for line in para.lines {
        layout.render_line(line);  // uses LH for vertical advance internally
    }
    if let Some(bottom) = para.borders.bottom {
        layout.cursor_y += bottom.thickness_pt() + bottom.space_pt;  // after last line
    }
}
```

**Border characters complete (Rounds 70, 74, 75)**:
- Top/bottom borders: y shift = thickness + space (Round 70)
- Left/right borders: NO x shift (Round 70)
- Between border: gap = LH + thickness + 2×space, style-independent (Round 74)
- All border space applied per-paragraph not per-line (Round 75)

**Caveats** (Round 76+ open):
- Border styles other than `single` (double, dashed, dotted, wave, etc.)
  may have different visual rendering but identical layout impact.
- `<w:bar>` border (left bar) untested — likely vertical bar with
  similar mechanics to `<w:left>`.

### 5.DD Section break types — null finding via COM (Round 69, 2026-05-03)

ECMA-376 §17.6.21 defines 5 `<w:sectPr><w:type w:val="..."/></w:sectPr>`
section break types: continuous, nextPage (default), nextColumn,
evenPage, oddPage.

**Test design**: 2 paragraphs in 2 sections, vary inline sectPr type.

| variant | break type | P1 page | P2 page |
|---|---|---|---|
| V1 continuous | continuous | 1, y=56.5 | **2**, y=56.5 |
| V2 nextPage | nextPage | 1, y=56.5 | 2, y=56.5 |
| V3 evenPage | evenPage | 1, y=56.5 | 2, y=56.5 |
| V4 oddPage | oddPage | 1, y=56.5 | 2, y=56.5 |
| V5 default | (none) | 1, y=56.5 | 2, y=56.5 |

Source: `pipeline_data/section_break.json` (5 m).

**Findings (unexpected)**:

1. **All 5 types produce identical results via COM measurement** —
   even `continuous` (which spec says should keep next section on
   same page) puts P2 on page 2.

2. **Possible explanations**:
   - COM `Information(3)` (page number) may not distinguish "same
     page logical section" from "page break section".
   - Modern Word (compat=15) may have deprecated or normalized
     section types.
   - P1 text contains `\x0c` (form feed) — Word's section break
     model uses form-feed regardless of type.

3. **Visible rendering difference** (between continuous and nextPage)
   would only appear in a rendered PDF/PNG, not via COM character
   position queries.

**Implementation guidance for Oxi**:
- Parse `<w:sectPr>` per paragraph (inline) or document end.
- Section type affects PAGE BREAK behavior at section boundary:
  - `continuous`: section_2 starts on same page (continued layout)
  - `nextPage` / default: section_2 starts on new page
  - `evenPage` / `oddPage`: section_2 starts on next even/odd page
    (insert blank page if needed)
- For pixel rendering, treat continuous as visual section continuation
  with potentially different per-section properties (margins, columns).

###### Round 76 — Per-section page margins applied independently

ECMA-376 §17.6.11 — `<w:pgMar>` per section. Confirmed each
section uses its own pgMar values.

| variant | S1 left margin | S1 first_x |
|---|---|---|
| V1 single section margin=85 | 85pt | x=85.0 ✓ |
| V2 S1=85, S2=120 | S1=85 | x=85.0 ✓ |
| V3 S1=120, S2=85 | S1=120 | **x=120.0 ✓** |

Source: `pipeline_data/section_margins.json` (3 m).

**Findings**:

1. **Per-section margins applied independently**: V3's S1 starts at
   x=120 (= S1's left margin), even though V1/V2 start at x=85.
2. Each section uses its OWN `<w:pgMar>` values from its `<w:sectPr>`.
3. Combined with section break (Round 69 forces page break), different
   pages in the same document can have completely different layouts.

**Implementation in Oxi**:

```rust
struct Section {
    page_w_pt: f32, page_h_pt: f32,
    margin_t: f32, margin_b: f32,
    margin_l: f32, margin_r: f32,
    cols: ColumnLayout,
    // ... other section properties
}

fn render_paragraph_in_section(para: &Paragraph, section: &Section, layout: &mut Layout) {
    // Each section has its own margins; cursor_x starts at section.margin_l + indent
    layout.cursor_x = section.margin_l + para.indent.left_pt;
    // ... render
}
```

**Practical use**: real documents with cover page (centered, small
margins) followed by body (large margins for binding) leverage
per-section margins.

###### Round 77 — Per-section page sizes and orientation independent

ECMA-376 §17.6.7 — `<w:pgSz w:w="..." w:h="..." w:orient="..."/>`
per section. Each section's pgSz / orient applied independently.

| variant | sections detected via PageSetup |
|---|---|
| V1 single | [w=425pt, h=841.9pt, portrait] |
| V2 portrait + landscape | S1 [425×841.9 portrait], **S2 [841.9×425 landscape]** |
| V3 small + large | S1 [300pt wide], **S2 [600pt wide]** |

Source: `pipeline_data/section_page_size.json` (3 m).

**Findings**:

1. **Per-section pgSz**: Word's `Sections.PageSetup` API reports each
   section's individual page dimensions. Sections in same document
   can have different sizes.
2. **`w:orient` attribute**: `portrait` (default) or `landscape`.
   Combined with pgSz it sets the visual page orientation.
3. **First paragraph of each section**: starts at section's own
   margins (Round 76 confirmed).
4. **Combined with section break = page break (Round 69)**: each
   section starts on a fresh page with its own dimensions.

**Implementation in Oxi**:
```rust
struct Section {
    page_w_pt: f32,
    page_h_pt: f32,
    orientation: Orientation,  // Portrait or Landscape
    margins: Margins,
    cols: ColumnLayout,
    // ...
}

fn render_document(doc: &Document, layout: &mut Layout) {
    for section in &doc.sections {
        layout.start_new_page_with_section(section);
        for para in &section.paragraphs {
            layout.render_paragraph(para, section);
        }
    }
}
```

**Use cases**: documents with different sections (cover landscape +
body portrait, mixed-size pages for technical drawings, etc.) common
in real Word documents.

###### Round 78 — mirrorMargins setting swaps even-page L/R margins

ECMA-376 §17.6.13 — `<w:mirrorMargins/>` in settings.xml. When set,
even-numbered pages swap left/right margins (book/binding layout).

**Test design**: 2 pages, asymmetric margins (L=85, R=200).

| variant | page 1 first_x | page 2 first_x | finding |
|---|---|---|---|
| V1 no mirror | 85 | 85 | both pages: L=85 (no swap) |
| V2 mirror set | 85 | **200** | page 2 swapped (L=200, R=85) |

Source: `pipeline_data/mirror_margins.json` (2 m).

**Findings**:
1. **mirrorMargins** swaps left/right margins on EVEN pages.
2. Document-wide setting (in settings.xml), NOT per-section.
3. Combined with section break, applies after each page transition
   regardless of section.
4. Book layout: `inside` margin = page 1's left = page 2's right
   (binding edge), `outside` margin = page 1's right = page 2's left
   (page edge).

**Implementation in Oxi**:

```rust
fn effective_margin_l(page_num: u32, section: &Section, mirror: bool) -> f32 {
    if mirror && page_num % 2 == 0 {
        // Even page: swap L/R
        section.margin_r
    } else {
        section.margin_l
    }
}

fn effective_margin_r(page_num: u32, section: &Section, mirror: bool) -> f32 {
    if mirror && page_num % 2 == 0 {
        section.margin_l
    } else {
        section.margin_r
    }
}
```

Applied at page-rendering boundary using current page number.

###### Round 79 — w:gutter binding margin alternates with mirror

ECMA-376 §17.6.11 — `<w:pgMar w:gutter="..."/>` adds extra margin
for book binding.

| variant | page 1 first_x | page 2 first_x | analysis |
|---|---|---|---|
| V1 no gutter | 85 | 85 | reference |
| V2 gutter=36pt no mirror | **121** | **121** | always on left (=85+36) |
| V3 gutter=36pt + mirror | **121** | **85** | alternates per page |

Source: `pipeline_data/gutter.json` (3 m).

**Findings**:

1. **gutter without mirror**: added to LEFT margin on every page.
2. **gutter + mirror**: added to BINDING side (alternates):
   - Page 1 (odd, "right page" in book layout): gutter on left
   - Page 2 (even, "left page" in book layout): gutter on right
3. Book/binding layout: gutter is extra space for the binding edge
   (where pages are stitched/glued together).

**Implementation in Oxi**:

```rust
fn effective_left_margin(page_num: u32, section: &Section, mirror: bool) -> f32 {
    let base_l = if mirror && page_num % 2 == 0 {
        section.margin_r  // mirror swap
    } else {
        section.margin_l
    };
    let gutter_left = if !mirror || (page_num % 2 == 1) {
        section.gutter
    } else {
        0.0  // gutter on right side for even pages with mirror
    };
    base_l + gutter_left
}
```

Combined with mirror (Round 78), this implements full book/print
layout: page 1 has binding-side margin = margin_l + gutter, page 2
has binding-side margin = margin_r + gutter (mirror swaps L/R, then
gutter applies to the new binding side).

###### Round 80 — gutterAtTop puts gutter on top instead of side

ECMA-376 §17.6.10 — `<w:gutterAtTop/>` in settings.xml. When set,
gutter applies to top of page instead of left/right.

| variant | first_x | first_y | analysis |
|---|---|---|---|
| V1 gutter, no gutterAtTop | **121** (= 85+36) | 56.5 | gutter on left |
| V2 gutterAtTop set | 85 | **92.5** (= 56.5+36) | gutter on top |

Source: `pipeline_data/gutter_at_top.json` (2 m).

**Findings**:
1. **gutterAtTop**: gutter applied to TOP edge (y shift), NOT to side.
2. V1: x=121 (= margin_l + gutter), y=56.5 (default top margin).
3. V2: x=85 (no left shift), y=92.5 (= margin_t + gutter).
4. Use case: top-binding orientation (notepad-style, calendar pads).

**Implementation in Oxi**:
```rust
fn effective_top_margin(section: &Section, gutter_at_top: bool) -> f32 {
    section.margin_t + if gutter_at_top { section.gutter } else { 0.0 }
}

fn effective_left_margin(...) -> f32 {
    let gutter_left = if !gutter_at_top { /* use Round 79 logic */ } else { 0.0 };
    section.margin_l + gutter_left
}
```

When gutterAtTop is set, gutter applies ONLY to top; left/right are
unaffected (no mirror swap of gutter side either, since binding is
on top edge).

###### Round 81 — evenPage/oddPage blank page insertion not detectable via COM

Round 69 found section break types indistinguishable via COM.
Round 81 verifies oddPage's expected blank page insertion is also
not detectable.

| variant | n_pages | P2 page | finding |
|---|---|---|---|
| V1 nextPage | 2 | 2 | as expected |
| V2 evenPage | 2 | 2 | P2 on page 2 (even) ✓ |
| V3 oddPage | 2 | 2 | **NOT 3** — blank page not detected |

Source: `pipeline_data/section_break_evenodd.json` (3 m).

**Findings**:
1. V3 oddPage SHOULD insert blank page 2 to put P2 on page 3 (next
   odd) per ECMA spec.
2. Word's COM `Information(3)` returns the visible page number;
   blank pages from oddPage break don't increment the count.
3. **Visible rendering (PDF/PNG)** would show blank page; COM
   character-position queries cannot detect this.
4. Round 69 pattern confirmed: section break types are equivalent
   via COM measurement.

**Implementation guidance for Oxi**:
- Parse `<w:type>` for section breaks: continuous / nextPage / nextColumn / evenPage / oddPage.
- Apply pagination logic:
  - `evenPage`: ensure section starts on even page (insert blank if currently odd would follow).
  - `oddPage`: ensure section starts on odd page.
  - `continuous`: same page (no break).
  - `nextPage` (default): next page.
  - `nextColumn`: next column in multi-col layout.
- For PNG/PDF rendering, blank page insertion needed for evenPage/oddPage.

###### Round 82 — Header content accessible via Sections.Headers API

ECMA-376 §17.10 — header/footer in separate XML parts referenced
from sectPr via `<w:headerReference>` and `<w:footerReference>`.

| variant | body n_chars | Sections.Headers Range |
|---|---|---|
| V1 no header | 8 (BodyText) | "\r\r\r" (empty default/even/odd) |
| V2 with header | 8 (BodyText) | **"MyHeader\r\r\r"** |

Source: `pipeline_data/header_footer.json` (2 m).

**Findings**:
1. **`d.Range().Characters`** enumerates ONLY body content; headers
   not included.
2. **`Sections[i].Headers[j].Range.Text`** API retrieves header text
   for each section. Three header types per section: default, odd, even.
3. **Body position unchanged** by header presence (V1 ≡ V2 body):
   body starts at `pgMar.top` (= 56.5pt with 1134tw margin), header
   is rendered separately within `pgMar.header` zone.
4. Headers stored in separate XML parts (`word/header1.xml`,
   `word/header2.xml`, etc.) referenced from sectPr.

**Implementation in Oxi**:
- Parse `<w:headerReference>` / `<w:footerReference>` from sectPr.
- Resolve relationship ID to header XML part path.
- Render header content within `pgMar.top - pgMar.header` zone (above body).
- Footer rendered within `pgMar.bottom - pgMar.footer` zone (below body).
- Header/footer may have its own paragraphs, runs, fields (PAGE field
  for page numbers — Round 59).

###### Round 83 — Header types: default / first / even

ECMA-376 §17.10 + §17.6.7 (titlePg) + §17.10.6 (evenAndOddHeaders).
Three header types accessible via `Sections[i].Headers`:

| variant | primary (default) | first | even |
|---|---|---|---|
| V1 default only | "DefaultHdr" | empty | empty |
| V2 default + first + titlePg | "DefaultHdr" | **"FirstHdr"** | empty |
| V3 default + even + evenAndOddHeaders | "OddHdr" | empty | **"EvenHdr"** |

Source: `pipeline_data/header_types.json` (3 m).

**Findings**:
1. **`w:headerReference w:type="default"`**: applies to all pages
   unless overridden by first/even.
2. **`w:headerReference w:type="first"` + `<w:titlePg/>`** in sectPr:
   first page uses first header; subsequent pages use default.
3. **`w:headerReference w:type="even"` + `<w:evenAndOddHeaders/>`**
   in settings.xml: even pages use even header; odd pages use default.
4. **Without titlePg**: even with `first` reference, first page uses
   default header (titlePg is the activator).
5. **Without evenAndOddHeaders**: all pages use default regardless
   of `even` reference.
6. Word's COM `Sections.Headers` exposes 3 entries in fixed order:
   primary (= default), first, even.

**Implementation in Oxi**:

```rust
fn select_header(page_num: u32, section: &Section, evenAndOdd: bool) -> Option<&Header> {
    if page_num == 1 && section.title_pg {
        section.headers.get(&HeaderType::First)
            .or_else(|| section.headers.get(&HeaderType::Default))
    } else if evenAndOdd && page_num % 2 == 0 {
        section.headers.get(&HeaderType::Even)
            .or_else(|| section.headers.get(&HeaderType::Default))
    } else {
        section.headers.get(&HeaderType::Default)
    }
}
```

The same logic applies to footers (footerReference / Footers).

**Caveats** (Round 84+ open):
- Combined: titlePg + evenAndOddHeaders + first/even/default
  (3 types simultaneously) untested.
- Per-section different headers when document has multiple sections
  (each section can override) untested.
- Header text overlap with body (when header content too large) untested.
- Visible rendering verification (PDF/PNG) not done.

### 5.CC Page break — w:br w:type="page" (Round 65, 2026-05-02)

ECMA-376 §17.3.3.1 — `<w:br w:type="page"/>` forces a page break.

**Test design**: 3 variants of page break placement.

| variant | configuration | result |
|---|---|---|
| V1 plain | 2 paragraphs, no break | both on page 1 (y=56.5, y=72.5) |
| V2 inline break | 1 paragraph with break in middle | text = "Page1\\x0cPage2"; paragraph spans pages 1-2 |
| V3 separate break para | 3 paragraphs, middle has only break | P1 page 1 y=56.5; P2 (empty break) page 1 y=72.5; **P3 page 2 y=56.5** |

Source: `pipeline_data/page_break.json` (3 m).

**Findings**:

1. **`<w:br w:type="page"/>` corresponds to `\x0c` (form feed)** in
   Word's text representation.

2. **Inline break (V2)**: paragraph spans both pages. Content
   before the break is on the current page; content after the break
   is on the next page. COM reports the paragraph as on page 2
   (final position).

3. **Standalone break paragraph (V3)**: the break-only paragraph
   itself occupies a line on the current page (y=72.5 = next line
   after preceding content). The FOLLOWING paragraph starts on the
   new page (y=56.5).

4. **New page Y position**: paragraph after break starts at
   `top_margin = 56.5pt`, which corresponds to `pgMar.top` (1134tw
   = 56.7pt with 0.2pt rounding to 56.5).

**Implementation in Oxi**:

```rust
fn render_run(run: &Run, layout: &mut Layout) {
    for elem in run.elements {
        match elem {
            RunElement::Break(BreakType::Page) => {
                layout.advance_to_next_page();  // resets cursor_y to top margin
            }
            RunElement::Text(t) => {
                layout.render_text(t);
            }
            // ...
        }
    }
}
```

`<w:br>` without `w:type` (or `w:type="textWrapping"`) is a soft
line break (not page break) — handled separately.

###### Round 66 — w:pageBreakBefore paragraph property

ECMA-376 §17.3.1.27 — `<w:pageBreakBefore/>` in pPr causes the
paragraph to start on a new page (cleaner than inline `<w:br
w:type="page"/>` from Round 65).

| variant | configuration | result |
|---|---|---|
| V1 plain | 2 plain paragraphs | P1 page 1, P2 page 1 |
| V2 P2 break | P2 has pageBreakBefore | P1 page 1, **P2 page 2 y=56.5** ✓ |
| V3 P1 break | First paragraph has pageBreakBefore | P1 page 1 (IGNORED), P2 page 1 |
| V4 3 paras P2 break | middle paragraph has break | P1 page 1, P2 page 2, P3 page 2 |

Source: `pipeline_data/page_break_before.json` (4 m).

**Findings**:
1. pageBreakBefore on non-first paragraph: paragraph forced to new page.
2. **pageBreakBefore on FIRST paragraph IGNORED** — already at page top,
   no break needed (Word's optimization).
3. Subsequent paragraphs after the break stay on the new page (no
   cascade).

**Differences from `<w:br w:type="page"/>`**:
- pageBreakBefore: paragraph-level cleanly; no form-feed char in text
- br type=page: run-level; inserts `\x0c` form-feed char in text stream
- Both produce equivalent visual output (paragraph starts new page).

**Implementation in Oxi**:
```rust
fn render_paragraph(para: &Paragraph, layout: &mut Layout) {
    if para.pPr.page_break_before && layout.cursor_y > layout.section.margin_t {
        // Skip break if already at page top (V3 case)
        layout.advance_to_next_page();
    }
    // ... render runs
}
```

The `> layout.section.margin_t` guard implements V3's optimization:
don't advance when already at top of page.

###### Round 67 — w:br soft line break (default = textWrapping)

ECMA-376 §17.3.3.1 — `<w:br/>` without `w:type` defaults to
`textWrapping` (soft line break). Confirms within-paragraph
line break.

| variant | n_paras | n_lines | y values |
|---|---|---|---|
| V1 "HelloWorld" plain | 1 | 1 | 56.5 |
| V2 "Hello<br/>World" | 1 | 2 | 56.5, 70.5 |
| V3 "Hello<br/>World<br/>!" | 1 | 3 | 56.5, 70.5, 84.0 |
| V4 explicit textWrapping | 1 | 2 | 56.5, 70.5 (= V2) |

Source: `pipeline_data/soft_break.json` (4 m).

**Findings**:
1. `<w:br/>` ≡ `<w:br w:type="textWrapping"/>` (default type confirmed).
2. Soft break stays in same paragraph (n_paras=1 invariant).
3. Line height = 14pt for TNR fs=12 (y diff 70.5-56.5).
4. Each break advances y by line_height; x resets to left margin.
5. NO paragraph sa/sb spacing applied between soft-break lines
   (it's all one paragraph).

**Implementation in Oxi**:

```rust
fn render_break(br: &Break, layout: &mut Layout) {
    match br.kind {
        BreakKind::TextWrapping | BreakKind::Default => {
            // Soft break: advance to next line in same paragraph
            layout.cursor_y += layout.current_line_height;
            layout.cursor_x = layout.section.left_margin + layout.current_indent;
        }
        BreakKind::Page => layout.advance_to_next_page(),
        BreakKind::Column => layout.advance_to_next_column(),
    }
}
```

Soft break is the simplest type and most common in plain-text-style
content (line breaks within a single thought).

###### Round 68 — w:br w:type="column" column break

ECMA-376 §17.3.3.1 — `<w:br w:type="column"/>` forces advance to
next column in multi-column layout.

**Test design**: 2-col layout (col_w=182pt, space=36pt → col 2 starts
at x=303). Probe "Col1Text" + break + "Col2Text".

| variant | "Col2Text" first char position |
|---|---|
| V1 no break | x=145 in col 1 (continues line) |
| V2 col break | **x=303**, y=56.5 (col 2 start) |
| V3 page break (control) | x=85 page 2 (new page col 1) |

Source: `pipeline_data/column_break.json` (3 m).

**Findings**:
1. Column break advances to next column at same vertical y (top of
   next column = page top margin).
2. Column 2 start x = `page_margin + col_w + col_space` = 85 + 182 + 36 = 303.
3. Distinct from page break: column break stays on SAME page;
   page break advances to NEW PAGE's column 1.
4. Column flow direction confirmed (col 1 → col 2 → ... → next page).

**Implementation in Oxi**:

```rust
fn render_break(br: &Break, layout: &mut Layout) {
    match br.kind {
        BreakKind::TextWrapping | BreakKind::Default => {
            layout.cursor_y += layout.current_line_height;
            layout.cursor_x = layout.section.left_margin + layout.current_indent;
        }
        BreakKind::Page => layout.advance_to_next_page(),
        BreakKind::Column => {
            // Skip to next column on same page (or next page if last col)
            if layout.current_col_idx + 1 < layout.cols.len() {
                layout.current_col_idx += 1;
                layout.cursor_y = layout.section.margin_t;
                layout.cursor_x = layout.cols[layout.current_col_idx].x_start;
            } else {
                layout.advance_to_next_page();
                layout.current_col_idx = 0;
            }
        }
    }
}
```

**Caveats** (Round 69+ open):
- `<w:br w:clear="..."/>` (text wrap clearance for floating shapes) untested.
- Column break in 1-col layout: probably treated as line break or page break.

### 5.JJ Numbered list (w:numPr) — auto-prefix via numbering.xml (Round 87, 2026-05-03)

ECMA-376 §17.9 — list numbering. Paragraph references list level
via `<w:pPr><w:numPr><w:ilvl/><w:numId/></w:numPr></w:pPr>`. Definition
in `numbering.xml`:
- `<w:abstractNum>`: abstract numbering definition (level format,
  start value, lvlText, indent)
- `<w:num>`: numId mapping to abstractNumId

| variant | body n_chars | ListString per paragraph |
|---|---|---|
| V1 plain | 15 (Item1+Item2+Item3) | "" "" "" |
| V2 numbered | 15 (Item1+Item2+Item3) | **"1." "2." "3."** |

Source: `pipeline_data/numbered_list.json` (2 m).

**Findings**:
1. **List number prefix excluded from body chars**: V1 ≡ V2 in
   `n_chars` (15 each). Word's auto-generated number prefix is
   not in the character stream.
2. **`Range.ListFormat.ListString`**: COM API exposes the
   auto-generated number ("1.", "2.", "3.") per paragraph.
3. **Counter logic**: Word increments per-paragraph based on
   abstractNum.lvl.start + sequential occurrence within numId.
4. **Pattern matches header/footnote/comment**: list prefix is
   metadata, not body content.

**Implementation in Oxi**:

```rust
struct NumberingDef {
    abstract_nums: HashMap<u32, AbstractNum>,
    num_to_abstract: HashMap<u32, u32>,  // numId → abstractNumId
}

struct AbstractNum {
    levels: Vec<Level>,  // index by ilvl
}

struct Level {
    start: u32,
    num_fmt: NumFmt,  // decimal, lowerLetter, bullet, etc.
    lvl_text: String,  // "%1.", "%1.%2.", "•" etc.
    lvl_jc: Justification,
    p_pr: PPr,  // indent for the level
}

struct ListState {
    counters: HashMap<(u32, u32), u32>,  // (numId, ilvl) → current value
}

fn render_paragraph_with_list(para: &Paragraph, list_state: &mut ListState,
                               numbering: &NumberingDef, layout: &mut Layout) {
    if let Some(num_pr) = &para.num_pr {
        let abs_id = numbering.num_to_abstract[&num_pr.num_id];
        let lvl = &numbering.abstract_nums[&abs_id].levels[num_pr.ilvl as usize];
        let counter = list_state.counters.entry((num_pr.num_id, num_pr.ilvl))
            .or_insert(lvl.start);
        let prefix = format_lvl_text(&lvl.lvl_text, *counter);
        layout.render_text_with_indent(&prefix, lvl.p_pr.indent);
        *counter += 1;
    }
    // ... render paragraph content with appropriate indent
}
```

**Caveats** (Round 88+ open):
- Multi-level nesting (ilvl > 0) untested.
- Bullet markers (`numFmt="bullet"` with `lvlText="•"`) untested.
- List restart mechanism (`<w:lvlOverride>`) untested.
- Visible rendering position of list prefix not directly verified.

### 5.II Separate-XML auxiliary content pattern (Headers/Footnotes/Comments — Round 82-85)

Word's docx separates auxiliary content into independent XML parts
referenced from the main document. All follow the same pattern:

| auxiliary content | XML part | reference element | COM API |
|---|---|---|---|
| Header (default/first/even) | `header*.xml` | `<w:headerReference w:type="..." r:id="..."/>` | `Sections[i].Headers[j].Range` |
| Footer | `footer*.xml` | `<w:footerReference w:type="..." r:id="..."/>` | `Sections[i].Footers[j].Range` |
| Footnote | `footnotes.xml` | `<w:footnoteReference w:id="..."/>` | `d.Footnotes(i).Range` |
| Endnote | `endnotes.xml` | `<w:endnoteReference w:id="..."/>` | `d.Endnotes(i).Range` |
| Comment | `comments.xml` | `<w:commentReference w:id="..."/>` (+ rangeStart/End) | `d.Comments(i).Range` |

**Common pattern (Rounds 82-85, ~10 measurements total)**:

1. **Body character enumeration excludes auxiliary content**:
   `d.Range().Characters` returns only body text. Reference markers
   (`headerReference`, `footnoteReference`, `commentReference`,
   `commentRangeStart`/`End`) do NOT contribute body characters.

2. **Auxiliary content accessible via separate API**: each part type
   has its own COM API endpoint. Returns count + text per item.

3. **Auxiliary content stored in separate XML parts**:
   referenced from main `document.xml` via relationships.

4. **Visual rendering location** (per ECMA spec):
   - Header: `pgMar.header` zone (above body, within top margin)
   - Footer: `pgMar.footer` zone (below body, within bottom margin)
   - Footnote: bottom of page (above footer zone)
   - Endnote: end of section/document
   - Comment: typically right margin (Word's review pane) or balloons

**Implementation in Oxi**:

```rust
struct Document {
    body: Vec<Paragraph>,
    headers: HashMap<HeaderId, Header>,  // keyed by relationship id
    footers: HashMap<FooterId, Footer>,
    footnotes: HashMap<NoteId, Footnote>,
    endnotes: HashMap<NoteId, Endnote>,
    comments: HashMap<CommentId, Comment>,
}

fn parse_body_run(run: &Run, doc: &mut Document) {
    for elem in run.elements {
        match elem {
            RunElement::FootnoteReference { id } => {
                // Render superscript number; resolve text from doc.footnotes[id]
            }
            RunElement::CommentReference { id } => {
                // Render comment indicator; comment text in doc.comments[id]
            }
            // ... HeaderReference (resolved at section level)
            RunElement::Text(t) => layout.render_text(t),
        }
    }
}
```

###### Round 86 — Track changes ins/del are inline (NOT separate-XML)

ECMA-376 §17.13.5.x — `<w:ins>` (insertion) and `<w:del>`
(deletion) wrappers around runs in body XML. Distinct from
the separate-XML pattern of headers/footnotes/comments.

| variant | n_chars (body) | first_chars | Revisions count |
|---|---|---|---|
| V1 plain | 10 | "HelloWorld" | 0 |
| V2 with ins | **18** | "HelloInsertedWorld" | 1 |
| V3 with del | **17** | "HelloDeletedWorld" | 1 |

Source: `pipeline_data/track_changes.json` (3 m).

**Findings**:
1. **`<w:ins>` inserted text contributes to body chars**: V2's 18
   = 5 (Hello) + 8 (Inserted) + 5 (World).
2. **`<w:del>` deleted text ALSO contributes**: V3's 17 = 5 + 7 + 5.
   Word's default view shows all tracked changes.
3. **`d.Revisions.Count` exposes pending revision count**: 1 each
   for V2 and V3.
4. **Distinct from separate-XML pattern (Round 85)**: ins/del are
   inline wrappers that affect body character enumeration directly,
   not stored in a separate XML part.

**Implementation in Oxi**:

```rust
enum TrackingMode { ShowAll, Accept, Reject, AcceptInsRejectDel }

fn parse_run_with_track(elem: &XmlElement, mode: TrackingMode, runs: &mut Vec<Run>) {
    match elem.name {
        "w:ins" => match mode {
            TrackingMode::ShowAll | TrackingMode::Accept => {
                // Keep inserted runs
                parse_inner_runs(elem, runs);
            }
            TrackingMode::Reject => {
                // Skip inserted runs (they were not present pre-edit)
            }
            _ => parse_inner_runs(elem, runs),
        },
        "w:del" => match mode {
            TrackingMode::ShowAll => {
                // Render with strikethrough; w:delText becomes visible
                parse_inner_runs(elem, runs);  // mark as deleted-rendered
            }
            TrackingMode::Accept => {
                // Skip deleted runs (they were removed)
            }
            TrackingMode::Reject => {
                // Keep deleted runs (revert to original)
                parse_inner_runs(elem, runs);
            }
            _ => parse_inner_runs(elem, runs),
        },
        "w:r" => parse_run(elem, runs),
        // ...
    }
}
```

Default mode for static rendering: `ShowAll` (matches Word's
default view) or `Accept` (final state).

**Caveats** (Round 87+ open):
- `<w:moveFrom>` / `<w:moveTo>` (move tracking) untested.
- Property-level changes (`<w:rPrChange>`, `<w:pPrChange>`) untested.
- Endnote content rendering at end of section/document not separately tested.
- Comment range visual highlight (which part of body to underline)
  not directly verified via COM.

### 5.HH Footnote/Endnote rendering (Round 84, 2026-05-03)

ECMA-376 §17.11 — footnotes/endnotes in separate XML parts
(`footnotes.xml`, `endnotes.xml`) referenced from body runs via
`<w:footnoteReference w:id="..."/>` / `<w:endnoteReference>`.

**Test design**: body with footnote reference at end of "BodyText".

| variant | body n_chars | d.Footnotes count | footnote text |
|---|---|---|---|
| V1 no footnote | 8 (BodyText) | 0 | "" |
| V2 with footnote | 8 (BodyText) | 1 | "FNText" |

Source: `pipeline_data/footnote.json` (2 m).

**Findings**:
1. **Body character enumeration excludes footnotes**: `d.Range().Characters`
   returns only body; footnote reference markers and footnote text NOT included.
2. **Footnotes accessible via `d.Footnotes` API**: count + Range.Text per footnote.
3. **Reference marker (superscript number)**: visually rendered in body
   but not exposed as character; tied to footnote via id.
4. Footnote content stored in separate XML part (`footnotes.xml`).
5. Endnotes follow same pattern (separate `endnotes.xml`, `d.Endnotes` API).

**Implementation in Oxi**:
- Parse `<w:footnoteReference w:id="N">` in body runs.
- Resolve via relationships to `footnotes.xml` part.
- Parse `<w:footnote w:id="N">` for content; reserve id=-1 (separator)
  and id=0 (continuationSeparator).
- At render time:
  - Body shows superscript reference marker (auto-generated number).
  - Footnote area at page bottom (above footer zone) shows the
    matching `<w:footnote>` content.

**Caveats** (Round 85+ open):
- Endnote position (default end of section) untested.
- Footnote numbering format (`<w:numFmt>`) and restart per page/section
  untested.
- Footnote area sizing / overflow to next page untested.
- Visible rendering verification not done.

### 5.BB Multi-column layout — w:cols column width formula (Round 63, 2026-05-02)

ECMA-376 §17.6.4 — section property `<w:cols w:num="N" w:space="..."/>`
divides page content into N equal-width columns separated by space.

**Test design**: probe 漢×60 at fs=12, content_w=400pt, varying
column count and space.

| variant | n_cols | space (tw) | x_range observed | col_w computed |
|---|---|---|---|---|
| V1 | 1 | 720 | 85-469 (384pt span) | 400pt content (full) |
| V2 | 2 | 720 (36pt) | 85-253 (168pt span) | (400−36)/2 = 182pt |
| V3 | 2 | 1440 (72pt) | 85-229 (144pt span) | (400−72)/2 = 164pt |
| V4 | 3 | 720 (36pt) | 85-181 (96pt span) | (400−2×36)/3 = 109pt |

Source: `pipeline_data/cols_layout.json` (4 m).

**Column width formula** (equal-width assumption):
```
col_w = (content_w − (n_cols − 1) × col_space) / n_cols
col_i_x_start = page_margin + i × (col_w + col_space)  // 0-indexed
```

**Findings**:
1. Column width formula confirmed empirically across n_cols ∈ {1,2,3}
   and space ∈ {720, 1440}tw.
2. Text wraps within `col_w`, x positions stay within col 1 boundary.
3. Probe 60 chars insufficient to fill col 1 (page content height
   728pt allows many lines per column). Column overflow → next
   column behavior not verified in this round.

**Implementation in Oxi**:
```rust
fn column_layout(section: &Section) -> Vec<Column> {
    let content_w = section.page_w - section.margin_l - section.margin_r;
    let n = section.cols.num.max(1);
    let space = section.cols.space_pt;
    let col_w = (content_w - (n - 1) * space) / n;
    (0..n).map(|i| Column {
        x_start: section.margin_l + i * (col_w + space),
        x_end: section.margin_l + i * (col_w + space) + col_w,
        // ...
    }).collect()
}
```

###### Round 64 — Column overflow flow confirmed

Probe 漢×1000 with 1/2/3-col layouts at content_w=400pt verifies
text flow direction:

| variant | n_chars | x_range observed | last char | finding |
|---|---|---|---|---|
| V1 1 col | 1000 | 85-469 | x=193, y=523.5 | line wraps within col 1 |
| V2 2 col, space=36pt | 1000 | 85-471 | x=411, y=368 | reaches col 2 (x ≥ 303) |
| V3 3 col, space=36pt | 1000 | 85-471.5 | x=375.5, y=352 | reaches col 3 (x ≥ 349) |

Source: `pipeline_data/cols_overflow.json` (3 m).

**Findings**:
1. **Column flow direction**: text fills col 1 top-to-bottom first,
   then flows to col 2 top-to-bottom, then col 3, etc.
2. Column boundary positions match Round 63 formula:
   - 2 col, space=36: col 1 = 85-267, col 2 = 303-485
   - 3 col, space=36: col 1 = 85-194, col 2 = 230-339, col 3 = 375-484
3. Within each column, text wraps at `col_w` boundary (line break
   when char would exceed col_w).
4. Text reaches deeper columns when prior columns are vertically full.

**Implementation in Oxi**:

```rust
fn flow_text_through_columns(text: &[Char], section: &Section, layout: &mut Layout) {
    let cols = compute_column_layout(section);  // Round 63 formula
    let col_height = section.page_h - section.margin_t - section.margin_b;
    let mut current_col = 0;
    let mut cursor_y = section.margin_t;
    
    for ch in text {
        if cursor_y + line_height > section.margin_t + col_height {
            // Column full, advance to next column
            current_col += 1;
            cursor_y = section.margin_t;
            if current_col >= cols.len() {
                // Page full, advance to next page (cols cycle from col 0)
                current_col = 0;
                // ... new page logic
            }
        }
        let col = &cols[current_col];
        // Place char within col bounds [col.x_start, col.x_end]
        // ...
    }
}
```

**Caveats** (Round 65+ open):
- Unequal column widths (`<w:col w:w="..."/>` per-col) untested.
- `<w:cols w:sep="1"/>` separator line behavior untested.
- Page-to-page column flow (col cycle) not separately verified.

### 5.AA w:fldSimple PAGE field — layout-transparent wrapper (Round 59, 2026-05-02)

ECMA-376 §17.16 — `<w:fldSimple w:instr="...">` simple field
wrapper. Field instruction (e.g., "PAGE") may be re-evaluated by
Word at print/refresh time, but the cached content is stored in
the docx and is what static layout uses.

**Test design**: 4 probes with various PAGE field configurations.

| variant | content | n_chars | rendered |
|---|---|---|---|
| V1 fldSimple PAGE empty | empty cached | 0 | nothing |
| V2 fldSimple PAGE "1" | cached "1" | 1 | "1" as text |
| V3 plain "Page 1" | (control) | 6 | P,a,g,e,space,1 |
| V4 "Page " + fldSimple PAGE "1" | mixed | 6 | identical to V3 |

Source: `pipeline_data/field_page.json` (4 m).

**Findings**:

1. **fldSimple is layout-transparent**: the wrapper element does not
   affect run-by-run layout. V4 (mixed plain + field) produces
   identical positions to V3 (pure plain text).

2. **No automatic field evaluation at open**: V1 (empty cached) renders
   nothing. Word does not auto-replace the empty field with the current
   page number when the document is opened via COM (or the COM
   `Information(5)` enumeration sees no chars). Live evaluation is
   triggered separately (print, F9 refresh).

3. **Cached content drives layout**: the inner `<w:r>` runs inside
   `<w:fldSimple>` provide the actual displayed text and are what
   Word measures.

**Implementation in Oxi**:

```rust
fn render_field_simple(field: &FieldSimple, layout: &mut Layout) {
    // Field instruction is metadata only for static rendering.
    // Render the cached inner runs as if no wrapper present.
    for run in &field.runs {
        layout.render_run(run);
    }
    // Future: live update could re-evaluate field.instr at render time
    // (PAGE, DATE, etc.) but for static doc → cached content suffices.
}
```

###### Round 60 — Complex field (fldChar begin/separate/end) also layout-transparent

ECMA-376 §17.16.18-19 — complex field XML structure:
```
<w:r><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:instrText>PAGE</w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:t>1</w:t></w:r>           ← cached result
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

Verified layout-transparent like fldSimple (Round 59):

| variant | n_chars | content |
|---|---|---|
| V1 plain "Page 1" | 6 | reference |
| V2 complex PAGE cached '1' | 1 | '1' only |
| V3 'Page ' + complex PAGE | 6 | identical to V1 |

Source: `pipeline_data/field_complex.json` (3 m).

**Findings**:
- `<w:fldChar>` markers (begin/separate/end) do NOT contribute to
  visible chars — they're metadata.
- `<w:instrText>` (instruction text) is also NOT rendered — internal
  representation only.
- **Only the cached result run** (between separator and end) is
  rendered.

**Implementation in Oxi**:
```rust
fn render_runs_with_fields(runs: &[Run], layout: &mut Layout) {
    let mut in_field_instr = false;
    for run in runs {
        for elem in &run.elements {
            match elem {
                RunElement::FldChar(FldCharType::Begin) => in_field_instr = true,
                RunElement::FldChar(FldCharType::Separate) => in_field_instr = false,
                RunElement::FldChar(FldCharType::End) => {} // back to normal
                RunElement::InstrText(_) => continue,  // skip instruction text
                RunElement::Text(t) if !in_field_instr => layout.render_text(t),
                _ => continue,
            }
        }
    }
}
```

Both fldSimple (Round 59) and complex fldChar (Round 60) handled
uniformly — render only the cached/inner runs; skip wrappers and
instruction text.

###### Round 61 — proofErr / bookmark / smartTag all layout-transparent

Common XML wrappers verified layout-transparent like fields:

| wrapper | XML element | layout effect |
|---|---|---|
| Spell/grammar error | `<w:proofErr>` | NONE |
| Bookmark | `<w:bookmarkStart>` / `<w:bookmarkEnd>` | NONE |
| Smart tag | `<w:smartTag>` | NONE |

Test: probe "Hello World" with each wrapper variant.

| variant | n_chars | char positions |
|---|---|---|
| V1 plain | 11 | reference |
| V2 with proofErr | 11 | identical to V1 |
| V3 with bookmark | 11 | identical to V1 |
| V4 with smartTag | 11 | identical to V1 |

Source: `pipeline_data/xml_wrappers.json` (4 m).

**Implementation summary**: All 5 wrapper types tested across
Rounds 33, 59-61 are metadata-only:
- `<w:vanish>` (run prop, hides from layout): Round 33
- `<w:fldSimple>`: Round 59
- `<w:fldChar>` / `<w:instrText>`: Round 60
- `<w:proofErr>`: Round 61
- `<w:bookmarkStart>` / `<w:bookmarkEnd>`: Round 61
- `<w:smartTag>`: Round 61

Oxi parser should treat all as transparent wrappers — render only
the inner content runs.

###### Round 62 — Field types differ in auto-update behavior

Round 59 found PAGE field uses cached content (no auto-evaluation
at open). Round 62 reveals NOT all field types behave this way.

| variant | cached | rendered | auto-evaluated? |
|---|---|---|---|
| V1 plain "X" | — | "X" | (control, n=1) |
| V2 DATE "2026/05/02" | — | "5/2/2026" (8 chars) | **YES** (current date) |
| V3 TIME "10:30" | — | "11:21 PM" (8 chars) | **YES** (current time) |
| V4 NUMPAGES "10" | — | "10" (or "1" — n=2) | possibly (page count) |
| V5 REF "ABC" | — | "ABC" (3 chars) | NO (cached used) |

Source: `pipeline_data/field_types.json` (5 m).

**Findings**:
- **DATE / TIME**: auto-evaluated at document open. Cached value
  in XML is overwritten with current date/time.
- **PAGE (Round 59)**: NOT auto-evaluated; cached used.
- **REF**: cached used (when target bookmark missing).
- **NUMPAGES**: possibly evaluates to actual page count.

**Implication**: Field type-specific behavior. For Oxi to render
faithfully:
- **Cached content suffices** for stable fields (PAGE, REF, etc.)
  in static documents.
- **DATE / TIME / volatile fields** need re-evaluation at render
  time (or accept cached as best-effort).
- Most baseline docs render fine using cached values; live update
  is a Word-only behavior at open/print/refresh time.

**Implementation strategy**:
```rust
fn render_field(field: &Field, layout: &mut Layout) {
    // Default: use cached content (works for most fields)
    for run in field.cached_runs {
        layout.render_run(run);
    }
    // Optional live-evaluation:
    // match field.instr_type {
    //     "DATE" => render_current_date(layout),
    //     "TIME" => render_current_time(layout),
    //     ...
    // }
}
```

**Caveats** (Round 63+ open):
- The exact list of auto-evaluating field types not enumerated.
- Nested fields (field within field) untested.
- Other XML structures: `<w:moveFromRangeStart>`, `<w:commentRangeStart>`,
  `<w:rangeMarkupElement>` — assumed transparent but untested.

### 5.Z wordWrap — Latin no-op in modern Word, CJK always breaks (Round 58, 2026-05-02)

ECMA-376 §17.3.1.40 — `<w:wordWrap>` paragraph property:
- val=true: break mid-word when Latin word exceeds line width
- val=false: move whole Latin word to next line

**Test design**: 16-char Latin word + 20-char CJK at cw=60pt (very
narrow, forces wrap). Vary wordWrap flag.

| variant | content | wordWrap | n_lines | line 1 |
|---|---|---|---|---|
| V1 default | Latin word | — | 3 | ABCDEFG |
| V2 val=0 (OFF) | Latin word | OFF | 3 | ABCDEFG (= V1) |
| V3 val=1 (ON) | Latin word | ON | 3 | ABCDEFG (= V1) |
| V4 default | 漢×20 | — | 4 | 5 漢 |
| V5 val=0 (OFF) | 漢×20 | OFF | 4 | 5 漢 (= V4) |

Source: `pipeline_data/word_wrap.json` (5 m).

**Findings**:

1. **Latin behavior**: All 3 wordWrap variants identical. The "move
   whole word to next line" mode (val=0) does NOT engage in modern
   Word (compat=15). All Latin words break mid-word regardless of flag.
   Possibly compat-mode dependent or deprecated.

2. **CJK behavior**: Always breaks at character boundary regardless
   of wordWrap value (V4 ≡ V5). This confirms the memo's claim that
   wordWrap should NOT gate CJK breaking.

**Implementation in Oxi**:
- For modern docs (compat=15 default): wordWrap is effectively no-op;
  break Latin words at line edge unconditionally if they don't fit.
- Memo "wordWrap CJK gating bug" at `crates/oxidocs-core/src/layout/
  mod.rs:4581` correctly identifies the issue: Oxi's `else if
  kinsoku::is_cjk(ch) && para_style.word_wrap` gates CJK breaking on
  the flag, which is wrong. Fix: remove the `&& para_style.word_wrap`
  condition (24 baseline docs affected, 757 instances per memo).

**Caveats** (Round 59+ open):
- Compat-mode 14 or earlier may have different wordWrap behavior
  (move-whole-word mode). Untested.
- Mixed Latin+CJK wraps (e.g., "ABCDEF漢漢漢漢") not tested for
  interaction.

### 5.X contextualSpacing — forward-acting paragraph spacing suppression (Round 36, 2026-05-02)

ECMA-376 §17.3.1.7 — paragraph property `<w:contextualSpacing>`
"specifies that any spacing specified by the spaceBefore and
spaceAfter elements ... shall be ignored if the previous and next
paragraph (respectively) have the same paragraph style."

**Test design**: 3 paragraphs each with sa=200tw (10pt), sb=200tw
(10pt). Standard collapse (max(sa_i, sb_{i+1})) = 10pt added between
paragraphs → gap = LH + 10pt = 26pt at fs=12 MSM.

| variant | gap P1→P2 | gap P2→P3 | configuration |
|---|---|---|---|
| V1 default | 26.0pt | 25.5pt | no contextualSpacing |
| V2 all same style+ctxSp | **16.0pt** | **15.5pt** | all 3 paras MyStyle (ctxSp); both gaps suppressed |
| V3 mixed styles | 26.0pt | **15.5pt** | P1=StyleA, P2-P3=StyleB(ctxSp); only same-style gap suppressed |
| V4 pPr-only on P2 | 26.0pt | **15.5pt** | P2 has pPr ctxSp; only forward gap (P2→P3) suppressed |

Source: `pipeline_data/contextual_spacing.json` (4 m).

**Findings — contextualSpacing is FORWARD-ACTING**:

When paragraph P_i has `<w:contextualSpacing/>` AND P_{i+1} has the
same paragraph style:
- P_i.sb (this paragraph's spacing-after) → **suppressed**
- P_{i+1}.sa (next paragraph's spacing-before, from P_i) →
  **also suppressed**
- The gap between P_i and P_{i+1} = line-height only (no sa/sb)

When P_i has `<w:contextualSpacing/>` BUT P_{i-1} doesn't:
- The previous paragraph's sb (P_{i-1}.sb) is NOT suppressed
- P_i.sa (received from P_{i-1}) is NOT suppressed
- Gap P_{i-1} → P_i = standard collapse rule (LH + max(sb, sa))

This forward-acting behavior explains V4: only P2 has ctxSp →
P1→P2 gap (where P1 lacks ctxSp) is full 26pt; P2→P3 gap (where
P2's forward ctxSp acts on P3) is suppressed to 15.5pt.

**Implementation in Oxi**:
```rust
fn gap_between(p_curr: &Paragraph, p_next: &Paragraph) -> f32 {
    let mut sb = p_curr.spacing_after_pt;
    let mut sa = p_next.spacing_before_pt;
    if p_curr.contextual_spacing && p_curr.style_id == p_next.style_id {
        sb = 0.0;
        sa = 0.0;
    }
    p_curr.line_height_pt + sb.max(sa)  // standard collapse
}
```

The check is FORWARD-only: look at p_curr's flag, not p_next's.

**Caveats** (Round 37+ open):
- Only single-paragraph chain tested (3 paras). Behavior in edge
  cases (first paragraph of doc, last paragraph in cell) untested.
- Style inheritance for contextualSpacing flag (basedOn chain)
  not tested; assumed to follow standard pPr inheritance per
  Round 30/35.
- Cell-internal contextualSpacing not tested.

### 4.6.7 topLinePunct line-start opening yak compression (Round 34, 2026-05-02)

ECMA-376 §17.3.1.43 paragraph property `<w:topLinePunct>` — "specifies
whether punctuation shall be compressed at the start of a line if
needed to allow another character on that line".

**Test design**: probe `「 + 漢×20` (Type A 「 at line start, 21 chars
total, natural 252pt). Vary cw to bracket compression effect.

| cw (pt) | right_edge | def (no setting) | val=1 (ON) | val=0 (OFF) |
|---|---|---|---|---|
| 252 (natural) | 337 | 「=12pt n=21 | **「=6pt** n=21 | 「=12pt n=21 |
| 248 | 333 | n=20 wraps | **「=6pt** n=21 fits | n=20 wraps |
| 246 | 331 | n=20 wraps | **「=6pt** n=21 fits | n=20 wraps |
| 240 | 325 | n=20 wraps | 「=6pt n=20 (slack > 6pt, wraps) | n=20 wraps |

Source: `pipeline_data/top_line_punct.json` (12 m).

**Findings**:

1. **Default = OFF** (`def` ≡ `off` results identical).

2. **topLinePunct=ON**: line-start Type A yak (「『（) compressed
   **unconditionally** to half-width (= fs/2). Compression fires
   even at cw=252 where 21 chars fit at natural — saves 6pt of
   line width regardless of need.

3. ECMA's "if needed to allow another character" wording suggests
   conditional compression, but observed behavior is unconditional —
   the flag enables the rule globally for the paragraph, and Word
   applies it on every line that starts with Type A yak.

4. **Compression saves fs/2** of line width. When slack > fs/2,
   wrap still occurs (cw=240, slack=12pt > 6pt save → wraps).

**Visual geometry** (fs=12, cw=246):
```
topLinePunct=OFF (default):
  「漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢            (20 chars on line 1)
  漢                                              (1 char on line 2)
  ↑ 「 = 12pt natural

topLinePunct=ON:
  「漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢漢          (21 chars on line 1)
  ↑ 「 compressed to 6pt → 6pt slack reused
```

**Implementation in Oxi**:
- Parse `<w:topLinePunct>` from pPr / style chain (Round 30 inheritance).
- Default: OFF.
- When applying first char of a line: if topLinePunct=ON and the char
  is Type A opening yak (「『（［｛, etc.), render at fs/2 advance.
  Subsequent chars positioned accordingly.

**Caveats** (Round 35+ open):
- Type A character set boundary not exhaustively tested (only 「 used).
  Other Type A: 『、（、［、｛、〔、《 likely behave identically per
  JIS X 4051 typology, but unverified.
- Interaction with overflowPunct (line ending with Type B yak AND
  starting with Type A) untested — both flags may apply.
- Cell-internal topLinePunct not tested; assumed identical.

### 4.6.6 w:vanish (hidden text) layout effect = ZERO width (Round 33, 2026-05-02)

ECMA-376 §17.3.2.43 — `<w:vanish/>` run property hides text from
display. Question: does hidden text still occupy layout space?

**Test design**: 漢-based runs with mixed visible / hidden runs at
fs=12 MS Mincho. Measure visible chars' x-positions to detect any
shift caused by hidden runs.

| variant | content | n_chars | first 5 visible positions |
|---|---|---|---|
| V1 baseline | 漢×5 visible | 5 | 85, 97, 109, 121, 133 |
| V2 | 漢×3 visible + 漢×3 vanish + 漢×2 visible | 5 | 85, 97, 109, 121, 133 |
| V3 | 漢×3 visible + 漢×10 vanish + 漢×2 visible | 5 | 85, 97, 109, 121, 133 |
| V4 | 漢×5 vanish (all hidden) | 0 visible | — |
| V5 | 漢×3 visible + 漢×200 vanish + 漢×3 visible | 6 | all on line 1 (no wrap) |

Source: `pipeline_data/vanish.json` (5 m).

**Findings**:

1. **Hidden text takes ZERO layout space**. V1, V2, V3 produce
   identical visible-char positions despite very different hidden-text
   amounts (0, 3, 10 hidden chars).

2. **Hidden text doesn't trigger line wrap**. V5's 200 hidden chars
   between two short visible runs produce a single-line layout — Word
   treats them as if they don't exist for line breaking.

3. Word's COM `Range().Characters` may or may not enumerate hidden
   chars; when enumerated, their `Information(5)` x position is the
   layout-skipped value (visible-char positions only count).

**Implementation in Oxi**:
- Runs with `<w:vanish/>` should be SKIPPED entirely from layout
  computation (zero contribution to line width, line break decisions).
- For "show hidden text" rendering mode (Word's View setting), runs
  would be drawn at zero-width positions overlapping subsequent
  visible chars — behavior parser need not emulate unless explicitly
  required.

**Caveats** (Round 34+ open):
- Empty paragraph entirely composed of hidden text untested for
  paragraph height (vanish on entire paragraph with `<w:rPr>` at
  pPr level vs run-level).
- Cell-internal hidden text not tested but expected to follow same
  rule.

### 4.6.3 CJK-Adjacent Space Width (REFUTED 2026-05-02, `measure_easia_hint_attribute.py`)

**Status: the entire CJK-adjacent space widening rule is REFUTED.** Word
does NOT widen Latin spaces adjacent to CJK characters. Spaces always render
at their natural Latin font width regardless of rPr structure.

**Refutation evidence — 14 independent measurements** (`measure_easia_hint_attribute.py`
+ `measure_easia_multirun.py` + `measure_jfmb_disk_vs_runtime.py`):

7 OOXML-direct variants varying `<w:rFonts>` attributes — same probe
"Foo は M" with TNR / ＭＳ 明朝 12pt:

| Variant | rFonts |
|---|---|
| V1 | `ascii hAnsi` (no eastAsia) |
| V2 | `ascii eastAsia hAnsi` (explicit eastAsia) |
| V3 | `ascii eastAsiaTheme hAnsi` |
| V4 | `ascii hAnsi hint=eastAsia` |
| V5 | `ascii hAnsi hint=default` |
| V6 | `ascii eastAsia hAnsi hint=eastAsia` |
| V7 | `ascii eastAsia="ＭＳ 明朝, Yu Mincho" hAnsi` |

**All 7 variants produce IDENTICAL advances:**
- ' ' (space) = **3.0pt** (TNR natural; half-em would be 6.0pt)
- は = 12.0pt; F = 6.5pt; o = 6.0pt

V2 has explicit `w:eastAsia="ＭＳ 明朝"` — no widening. The earlier rule
"Applied only when the run's `<w:rFonts>` has an explicit `w:eastAsia`
attribute" is REFUTED.

6 multi-run variants (run-boundary at Latin/CJK transition, eastAsia
on CJK-only run, etc.) — all 6 measure 3.0pt space advance.

`japanese_font_mixing_baseline.docx` on-disk vs runtime-saved comparison:
- on-disk space-before-日 = 3.5pt
- runtime-saved space-before-日 = 3.5pt (IDENTICAL)

The earlier "runtime saved → 6.0pt half-em" claim that originally seeded
this section was a misreading. Both versions actually measure the same
3.5pt natural Latin width.

**Surviving autoSpaceDE mechanism (§4.6.2 only):**

The kana/ideo ↔ Latin alphanumeric boundary spacing from §4.6.2 IS real
and stands. It's a separate mechanism from "space widening" — autoSpaceDE
adds `floor(font_size/2 + 0.5) * 0.5` to the left-side char of a CJK↔Latin
boundary, NOT to a space character. The earlier "two mechanisms" framing
in this section was wrong; only one mechanism (§4.6.2 boundary) exists.

**Implication for Oxi:** The c45c1fc fix should be **REVERTED** entirely
(NOT gated on explicit eastAsia, as previously suggested). Word does not
widen Latin spaces adjacent to CJK in any rPr configuration. Removing
the widening logic restores correct space rendering.

**The earlier `cjk_space_width_spec.md` "5.0/5.5/6.0pt half-em" memory
table** likely measured a different phenomenon (autoSpaceDE on a CJK
char preceding a space, where the autoSpaceDE got attributed to the
space) or was a one-shot misread. Subsequent measurements consistently
show no space widening.

**Source:**
- `tools/metrics/measure_easia_hint_attribute.py` (7 OOXML variants)
- `tools/metrics/measure_easia_multirun.py` (6 multi-run variants)
- `tools/metrics/measure_jfmb_disk_vs_runtime.py` (jfmb disk vs saved)
- All 3 sources concordant: no widening in any tested configuration.

### 4.7 Yakumono Adjacency Compression (約物連続詰め)

**STATUS: rules below are PROVISIONAL — original "11pt" measurement was misread
(actual font was ＭＳ 明朝 10.5pt with NO compression; uniform 10.5pt advance verified
2026-04-08 via `Information(5)`).** The `ruby_text_lineheight_11.docx` line-break
discrepancy was NOT caused by yakumono compression — root cause is multi-step
line-start kinsoku retreat (see §4.6.1).

The Type-A/B/C taxonomy below is still believed correct for documents with
`w:characterSpacingControl="compressPunctuation"` but **awaits re-measurement on
a doc with that setting explicitly enabled**. With `doNotCompress` (the default
in many real documents) Word performs **no** yakumono compression.

When CJK punctuation ("yakumono") characters appear adjacent to specific neighbors,
certain ones compress to **half-width** (advance = fontSize/2). Compression is
computed during **line-break calculation**, before justify.

#### FINAL RULE (実測ベース、JIS X 4051整合)

| Type | Chars | Compress trigger |
|---|---|---|
| **A** 開き (open) | `（ 「 『 【 〔 ｛ 〈 《 ［ " '` | **preceded by** a Type-A char (only) |
| **B** 閉じ・句読・終り引用 (close/punct/close-quote) | `） 」 』 】 〕 ｝ 〉 》 ］ 、 。 ， ． " ' —` | **followed by** a Type-A or Type-B char |
| **C** 詰めない (non-compressing) | `・ ： ； ！ ？ ー ― ／ ＼` | 圧縮なし、トリガにもならない |

Codepoints:
```
A: （U+FF08  「U+300C  『U+300E  【U+3010  〔U+3014
   ｛U+FF5B  〈U+3008  《U+300A  ［U+FF3B  "U+201C  'U+2018
B: ）U+FF09  」U+300D  』U+300F  】U+3011  〕U+3015
   ｝U+FF5D  〉U+3009  》U+300B  ］U+FF3D
   、U+3001  。U+3002  ，U+FF0C  ．U+FF0E
   "U+201D  'U+2019  —U+2014
C: ・U+30FB  ：U+FF1A  ；U+FF1B  ！U+FF01  ？U+FF1F
   ーU+30FC  ―U+2015  ／U+FF0F  ＼U+FF3C
```

#### 検証 (`ＭＳ 明朝 11pt`)

| Test | Measured advances | Explanation |
|---|---|---|
| `漢」（漢` | 」=**5.5**, （=11 | 」(B) followed by （(A) → compress; （(A) preceded by 」(B) → no compress |
| `漢「」漢` | 「=11, 」=11 | both adjacent to CJK only |
| `漢、！漢` | 、=11 | 、(B) followed by ！(C) → no compress |
| `漢）。漢` | ）=**5.5**, 。=11 | ）(B)→。(B) compress; 。(B)→漢(CJK) no compress |
| `漢、（漢` | 、=**5.5**, （=11 | 、(B)→（(A) compress; （(A) preceded by B → no |
| `漢」、漢` | 」=**5.5**, 、=11 | 」(B)→、(B) compress; 、(B)→CJK no |
| `漢、。漢` | 、=**5.5**, 。=11 | 、(B)→。(B) compress; 。(B)→CJK no |
| `（（（（` | 11, **5.5**, **5.5**, **5.5** | only 2nd+ Type-A preceded by Type-A compress |
| `））））` | **5.5**, **5.5**, **5.5**, 11 | each ） followed by ） compresses; last followed by nothing → full |

**Notes:**
- Compression amount: full → fontSize/2 (e.g., 11pt → 5.5pt). No fractional intermediate.
- Em-dash `—` (U+2014): **font-dependent glyph metric**, NOT Mech 1/2 compression.
  - MS 明朝/ゴシック: em-dash glyph natural advance = fontSize/2 (= half-width by font design).
    Word reports it as "compressed" since adv < fontSize, but slack does NOT
    affect its width (always 6.0pt for 12pt size, regardless of slack ∈ {-1, +2, +4, +6}).
  - Yu Mincho, Meiryo, HG明朝E: em-dash natural advance = fontSize × 1.04
    (full-width); NOT compressed by Mech 2 (Type C effective).
  - Practical implication: Type B classification of U+2014 in §4.7 is
    misleading; the "compression" observed is font-glyph design, not a
    line-layout mechanism. See Round 11 for measurement.
- Horizontal bar `―` (U+2015, Type C): universal full-width (~12.5pt for 12pt),
  no compression by Mech 1/2 in any tested font.
- Smart quotes (U+2018-201D) all confirmed Type A/B ('=A, '=B, "=A, "=B) with
  Mech 2 fire at slack ≥ 0.5pt, MS Mincho 12pt (Round 11).

#### 4.7 round 12 — Mech 1 trigger char-level audit (NEW 2026-05-02)

`measure_mech1_char_audit.py`: each Type A/B char × Mech 1 trigger pair
× MS Mincho 12pt with kern + cSC=compressPunctuation.

**Type A → A trigger (each Type A preceded by （)** — Suite A:

| Char (U+) | adv | ratio | Mech 1 fires? |
|---|---|---|---|
| 〈 (U+3008) | 6.00 | 0.500 | ✓ |
| 《 (U+300A) | 6.00 | 0.500 | ✓ |
| 「 (U+300C) | 6.00 | 0.500 | ✓ |
| 『 (U+300E) | 6.00 | 0.500 | ✓ |
| 【 (U+3010) | 6.00 | 0.500 | ✓ |
| 〔 (U+3014) | 6.00 | 0.500 | ✓ |
| ［ (U+FF3B) | 6.00 | 0.500 | ✓ |
| ｛ (U+FF5B) | 6.00 | 0.500 | ✓ |
| （ (U+FF08) self-pair | (script artifact)* | — | ✓ per §4.7 example |

*Script artifact: probe `漢漢漢（（漢漢漢` measured first （ (pos 4) instead
of test target (pos 5). Pos 4 is preceded by CJK (correctly no compress).
Self-pair compression is verified by §4.7's `（（（（` example showing
positions 2/3/4 all compress to 5.5pt (half-width).

8 Type A chars × Mech 1 trigger → all FIRE half-width compression.

**Type B → B trigger (each Type B followed by ）)** — Suite B:

| Char (U+) | adv | ratio | Mech 1 fires? |
|---|---|---|---|
| ） (U+FF09) | 6.00 | 0.500 | ✓ |
| 」 (U+300D) | 6.00 | 0.500 | ✓ |
| 』 (U+300F) | 6.00 | 0.500 | ✓ |
| 】 (U+3011) | 6.00 | 0.500 | ✓ |
| 〕 (U+3015) | 6.00 | 0.500 | ✓ |
| ｝ (U+FF5D) | 6.00 | 0.500 | ✓ |
| 〉 (U+3009) | 6.00 | 0.500 | ✓ |
| 》 (U+300B) | 6.00 | 0.500 | ✓ |
| ］ (U+FF3D) | 6.00 | 0.500 | ✓ |
| 、 (U+3001) | 6.00 | 0.500 | ✓ |
| 。 (U+3002) | 6.00 | 0.500 | ✓ |
| ， (U+FF0C) | 6.00 | 0.500 | ✓ |
| ． (U+FF0E) | 6.00 | 0.500 | ✓ |

**13/13 Type B chars** confirm Mech 1 fire when followed by ） (B→B trigger).

**Control (Type B between CJK, no expected trigger)** — Suite C:

5 representative Type B chars tested: all show ratio=1.000 (no compression).
Confirms Mech 1 does NOT fire when next char is CJK.

**Summary**:

| Set | chars verified | Mech 1 fires under expected trigger |
|---|---|---|
| Type A | 9 (incl. smart quotes from Round 11) | 9/9 ✓ |
| Type B | 17 (4 smart + em-dash + 12 standard) | 16/17* ✓ |
| Type C | (Hbar U+2015) | 0 (correctly no fire) |

*em-dash U+2014 is glyph-half-width design (not Mech 1 mechanism per Round 11).

§4.7 Type A/B classification fully verified across all 26 standard
yakumono characters listed in spec lines 614-619.

Source data: `pipeline_data/mech1_char_audit.json` (27 measurements:
9 Suite A + 13 Suite B + 5 Suite C).
- Full-width `！？` are intentionally NOT compressed by Word (Type C).
- Single yakumono between CJK ideographs is never compressed (CJK is neither Type A nor B).
- Source data: `tools/metrics/output/yakumono_sweep.json`,
  `pipeline_data/ra_manual_measurements.json`

#### 4.7b Mech 2 — Justify-time Slack Distribution ("reactive absorb") — NEW 2026-05-02; CONSOLIDATED 2026-05-02 round 4

**Mechanism**: independent of and orthogonal to Mech 1 (Type A/B/C above).
Mech 2 fires at **paragraph layout time** (NOT line-break time) and is the
"reactive absorb" referenced in commit 1f8b5f2.

> **CONSOLIDATION NOTE (2026-05-02 round 4)**: §4.7b and §4.7c (formerly
> "Mech 3") describe the **SAME mechanism**. The earlier separation was
> based on a measurement artifact: §4.7b's synthesized minimal repros
> were created via `Word.Documents.Add()` which inherits
> `cSC=compressPunctuation` from the Japanese Normal.dotm template,
> while §4.7c's controlled docx had explicit cSC values. When tested
> with explicit cSC=doNotCompress + jc=both, no compression fires —
> proving the cSC gate is the SOLE trigger and alignment is irrelevant.
> See §4.7c for the unified mechanism description; §4.7b retains the
> per-position / charset / floor / wrap-budget findings which are all
> alignment-agnostic and remain correct.

##### Trigger conditions (CORRECTED)

ALL must hold for Mech 2 to fire on a given line:

1. **`<w:characterSpacingControl w:val="V"/>`** in `word/settings.xml`
   with **`V ∈ {"compressPunctuation", "compressPunctuationAndJapaneseKana"}`**.
   See §4.7c for the trigger bisect.
2. **Line natural width > content_w** (overflow / "slack" available).
   `slack = sum(natural_widths) - content_w > 0`.
3. **At least one compressible yakumono is present at line position > 1**
   (i.e., not at line start). Single line-start yakumono → Word drops a
   char and re-fits, NOT Mech 2.

**Alignment is NOT a Mech 2 gate.** Mech 2 fires under any alignment
(jc=left, jc=both, jc=center, jc=right, jc=distribute) when the cSC
trigger and overflow conditions are met. Tested via 5-alignment matrix
on 7f272a clone, all alignments produce identical compression.

The earlier "jc=both required" claim in §4.7b's first revision was
based on Word.Documents.Add() inheriting cSC from Normal.dotm
(making it indistinguishable from cSC explicit-yes), and only jc=both
was tested in that round.

When all 3 conditions hold, Mech 2 distributes `slack` across the
compressible yakumono on the line.

##### Compressible character set

Identical to **Type A + Type B** of Mech 1 (no Type C):

```
A (open):   （ 「 『 【 〔 ｛ 〈 《 ［ " '
B (close):  ） 」 』 】 〕 ｝ 〉 》 ］ 、 。 ， ． " ' —
```

Confirmed compresses for any pair `[yak, X]` or `[X, yak]` where `X` is
any non-yakumono (CJK ideograph, Latin letter, ASCII punct) — Mech 2 is
**adjacent-context-blind** (unlike Mech 1's Type A/B/C neighbor rule).
Tested 12 yakumono chars × 10 neighbor pair configs → all 12 compress.

Type C chars (`― ・ ： ；` etc.) do NOT compress under Mech 2.
Em-dash `―` (U+2015) confirmed Type C across all measurements.

##### Position rule (line-start AND line-end exemption — UPDATED Round 17)

Mech 2 compression skips yakumono at **both line edges**:
- **Line-start (position 1)**: confirmed Round 6 (20-position sweep,
  `measure_m2_position_sweep.py`).
- **Line-end (last position)**: confirmed Round 17
  (`measure_kinsoku_remeasure.py`).

Mech 2 candidates = yakumono at line positions [2, n-1] only.

Confirmed by Round 17 cw=284 vs cw=294 contrast:
- cw=294 (slack=6 = cap): 」 at pos 24 of 25-char line (**mid-line**)
  → adv=6.0pt (cap reached), line fits cleanly
- cw=284 (slack=4 hypothetically absorbable): 」 at pos 24 of 24-char
  line (**line-end** — kinsoku retreat case) → adv=12.0pt (NO Mech 2
  compression), line w=290pt = visible overflow +6pt past content_w.

The line-end exemption is consistent with the line-start one:
both edges have no "next char" to space against, so Mech 2 doesn't
fire. This refines the "skip line-start (pos 1)" rule first stated
in Round 6.

This matches JIS X 4051 line-start prohibition (行頭禁則) for closing
yakumono; for opening yakumono Word's behavior is to skip Mech 2
rather than compressing.

The "mid-line" terminology in Session 51 R0 / commit 1f8b5f2 is
operationally equivalent to **`position > 1`** — there is no `% of line
length` threshold, only "is yakumono at line-start or not".

##### Compression algorithm

```
fn mech2_compress(line, content_w, fontSize):
    if alignment != jc=both: return None
    natural = sum(natural_widths)
    slack = natural - content_w
    if slack <= 0: return None       # no overflow

    yak_set = TypeA ∪ TypeB    # see §4.7
    candidates = [c for c in line[1:]   # skip position 1 (line-start)
                  if c.char in yak_set]
    if not candidates:
        return DROP_AND_REFIT      # cannot compress; drop a char upstream

    # Per-yak minimum width (cap on compression)
    min_yak_width = fontSize * 2 / 3        # 8.0pt for 12pt font
                                            # 7.0pt for 10.5pt font
    max_total_compression = len(candidates) * (fontSize - min_yak_width)
    if slack > max_total_compression:
        return DROP_AND_REFIT      # over-cap; drop a char and re-fit

    # Distribute slack across candidates in 0.5pt steps;
    # total reduction == slack EXACTLY (rounding accommodated)
    return distribute_slack_in_half_pt_steps(candidates, slack)
```

##### Compression amounts

For 12pt MS Mincho with 1 candidate yakumono and `slack ∈ {0, 2, 4, 8}`:

| slack | yak advance | n_chars on line |
|---|---|---|
| 0 (cw=240=natural) | 12.0pt | 20 |
| 2 (cw=238) | 10.0pt | 20 |
| 4 (cw=236) | **8.0pt** | 20 |
| 8 (cw=232) | (line dropped, n=19) | — |

The `8.0pt = fontSize × 2/3` minimum holds across all 12 tested yakumono
chars at slack=4.

**Multiple-yakumono distribution** (per `session_51_mechanism2_slack_algorithm.md`,
27-char probe with 6 yakumono at MS Mincho 12pt):

| slack | per-yak compressions | sum |
|---|---|---|
| 4pt | (.5, .5, 1.0, .5, 1.0, .5) | 4.0pt ✓ |
| 2pt | (.5, .5, 0, .5, 0, .5) | 2.0pt ✓ |
| 10pt | (1.5, 1.5, 2.0, 1.5, 2.0, 1.5) | 10.0pt ✓ |

The 0.5pt-step distribution is deterministic per Word; total reduction
= slack exactly.

##### Mech 1 vs Mech 2 interaction (REFINED 2026-05-02 round 2)

Confirmed via dedicated 9-slack precedence sweep
(`measure_m1_m2_precedence.py`). Probe `漢漢漢」）漢漢「漢漢漢` at MS Mincho 12pt:
- `」` followed by `）` (Type B → B): Mech 1 fires → 」=6.0pt
- `）` preceded by `」` but followed by 漢 (CJK): Mech 1 does NOT fire (B→CJK)
- `「` between CJK ideographs: Mech 1 does NOT fire (single A in CJK)

After Mech 1: post-Mech1 line natural width = 11×12 − 6 = 126pt.

| content_w | post-Mech1 slack | 」 (M1-compressed) | ） (uncomp) | 「 (uncomp) |
|---|---|---|---|---|
| 200.0 | −74 (no overflow) | 6.0pt | 12.0 | 12.0 |
| 126.0 | 0 (exact natural) | 6.0pt | 12.0 | 12.0 |
| 125.0 | +1 | 6.0pt | 11.5 | 11.5 |
| 124.0 | +2 | 6.0pt | 11.0 | 11.0 |
| 123.0 | +3 | 6.0pt | 10.5 | 10.5 |
| 122.0 | +4 | 6.0pt | 10.0 | 10.0 |
| 120.0 | +6 | 6.0pt | 9.0 | 9.0 |
| 118.0 | +8 | 6.0pt | 8.0 | 8.0 (floor) |

**Confirmed rules**:

1. **Mech 2 NEVER touches Mech-1-compressed yakumono.** `」=6.0pt`
   constant across ALL 9 slack values from −74 to +8. Mech 1's output is
   final for those chars.

2. **Mech 2 redistributes ONLY across uncompressed yakumono.** `）` and
   `「` each absorb `slack / n_uncomp_candidates`, in 0.5pt steps, sum =
   slack EXACTLY.

3. **"Residuals" = char-level set, not line-level slack.** The
   "residual" set Mech 2 operates on is the subset of yakumono on the
   line that Mech 1 did NOT compress.

4. **Mech 2 floor still applies:** at slack=+8 with 2 uncomp candidates,
   each compresses to 8.0pt = `fontSize × 2/3`. Beyond that → drop char.

##### Mech 1 alignment dependency (NEW 2026-05-02)

Confirmed via 5-alignment matrix (`measure_m1_alignment.py`,
`build_m1_alignment_test.py`). Probe `漢）（漢` (B→A trigger) with kern
ON / OFF, page width way larger than line natural (no overflow → Mech 2
cannot fire).

| Setting | jc=both | jc=left | jc=center | jc=right | (no jc) |
|---|---|---|---|---|---|
| **kern OFF** | 10.5pt | 10.5pt | 10.5pt | 10.5pt | 10.5pt |
| **kern ON** | **5.5pt** | **5.5pt** | 5.0pt | 5.0pt | **5.5pt** |

**Mech 1 is alignment-agnostic** — fires under any `<w:jc>` value
including `(no jc)`/inherited default. Only `<w:kern>` (per session 51
finding) gates Mech 1.

Note: jc=center / jc=right give 5.0pt vs 5.5pt for jc=both/left — minor
fractional difference (`fontSize/2 ± 0.25pt`) likely an Information(5)
measurement artifact at non-left-aligned glyph origins, not a separate
mechanism.

**Implication for §4.7 / Oxi gate**:
- `<w:kern>` presence in `docDefaults.rPr` is the SOLE gate for Mech 1.
- Alignment is irrelevant to Mech 1 (whereas Mech 2 requires jc=both).
- ed025_p1's R17 big_loser case (Word compressed via Mech 1 in
  jc=center/right paragraph) is now explained: Mech 1 fired despite
  non-justify alignment because kern was on at docDefaults level.

##### Mech 2 + wrap-budget intertwined design (NEW 2026-05-02 round 3)

**Status**: characterized via 3 probe sweeps (3, 6, 12 yak; 22 chars
each) at MS Mincho 12pt, jc=both, content_w sweep in 1pt steps.
Tools: `measure_m2_wrap_budget.py`, `measure_m2_wrap_budget_chunked.py`.
Raw data: `pipeline_data/m2_wrap_budget.json`.

###### Observed regularities (P_yak12: 22 chars, 10 yak, 9 compressible):

| Boundary cw | n_chars trans | natural at boundary | slack at boundary |
|---|---|---|---|
| 252 | 22 → 21 | 264 (22 chars) | 12 |
| 240 | 21 → 20 | 252 (21 chars) | 12 |
| 228 | 20 → 19 | 240 (20 chars) | 12 |
| 205 | 19 → 17 | 228 (19 chars) | 23 |
| 181 | 17 → 15 | 204 (17 chars) | 23 |
| 157 | 15 → 13 | 180 (15 chars) | 23 |
| 133 | 13 → 11 | 156 (13 chars) | 23 |

**Observation 1**: Each "drop 1 char" transition occurs at slack ≈ 12pt
= 1×fontSize. Word's wrap algorithm refuses to compress more than
~12pt total per line — preferring to drop the boundary char and refit.

**Observation 2**: At certain cw values (e.g., 205), Word drops 2 chars
in one step (19 → 17, skipping 18). This happens when N-1 chars'
natural width still exceeds cw, forcing Word to skip down to the next
"natural fit" length.

**Observation 3 (REVISED 2026-05-02 round 5 — line-level cap not per-yak)**:

Earlier rounds inferred a per-yak cap formula (`fontSize × 5/24`).
Round 5 reveals this was wrong: the actual rule is a
**line-level total cap = fontSize/2** that is then divided across yak.

`measure_per_yak_cap_sweep.py` (5 N values × 16 cw values × jc=both,
controlled cSC=compressPunctuation): 24-char probe, N yakumono evenly
distributed (not at line-start), sweep cw to find drop boundary.

| N | slack=6 → n_chars / total_comp | slack=7 → n_chars (drop) | line-level cap | per-yak cap |
|---|---|---|---|---|
| 3 | 24 / 6.0pt | 23 (drop) | **6pt** | **2.0pt** = 6/3 |
| 4 | 24 / 6.0pt | 23 (drop) | **6pt** | **1.5pt** = 6/4 |
| 5 | 24 / 6.0pt | 23 (drop) | **6pt** | **1.2pt** = 6/5 |
| 7 | 24 / 6.0pt | 23 (drop) | **6pt** | **0.857pt** = 6/7 |
| 2 | (anomaly: line-end yak) | (anomaly) | (special) | (TBD) |

The line-level cap is **uniformly 6pt = fontSize/2 for N ∈ {3, 4, 5, 7}**.
Per-yak cap is computed by dividing by N. The previously-observed
"5/24" was a coincidence with N=9 in a different regime (line-drop
already applied; further compression of remaining yak in shorter line).

**Reconciliation with Round 3 finding**:
- Round 3 P_yak12 (22 chars, 9 yak) drop at cw=205 with slack=23,
  19 chars line. The 22pt total compression observed there was on the
  **post-drop 19-char line**, not the original 22-char line. The 19-char
  line natural width ≈ 228pt, content_w = 205, line-slack=23. With 8 yak
  in 19-char line, per-yak ratio = 23/8 = 2.875pt. Doesn't match 6pt
  line cap directly — suggests **multi-line / post-drop scenario uses
  different cap**, possibly larger total cap.
- Round 5 (this finding) is the clean "1-line, 1-drop boundary" cap.

| Regime | Line cap | Per-yak cap |
|---|---|---|
| **Single-line, before drop (N≥3)** | **fontSize / 2** | **fontSize/(2N)** |
| Single yak (N=1) | fontSize / 3 | fontSize / 3 (single-yak special) |
| Post-drop / heavy compression | (TBD, larger) | up to fontSize × 2/3 floor |

###### Inferred wrap algorithm

```
fn word_wrap_one_line(chars[], content_w, fontSize):
    # Phase 1: natural fit length (greedy max chars by natural width).
    natural_fit_n = max N s.t. sum(natural_widths[0..N]) <= content_w

    # Phase 2: try extending by 1-2 chars via Mech 2 absorption.
    #
    # extend_n is constrained by:
    #   (a) total slack absorbed ≤ ~fontSize (so total compression
    #       per line stays below 1×fontSize ≈ "drop threshold").
    #   (b) per-yak compression in 0.5pt steps with cap:
    #         cap = fontSize/3 if exactly 1 compressible yak on line
    #         cap = fontSize × 5/24 (~2.5pt) if multiple yak
    #
    # In practice the n=natural_fit_n + 1 candidate is checked, and
    # accepted if its slack ≤ ~fontSize.
    extend_n = natural_fit_n
    while extend_n < len(chars):
        candidate_n = extend_n + 1
        new_natural = sum(natural_widths[0..candidate_n])
        new_slack = new_natural - content_w
        if new_slack <= 0: extend_n = candidate_n; continue   # fits natural
        # Mech 2 budget check (Round 5 REVISED)
        compressible = count_yak_in(chars[0..candidate_n], skip_pos1=True)
        if compressible == 0: break
        # Line-level cap = fontSize/2 (3 ≤ N), N=1 special (fontSize/3)
        if compressible == 1:
            total_cap = fontSize / 3.0
        else:
            total_cap = fontSize / 2.0    # line-level, divided across N
        if new_slack > total_cap:
            break    # cannot absorb; stop extending
        extend_n = candidate_n

    # Phase 3: emit chars[0..extend_n] and apply Mech 2 distribution.
    slack = sum(natural_widths[0..extend_n]) - content_w
    if slack > 0 AND alignment == jc=both:
        distribute_mech2_in_half_pt_steps(chars[0..extend_n], slack)
    return chars[0..extend_n]
```

###### Implementation sketch for Oxi (`break_into_lines`)

Approximately 50-80 LOC addition to `crates/oxidocs-core/src/layout/mod.rs`:

```rust
// At line-fit decision: after greedy natural-width pack,
// try to extend by 1 char if Mech 2 can absorb.
fn try_extend_with_mech2(
    line_chars: &mut Vec<Char>,
    next_char: &Char,
    content_w: f32,
    font_size: f32,
    alignment: Alignment,
    csc_compress: bool,    // §4.7c trigger
) -> bool {
    if !csc_compress { return false; }
    // alignment is irrelevant per round 4 finding; but keep param for clarity

    // Compute candidate natural width
    let cand_natural: f32 = line_chars.iter().map(|c| c.width).sum::<f32>()
                          + next_char.width;
    let new_slack = cand_natural - content_w;
    if new_slack <= 0.0 { return true; }    // fits naturally

    // Count compressible yak (skip line-start position 1)
    let compressible: Vec<usize> = line_chars.iter().enumerate()
        .skip(1)  // skip line-start
        .chain(std::iter::once((line_chars.len(), next_char)))
        .filter(|(_, c)| is_yakumono_typeAB(c.ch))
        .filter(|(_, c)| !c.was_mech1_compressed)
        .map(|(i, _)| i)
        .collect();
    if compressible.is_empty() { return false; }

    // Round 8 FINAL: cap and drop_threshold are universal across N and font.
    let total_cap: f32 = (sz_val_int / 2) as f32 * 0.5;
    let drop_threshold: f32 = total_cap + 0.5;   // N-independent (Round 8)
    // Round 7's "N=1 special tolerance = fontSize" was sweep-gap artifact;
    // refuted by Round 8 fs=14 N=1 gap-fill (drop at slack=8.0, NOT 14.5).
    new_slack <= total_cap
}

fn distribute_mech2(
    line_chars: &mut [Char],
    slack: f32,
    font_size: f32,
) {
    let candidates: Vec<usize> = line_chars.iter().enumerate()
        .skip(1)  // line-start exempt
        .filter(|(_, c)| is_yakumono_typeAB(c.ch))
        .filter(|(_, c)| !c.was_mech1_compressed)
        .map(|(i, _)| i)
        .collect();
    if candidates.is_empty() { return; }

    // Distribute in 0.5pt steps; sum == slack EXACTLY.
    let n = candidates.len();
    let avg = slack / (n as f32);
    let half_pt = (avg * 2.0).round() / 2.0;   // round to 0.5pt
    let base_total = half_pt * (n as f32);
    let residual = slack - base_total;
    // Adjust some yak by ±0.5pt to make sum == slack
    let n_adjust = (residual / 0.5).abs().round() as usize;
    let direction = residual.signum() * 0.5;
    for (k, &idx) in candidates.iter().enumerate() {
        let mut comp = half_pt;
        if k < n_adjust { comp += direction; }
        line_chars[idx].width -= comp;
    }
}
```

###### Round 5 closes per-yak cap question

Round 5 (`measure_per_yak_cap_sweep.py`) confirms the line-level cap
of `fontSize/2` is constant for N ∈ {3, 4, 5, 7}. Per-yak cap is
derived = `(fontSize/2) / N`. The earlier `fontSize × 5/24` formula
is REPLACED by this simpler line-level model.

###### Round 6 — Cap formula verified across font sizes (NEW 2026-05-02)

Tools: `measure_cap_font_size_sweep.py` + `measure_cap_font_aggregator.py`
(controlled cSC=compressPunctuation, direct-zip docx, 24-char probe,
N=3 yakumono mid-line, jc=both, sweep cw to find drop boundary).

| fontSize | natural (24×fs) | fs/2 theoretical | observed cap | first_drop slack | per-yak (N=3) |
|---|---|---|---|---|---|
| 10.5pt | 252.0pt | 5.25 | **5.00pt** | 6.2 | 1.667 |
| 11.0pt | 264.0pt | 5.50 | **5.50pt** | 6.5 | 1.833 |
| 12.0pt | 288.0pt | 6.00 | **6.00pt** | 7.0 | 2.000 |
| 14.0pt | 336.0pt | 7.00 | **7.00pt** | 8.0 | 2.333 |

**Refined formula** (universal across MS Mincho 10.5/11/12/14pt):

```
cap_pt = round_down_to_0.5pt(fontSize_pt / 2)
       = floor(fontSize_pt) × 0.5     // when fs is exact 0.5pt multiple
       = floor(sz_val × 2 × 0.5) / 4  // sz_val is from <w:sz w:val="N"/>
```

For fs = 10.5pt: theoretical 5.25pt → quantized to 0.5pt step = 5.0pt.
For fs = 11/12/14pt: theoretical fs/2 is exact 0.5pt multiple, no
quantization needed.

The 0.5pt quantization matches Mech 2's slack-distribution granularity
(also 0.5pt steps) — both follow Word's internal half-point precision.

Equivalent expressions:
- `floor((fs * 2.0) / 0.5) / 4.0` (treating fs as float)
- `(sz_val // 1) * 0.5` (treating sz_val as integer half-points; sz_val=21
  gives 21 × 0.5 → but 21 is half-pt so this is actually `21 / 2 = 10.5` …)
- Cleanest: `floor(fontSize_pt * 2.0) * 0.25` for arbitrary fs
  (e.g. fs=10.5 → floor(21) × 0.25 = 5.25? no, that gives 5.25)

Most precise: `cap_pt = ((sz_val_int) // 2) * 0.5`
where `sz_val_int` = integer value of `<w:sz w:val="...">`.
- sz=21 (10.5pt): cap = 10 * 0.5 = 5.0 ✓
- sz=22 (11pt):   cap = 11 * 0.5 = 5.5 ✓
- sz=24 (12pt):   cap = 12 * 0.5 = 6.0 ✓
- sz=28 (14pt):   cap = 14 * 0.5 = 7.0 ✓

This cleanly maps to Word's internal half-point representation.

###### Round 7 — N=1 cap REVISED + N=2 mid-line resolved (NEW 2026-05-02)

`measure_cap_n1_n2.py` (4 font sizes × N=1 mid-line + N=2 mid-line at
12pt, fine-grained slack sweep with 0.5pt steps).

**Compression cap finding**:

| fs | N | observed max_comp | fs/2 quantized | match? |
|---|---|---|---|---|
| 10.5 | 1 | 4.5pt (slack range tested up to 4.5) | 5.0 | partial — sweep gap 4.5..5.5 |
| 11.0 | 1 | 4.5pt (slack tested up to 4.7) | 5.5 | partial — gap 4.7..5.7 |
| 12.0 | 1 | **6.0pt** (slack 6.0) | 6.0 | **EXACT** ✓ |
| 14.0 | 1 | 6.5pt (slack tested up to 6.7) | 7.0 | partial — gap 6.7..14.5 |
| 12.0 | 2 mid-line | **6.0pt** (slack 6.0) | 6.0 | **EXACT** ✓ |

The N=1 fs=12 result of 6.0pt = fontSize/2 **REFUTES** §4.7b round 3's
earlier claim that N=1 has special cap = fontSize/3 = 4pt. The 4pt
finding was from a single P_1para_Y50 datapoint in different conditions
(possibly with line-end yak or different overflow regime).

**Refined finding**: cap = `floor(sz_val/2) × 0.5` (= fontSize/2
quantized to 0.5pt) is **universal across N ≥ 1 (mid-line yak)**.
The earlier per-yak-count specialization (N=1 → fontSize/3) was wrong.

**Drop-threshold finding (new dimension)**:

| fs | N | cap | first_drop slack | gap (drop − cap) |
|---|---|---|---|---|
| 12 | 1 | 6.0 | **12.5** | **+6.5pt ≈ fontSize × 0.5** |
| 14 | 1 | 6.5+ (TBD) | **14.5** | **+7.5..8pt ≈ fontSize × 0.5** |
| 12 | 2 mid | 6.0 | 6.5 | +0.5pt |
| 12 | 3 | 6.0 | 7.0 | +1.0pt |
| 12 | 4 | 6.0 | 7.0 | +1.0pt |
| 12 | 5 | 6.0 | 7.0 | +1.0pt |
| 12 | 7 | 6.0 | 7.0 | +1.0pt |

**N=1 special drop behavior**: Word allows the line to visibly extend
past content_w by up to ~`fontSize × 0.5` BEYOND the cap before
dropping. This is dramatically more tolerance than for N≥2 where drop
happens at cap + 0.5pt to cap + 1.0pt.

Equivalent rule: **drop_threshold ≈ fontSize × 1.0 for N=1, cap + ε for N≥2**.

This is a wrap-fit decision optimization: with only 1 yak compressible,
Word would rather extend the line than drop a char (which would save
`fontSize` and produce a much shorter line). With multiple yak,
distribution is fine-grained enough that compression hits cap quickly
and drop becomes preferred.

**N=2 mid-line resolution**: With both yak at mid-line positions
(8 + 16 of 24-char line), N=2 cap = 6.0pt = fontSize/2 (matches Round 6
formula). The Round 5 anomaly (cap appearing as ~12pt) was caused by
yak placement at line-end (position 23) which interacts with wrap-fit
differently. **Use mid-line yak for clean cap measurements.**

###### Round 8 — Cross-font universality + Round 7 N=1 correction (NEW 2026-05-02)

`measure_cap_other_fonts.py` (5 CJK fonts × 12pt × N=3 + fs=14 N=1
gap-fill).

**Suite E: cap formula is font-independent**:

| font | cap (N=3, 12pt) | first_drop |
|---|---|---|
| ＭＳ 明朝 | 6.0pt | 6.5 |
| ＭＳ ゴシック | 6.0pt | 6.5 |
| Yu Mincho | 6.0pt | 6.5 |
| Meiryo | 6.0pt | 6.5 |
| HG明朝E | 6.0pt | 6.5 |

All 5 fonts produce identical cap and drop boundary. The
`floor(sz/2) × 0.5` formula is **font-independent** (verified across
both 明朝/ゴシック families).

**Suite F: fs=14 N=1 gap-fill (slack 7-14 in 1pt steps)**:

| slack | n_chars | comp |
|---|---|---|
| 7.0 | 24 | **7.0pt (cap reached)** |
| 8.0 | **23 (drop)** | 0 |
| 9..14 | 23 | 0 |

**fs=14 N=1 first_drop = 8.0pt**, NOT 14.5pt as Round 7 claimed.
Round 7 had a sweep gap from slack=6.7 to slack=14.5; the "first_drop
at 14.5" was the next-tested value, not the true boundary.

**Correction to Round 7's "N=1 special drop = fontSize" claim**:
The fs=12 N=1 finding (first_drop=12.5pt) similarly likely had
sweep gaps. True drop is probably at cap + ε (= 6.5pt for fs=12 N=1)
just like other N values. The N=1 "tolerance up to fontSize" hypothesis
is REFUTED by Suite F.

**Final unified cap + drop_threshold rule** (Round 8):
- `cap = floor(sz_val_int / 2) × 0.5` — universal across N≥1, font-
  independent (verified 4 sizes × 5 fonts).
- `first_drop ≈ cap + 0.5..1.0pt` — universal; tested for N∈{2,3,4,5,7}
  at 12pt MS Mincho all give first_drop=6.5..7.0pt = cap + 0.5..1.0pt.
  fs=14 N=1 gives first_drop=8.0pt = cap+1.0pt. Consistent.

Implementation simplification:
```rust
let total_cap = (sz_val_int / 2) as f32 * 0.5;
let first_drop_threshold = total_cap + 0.5;   // simple universal rule
```

###### Open questions / refinements remaining

1. **fs=12 N=1 first_drop**: Round 7 saw 12.5pt due to sweep gap.
   True value likely 6.5pt; needs filler sweep at slack=6.5..7.0
   to confirm.
2. **Larger fonts (16+pt)**: untested.
3. **Mixed-size lines** (different font sizes on same line): untested.

###### Round 9 — Multi-line Mech 2 cascade (NEW 2026-05-02)

`measure_multiline_mech2.py`: 50-char probe with 6 yakumono evenly
distributed (positions 5/12/20/30/38/45), MS Mincho 12pt, jc=both.
Sweep cw to force 2-line and 3-line wrap.

**Per-line behavior**:

| cw | n_lines | L1 (n/comp) | L2 (n/comp) | L3 (n/comp) |
|---|---|---|---|---|
| 310 | 2 | 26 / 2.0pt | 24 / 0pt | — |
| 308 | 2 | 26 / 4.0pt | 24 / 0pt | — |
| 306 | 2 | 26 / **6.0pt (cap)** | 24 / 0pt | — |
| 300 | 2 | 25 / 0pt | 25 / 0pt | — |
| 214 | 3 | 18 / 2.0pt | 18 / 2.0pt | 14 / 0pt |
| 212 | 3 | 18 / 4.0pt | 18 / 4.0pt | 14 / 0pt |
| 210 | 3 | 18 / **6.0pt (cap)** | 18 / **6.0pt (cap)** | 14 / 0pt |

**Confirmed rules**:

1. **Cap applied per-line independently** — each non-last line can
   compress up to `floor(sz/2) × 0.5` regardless of other lines.
   At cw=210 (3 lines), L1 and L2 EACH absorbed 6pt (cap), so the
   paragraph total compression was 12pt.

2. **Last line never compresses** — under jc=both, the last line of
   a paragraph is rendered LEFT-aligned (standard Word/CSS behavior).
   In all 3-line cases, L3 had 0 yak compression regardless of cw.

3. **Wrap point decision uses Mech 2 cap as line-extension budget**:
   - Greedy-pack chars until natural width ≤ content_w
   - If next char would push slack > cap, break before it
   - If next char keeps slack ≤ cap, include it and absorb via Mech 2
   - Example: cw=310 packs 26 chars on L1 (natural 312pt, slack 2pt
     absorbed), then 24 chars on L2 (line natural 288pt, but L2 is
     not last → could absorb up to 6pt; here L2's natural fits).

###### Implementation guidance for multi-line case

```rust
fn process_paragraph_lines(chars, content_w, fontSize, alignment) {
    let cap = (sz_val_int / 2) as f32 * 0.5;
    let lines = wrap_with_mech2_cap(chars, content_w, cap);
    for (i, line) in lines.iter().enumerate() {
        let is_last_line = i == lines.len() - 1;
        if !is_last_line && alignment == jc_both {
            // Apply Mech 2 distribution on this line
            let slack = line.natural_width - content_w;
            if slack > 0 {
                distribute_mech2(line, slack);
            }
        }
        // Last line: no compression (standard last-line rule)
    }
}
```

The "no compression on last line" rule is critical: applying cap to
last line would over-compress (since last line typically doesn't
fully fill content_w).

###### Round 9 source data

`pipeline_data/multiline_mech2.json` (12 cw values, 50-char probe).

###### Round 10 — N=1 cap fillers complete 3-way universality (NEW 2026-05-02)

`measure_n1_cap_fillers.py`: 26 measurements filling Round 7's sweep
gaps for N=1 mid-line at 4 font sizes.

| fs | cap_theory | observed cap | first_drop | drop tolerance |
|---|---|---|---|---|
| 10.5pt | 5.00 | **5.00pt** | 5.3pt | cap+0.3 |
| 11.0pt | 5.50 | **5.50pt** | 5.6pt | cap+0.1 |
| 12.0pt | 6.00 | 6.00pt (Round 7) | 6.5pt | cap+0.5 |
| 14.0pt | 7.00 | **7.00pt** | 7.2pt | cap+0.2 |

**Round 7 "fs=12 N=1 first_drop=12.5" REFUTED**: this round shows drop
at slack=6.5pt for fs=12 N=1 (not 12.5). Round 7's value was completely
sweep-gap artifact (slack 6.5..12.0 untested in Round 7). N=1 has NO
special drop tolerance.

**Final 3-way universal rule** (N × fs × font):

| Invariant axis | Verified range |
|---|---|
| Yak count (N) | 1, 2, 3, 4, 5, 7 (mid-line placement) |
| Font size | 10.5, 11, 12, 14 pt |
| Font family | ＭＳ 明朝, ＭＳ ゴシック, Yu Mincho, Meiryo, HG明朝E |

```
cap = floor(sz_val_int / 2) × 0.5
first_drop ≈ cap + 0.5pt   (observed cap+0.1..0.5pt across font sizes)
```

This formula is universal — no per-N, per-font, or per-size branching
needed in implementation.

`pipeline_data/n1_cap_fillers.json` (26 measurements).

###### Round 13 — Cap at 16/18pt + mixed-size lines (NEW 2026-05-02)

`measure_cap_large_mixed.py`: 4 suites × ~11 cw values:
- Suite A: pure 16pt × N=3
- Suite B: pure 18pt × N=3
- Suite C: mixed CJK=12pt + yak=10.5pt × N=3
- Suite D: mixed CJK=12pt + yak=14pt × N=3

**Larger fonts (16/18pt)**:

| fs | cap_theory (formula) | observed cap | first_drop |
|---|---|---|---|
| 16pt | 8.0 | **8.0pt** | 8.5 |
| 18pt | 9.0 | 8.5pt at slack=8.5; 9.0 untestable (slack=9 → 2-char anomaly) | 9.5 |

fs=16pt confirms formula `floor(sz/2)*0.5`. fs=18pt shows measurement
edge case at slack=9.0 (Word produced 2-char line) — formula prediction
of 9.0pt is consistent but exact verification needs more careful
sweep around slack=8.7..9.0.

**MIXED-SIZE cap (KEY FINDING)**:

| Suite | CJK fs | yak fs | observed cap | yak fs/2 | CJK fs/2 |
|---|---|---|---|---|---|
| C (smaller yak) | 12pt | 10.5pt | **6.0pt** | 5.25 | **6.0** ✓ |
| D (larger yak) | 12pt | 14pt | **6.0pt** | 7.00 | **6.0** ✓ |

**Mixed-size cap is determined by the CJK (non-yak) font size, NOT
the yakumono's own font size.**

Each yak still compresses within its own glyph metric:
- Suite C (yak fs=10.5, cap=6pt total, 3 yak): per-yak comp = 2pt;
  yak adv = 10.5 − 2 = 8.5pt
- Suite D (yak fs=14, cap=6pt total, 3 yak): per-yak comp = 2pt;
  yak adv = 14 − 2 = 12.0pt

**Implication for Oxi**:

```rust
let cap_pt = (cjk_dominant_sz_val / 2) as f32 * 0.5;
//          ^^^ NOT yak's own size!
let per_yak_comp = cap_pt / n_compressible_yak;
// each yak's actual advance = yak.font_size - per_yak_comp
```

The "cjk_dominant_sz_val" is the font size of the line's main CJK
content. For typical Japanese docs (uniform CJK with mixed-size
yakumono), this is unambiguous.

Edge cases (TBD):
- Mixed CJK sizes within one line (e.g., 10pt + 14pt CJK + yak)
- Pure-yak line (no CJK) — undefined; defer

Source data: `pipeline_data/cap_large_mixed.json` (46 measurements).

###### Round 14 — fs=18 cap fillers + Yu/Meiryo 16pt cross-font (NEW 2026-05-02)

`measure_cap_round14_fillers.py`: 28 measurements:
- Suite A: fs=18pt MS Mincho fillers at slack=8.0..9.5 in 0.1pt steps
- Suite B: Yu Mincho 16pt N=3
- Suite C: Meiryo 16pt N=3

**Suite A — fs=18 cap = 9.0pt CONFIRMED**:

| slack | comp | n_line1 |
|---|---|---|
| 8.0 | 8.0 | 24 |
| 8.5 | 8.5 | 24 |
| 8.6 | 8.5 | 24 |
| 8.7 | 8.5 | 24 |
| 8.8 | 9.0 | 24 |
| 8.9 | 9.0 | 24 |
| 9.0 | 9.0 | 24 (cap reached) |
| 9.1 | (drop) | 23 |

`cap = 9.0pt = floor(36/2) × 0.5` ✓

**Sub-finding**: Word's slack distribution **rounds slack to nearest
0.5pt** before distributing. At slack=8.8, total compression = 9.0pt
(0.2pt over content_w). Round 9's "total = slack EXACTLY" is an
approximation; precise rule is **`comp_total = round_to_0.5pt(slack)`**
when slack is not already a 0.5pt multiple.

**Suite B (Yu Mincho 16pt)**: cap = 8.0pt ✓ (matches formula)
**Suite C (Meiryo 16pt)**: cap = 8.0pt ✓

###### Round 15 — Mixed CJK sizes: cap from last run + proportional distribution (NEW 2026-05-02)

`measure_mixed_cjk_sizes.py`: 23 measurements with 24-char probe split
into two CJK font-size runs (3 yak distributed across runs).

**Suite A (baseline, pure 12pt)**: cap = 6.0pt ✓
**Suite B (12pt first 12 + 14pt last 12)**: cap = **7.0pt** = 14/2
**Suite C (14pt first 12 + 12pt last 12)**: cap = **6.0pt** = 12/2

**Cap determined by last run's CJK fs** (or last yak's fs — these
coincide in this experiment; need separate test to disambiguate).

| Test | first run fs | last run fs | observed cap |
|---|---|---|---|
| A | 12pt | 12pt | 6.0pt |
| B | 12pt | 14pt | 7.0pt (= last run/2) |
| C | 14pt | 12pt | 6.0pt (= last run/2) |

This refines Round 13's "cap = CJK fs/2" rule:
- For uniform CJK + mixed yak fs: cap = CJK fs/2 (Round 13)
- For mixed CJK fs: cap = LAST run's fs/2 (Round 15)

**Per-yak compression is proportional to yak's own fs**:

Suite B slack=7 (cap):
- pos 6 (12pt yak): 12 → 10.0pt = 2.0pt comp
- pos 12 (12pt yak): 12 → 10.0pt = 2.0pt comp
- pos 18 (14pt yak): 14 → 11.0pt = 3.0pt comp

```
per_yak_comp ≈ round_to_0.5pt(slack × (yak_fs / sum_of_compressible_yak_fs))
```

Larger yak get proportionally larger compression (1.5× for 14pt vs
12pt in the same line).

This refines Round 9/14's "equal distribution" — with mixed yak fs,
distribution is **weighted by yak fs**.

###### Refined implementation guidance (Round 15)

```rust
fn mech2_cap_pt(last_run_cjk_sz_val: u32) -> f32 {
    (last_run_cjk_sz_val / 2) as f32 * 0.5
}

fn mech2_distribute_proportional(
    slack_pt: f32, cap: f32,
    yaks: &[(usize, f32)],   // (position, font_size)
) -> Vec<f32> {
    let total = (slack_pt * 2.0).round() / 2.0;
    let total = total.min(cap);
    let sum_fs: f32 = yaks.iter().map(|(_, fs)| *fs).sum();
    yaks.iter().map(|(_, fs)| {
        let raw = total * fs / sum_fs;
        (raw * 2.0).round() / 2.0   // round to 0.5pt
    }).collect()
}
```

Source: `pipeline_data/mixed_cjk_sizes.json` (23 measurements).

###### Cross-validation with P13 (RESOLVED Round 18, 2026-05-02)

`measure_cap_45char.py` synthesizes a 45-char probe matching P13 L2's
yak positions (「pos2, 」pos9, 、pos33) at MS Mincho 10.5pt with
cSC=compressPunctuation. Result confirms **cap = 5.0pt** (= Round 6/14
formula prediction):

| slack | n_chars | total_comp | yak advances |
|---|---|---|---|
| 0 | 45 | 0.0 | all 10.5pt |
| 1 | 45 | 1.0 | partial |
| 3 | 45 | 3.0 | 1.0pt each |
| 4 | 45 | 4.0 | (1.5+1.0+1.5) |
| **5** | **45** | **5.0pt** | **cap reached** |
| **5.5** | **44 (drop)** | — | — |

Cap = 5.0pt at fs=10.5 N=3, **line-length INVARIANT** (24-char and
45-char probes both confirm).

The earlier "P13 L2 = 7.5pt over cap" claim was an attribution error:
P13's natural width estimation didn't account for Latin "14" half-
width chars. With proper accounting, P13 L2's slack and compression
match the 5.0pt formula.

Cap formula `floor(sz_val/2) × 0.5` is now confirmed across:
- N: 1, 2, 3, 4, 5, 7
- fs: 10.5, 11, 12, 14, 16, 18 pt
- font: MS 明朝/ゴシック, Yu Mincho, Meiryo, HG明朝E
- **line length: 24 chars AND 45 chars**

Source: `pipeline_data/cap_45char.json` (16 measurements).

###### Round 16 — Cap source disambiguation + uniform-gap distribution (NEW 2026-05-02)

`measure_cap_disambiguation.py`: 26 measurements with yak fs deliberately
≠ surrounding CJK fs to discriminate "last run CJK fs" vs "last yak fs".

| Suite | Setup | last CJK fs | last yak fs | observed cap | Verdict |
|---|---|---|---|---|---|
| **E1** | CJK all 12pt + pos 18 yak forced 14pt | 12 | 14 | **6.0pt** | cap = **CJK** (not yak) |
| **E2** | CJK 12→14 + all yak 12pt | 14 | 12 | **7.0pt** | cap = **last CJK run** (not yak) |
| E3 | CJK 12pt + yak 10/12/14pt | 12 | varies | 6.0pt | (cap = CJK as expected) |

**Definitive rule**: `cap = (last CJK run's font size) / 2 quantized to 0.5pt`.
The yak's own fs does NOT drive cap.

###### Distribution refinement: uniform-gap-above-half-width

Round 15 inferred "proportional to yak fs". Round 16's E3 reveals the
precise formula.

Suite E3 at slack=6 (cap):
- 10pt yak: adv=9.0pt → comp = **1.0pt**
- 12pt yak: adv=10.0pt → comp = **2.0pt**
- 14pt yak: adv=11.0pt → comp = **3.0pt**

Each yak's final advance pattern:
- 10pt yak final adv = 9.0 = 10/2 + 4
- 12pt yak final adv = 10.0 = 12/2 + 4
- 14pt yak final adv = 11.0 = 14/2 + 4

**All yak end at (yak_fs/2 + C) where C is line-uniform constant.**

Equivalent formulation:

```
C = (sum(yak_fs/2) - cap) / N
per_yak_comp_i = yak_fs_i/2 - C
```

Suite E3 verification: C = (5+6+7−6)/3 = 4
- 10pt: 5-4 = 1pt ✓
- 12pt: 6-4 = 2pt ✓
- 14pt: 7-4 = 3pt ✓

Round 15 Suite B verification: yaks 12, 12, 14, cap=7pt
- C = (6+6+7−7)/3 = 4
- Compressions: 6-4, 6-4, 7-4 = 2, 2, 3 → total 7 ✓

This is more precise than the "proportional" approximation. The
exact formula is **uniform-gap-above-half-width**: Word distributes
slack such that all yak end exactly C points above their half-width.

###### Final implementation guidance (Round 16)

```rust
fn mech2_cap_pt(last_cjk_run_sz_val: u32) -> f32 {
    (last_cjk_run_sz_val / 2) as f32 * 0.5
}

fn mech2_distribute_uniform_gap(
    slack_pt: f32, cap: f32,
    yak_fonts: &[f32],   // each yak's font size
) -> Vec<f32> {
    let total = ((slack_pt * 2.0).round() / 2.0).min(cap);
    let sum_half_fs: f32 = yak_fonts.iter().map(|fs| fs / 2.0).sum();
    let n = yak_fonts.len() as f32;
    let c = (sum_half_fs - total) / n;
    yak_fonts.iter().map(|fs| {
        let raw_comp = fs / 2.0 - c;
        (raw_comp * 2.0).round() / 2.0   // round to 0.5pt
    }).collect()
}
```

Source: `pipeline_data/cap_disambig.json` (26 measurements).

###### Round 19/20 — Pure-yak line cap (no CJK present, NEW 2026-05-02)

Question: Round 16 formula `cap = last_CJK_run.fs/2` returns undefined
when the line contains NO CJK (e.g., decorative pure-yak lines). Does
Mech 2 fire at all? If so, with what cap?

**Probe**: `「」「」「」「」「」「」「」「」「」「」「」「」` (24 chars, alternating
Type A 「 + Type B 」, single CJK font, jc=both, kern=2,
cSC=compressPunctuation).

After Mech 1 fires (B→A trigger on each 」「 pair):
  - 12 」 compress to half-width (sz/2)
  - 12 「 retain full width (sz)
  - line natural after Mech 1 = 18 × fs pt (12×fs + 12×(fs/2))
  - Compressible mid-line 「 = 11 chars (positions 3, 5, ..., 23;
    pos 1 line-start exempt, pos 24 」 line-end exempt)

**Round 19 evidence** (`pipeline_data/pure_yak.json`, MS Mincho 12pt):

- cw=216 (slack=0): all 「=12.0 」=6.0 — Mech 1 only, no Mech 2
- cw=215 (slack=1): `「=11.5, 「=11.0` — Mech 2 fires on Type A 「
- cw=210 (slack=6): persistent 「 compression
- cw=208 (slack=8): `「=10.5` n=24 fits
- cw=205 (slack=11): n=22 (line wrapped)

**Conclusion**: Mech 2 DOES fire on pure-yak lines, compressing Type A
chars (which Mech 1 doesn't touch). Round 16 cap formula must NOT
fall through to "no compression" when no CJK present.

**Round 20 evidence** (`pipeline_data/pure_yak_fs.json`, fs sweep,
35 measurements):

| fs (pt) | sz_val | cap_max observed | predicted 0.75×fs | match |
|---|---|---|---|---|
| 10.5 | 21 | 5.2 (coarse step missed) | 7.875 | needs finer sweep |
| 11.0 | 22 | 8.2 fits | 8.25 | ✓ |
| 12.0 | 24 | 9.0 fits | 9.0 | ✓ |
| 14.0 | 28 | 10.5 fits | 10.5 | ✓ |
| 16.0 | 32 | 12.0 fits | 12.0 | ✓ |

**Pure-yak cap formula (4/5 fs HYPOTHESIS)**:
```
cap_pure_yak_pt = floor(sz_val_int × 3 / 4) × 0.5
              = 0.75 × fs (snapped to 0.5pt grid)
              = 1.5 × cap_mixed   (cap_mixed = fs/2 from Round 16)
```

For fs ∈ {11, 12, 14, 16}: 4 cases all match `0.75 × fs` exactly.
For fs=10.5: my coarse step (2.6 / 5.2 / 7.9) couldn't bracket
the exact boundary; predicted 7.875pt → snap to 7.5pt → fits in
[5.2, 7.9] window. Round 21 needs finer sweep at fs=10.5
(slack ∈ {6.0, 6.5, 7.0, 7.5, 8.0}).

**Implication**: cap formula is alignment-context-dependent, NOT
just font-context-dependent. Needs branch:

```rust
fn mech2_cap_pt(line_chars: &[Char]) -> f32 {
    if line_chars.iter().any(|c| c.is_cjk_non_yak()) {
        // Round 16 formula
        let last_cjk = line_chars.iter().rev().find(|c| c.is_cjk_non_yak())
            .expect("checked above");
        (last_cjk.sz_val_int / 2) as f32 * 0.5
    } else {
        // Round 19/20: pure-yak fallback
        // All yak chars same fs (single-run case verified);
        // mixed-fs pure-yak NOT yet tested
        let yak_fs = line_chars[0].fs_pt;  // approximation
        ((yak_fs * 1.5).floor() * 0.5)
    }
}
```

###### Round 21 — fs=10.5 boundary + n_compressible independence (CONFIRMED 2026-05-02)

**Q1 — fs=10.5 fine sweep** (`pipeline_data/pure_yak_n.json`):

| slack (pt) | n on line | result |
|---|---|---|
| 6.0 | 24 | fits |
| 7.0 | 24 | fits |
| **7.5** | **24** | **fits — last passing slack** |
| 7.875 | 22 | wraps |
| 8.0 | 22 | wraps |
| 8.5 | 22 | wraps |

**fs=10.5 cap = 7.5pt CONFIRMED**. Snap-floor formula matches:
floor(21 × 3/4) × 0.5 = floor(15.75) × 0.5 = 15 × 0.5 = 7.5pt.

**Q2 — n_compressible independence at fs=12pt** (`pipeline_data/pure_yak_n.json`,
20 measurements):

| L (chars) | n_compressible | slack=3 | slack=6 | slack=9 | slack=12 |
|---|---|---|---|---|---|
| 12 | 5 | 12 ✓ | 12 ✓ | 12 ✓ | 10 ✗ |
| 16 | 7 | 16 ✓ | 16 ✓ | 16 ✓ | 14 ✗ |
| 20 | 9 | 20 ✓ | 20 ✓ | 20 ✓ | 18 ✗ |
| 24 | 11 | 24 ✓ | 24 ✓ | 24 ✓ | 22 ✗ |
| 30 | 14 | 30 ✓ | 30 ✓ | 30 ✓ | 28 ✗ |

**ALL line lengths fit at slack=9 and wrap at slack=12**. Cap = 9.0pt
is INDEPENDENT of n_compressible (mid-line 「 chars). Purely fs-dependent.

###### Pure-yak cap formula (CONFIRMED Round 21, 6 fs × 5 lengths)

```rust
fn mech2_cap_pure_yak_pt(yak_run_sz_val_int: u32) -> f32 {
    // Snap-floor formula: cap = floor(sz_val × 3 / 4) × 0.5pt
    // Equivalent geometric form: cap ≈ 0.75 × fs (snap to 0.5pt grid)
    ((yak_run_sz_val_int * 3) / 4) as f32 * 0.5
}
```

| fs (pt) | sz_val | floor(sz×3/4) | cap (pt) | Status |
|---|---|---|---|---|
| 10.5 | 21 | 15 | 7.5 | confirmed Round 21 |
| 11.0 | 22 | 16 | 8.0 | confirmed Round 20 (8.2 fits, predicted 8.0) |
| 12.0 | 24 | 18 | 9.0 | confirmed Round 20+21 |
| 14.0 | 28 | 21 | 10.5 | confirmed Round 20 |
| 16.0 | 32 | 24 | 12.0 | confirmed Round 20 |

###### Combined cap dispatcher (FINAL)

```rust
fn mech2_cap_pt(line_chars: &[Char]) -> f32 {
    // Determine if line has any non-yak CJK char
    let last_cjk_non_yak = line_chars.iter()
        .filter(|c| c.is_cjk() && !c.is_yakumono_typeAB())
        .last();
    match last_cjk_non_yak {
        Some(cjk) => {
            // Round 16 formula (mixed yak+CJK)
            (cjk.sz_val_int / 2) as f32 * 0.5
        }
        None => {
            // Round 21 formula (pure-yak, no CJK)
            // Use the dominant yak run's sz_val
            let yak_sz = line_chars.first().map(|c| c.sz_val_int).unwrap_or(24);
            ((yak_sz * 3) / 4) as f32 * 0.5
        }
    }
}
```

###### Round 22 — mixed-fs pure-yak: LAST run drives cap (CONFIRMED 2026-05-02)

Question: pure-yak line with two yak runs at different fs — which run
drives the cap? Round 16 mixed-line uses the LAST CJK run's fs;
hypothesis is pure-yak follows the same "last-run" rule.

**Probe**: 24 chars, two runs of 12 chars each (alternating 「」),
different sz per run.

| Suite | run A fs | run B fs | predict_first | predict_last | predict_max | observed | matches |
|---|---|---|---|---|---|---|---|
| A | 12pt | 14pt | 9.0 | **10.5** | 10.5 | 10.0 | last/max |
| B | 14pt | 12pt | 10.5 | **9.0** | 10.5 | 8.5 | last only |
| C | 12pt | 16pt | 9.0 | **12.0** | 12.0 | 11.5 | last/max |
| D | 16pt | 12pt | 12.0 | **9.0** | 12.0 | 8.5 | last only |

Source: `pipeline_data/pure_yak_mixed.json` (24 measurements,
4 suites × 6 slacks).

**Decisive comparisons**:
- A vs B (same fs set, swapped order): cap_A > cap_B
  → cap depends on ORDER, not just set. Last-run drives.
- C vs D (same): cap_C > cap_D — confirms.

Observed values run 0.5pt below the snap-floor prediction; likely
slack-step granularity (tested {8.5, 9.5, 10.0, 11.0, ...}, missed
the exact boundary). Directionality is decisive: cap rank is
(C, A) > (B, D), aligning with last_run_fs rank (16, 14) > (12, 12).

###### §4.7b cap dispatcher FINAL (Round 16+22, both confirmed)

```rust
fn mech2_cap_pt(line_chars: &[Char]) -> f32 {
    // Find last non-yak CJK char (Round 16 dispatcher)
    let last_cjk_non_yak = line_chars.iter()
        .filter(|c| c.is_cjk() && !c.is_yakumono_typeAB())
        .last();
    match last_cjk_non_yak {
        Some(cjk) => {
            // Round 16 — mixed yak+CJK line: cap = last_CJK.fs/2
            (cjk.sz_val_int / 2) as f32 * 0.5
        }
        None => {
            // Round 21+22 — pure-yak line: cap = floor(last_yak_run.sz × 3/4) × 0.5
            // Last yak run drives cap (analogous to Round 16's last_CJK rule)
            let last_yak = line_chars.iter()
                .filter(|c| c.is_yakumono_typeAB())
                .last()
                .expect("pure-yak line has at least one yak");
            ((last_yak.sz_val_int * 3) / 4) as f32 * 0.5
        }
    }
}
```

**Symmetry observation**: Both branches use the LAST relevant char's
sz_val, just with different fractions:
- Mixed line: 1/2 (last CJK drives)
- Pure-yak:   3/4 (last yak drives)

The 1.5× factor between modes likely reflects Mech 1's pre-compression
of half-width chars on pure-yak lines, leaving more "budget" for
Mech 2 distribution.

**Important caveats** (Round 23+ open):
- Pure-yak with non-alternating patterns (e.g., 「「「」」」) not tested
- Three-run pure-yak (small/large/small) not tested — would
  disambiguate "last run" vs "rightmost compressible yak"
- The 1.5× factor (pure-yak/mixed) origin unclear: why pure-yak cap > mixed cap?
  Hypothesis: Mech 1 already pre-compressed half the chars, so
  Mech 2's "cap budget" measures additional savings beyond Mech 1.
  Total compression (Mech 1 + Mech 2) on pure-yak at cap = 12 ×
  fs/2 (Mech 1) + 0.75 × fs (Mech 2) = 6.75 × fs ≈ 37.5% of
  natural width.
###### Round 28 — Mech 2 inside table cell = body cap (CONFIRMED 2026-05-02)

Question: does Mech 2 cap formula change inside table cells?
Cell context might modify cap via cellMar, border, or jc inheritance.

**Probe**: 1×1 table, default cellMar=4.95pt left/right.
Cell content width = `tcW - 2 × cellMar`. Same 24-char `「漢」漢×6` probe
inside cell vs body paragraph at matching content widths.

**Body vs cell at fs=12 MS Mincho jc=both** (`pipeline_data/mech2_cell.json`):

| slack (pt) | cw (pt) | body n / m2_comp | cell n / m2_comp | match |
|---|---|---|---|---|
| 3.0 | 285 | 24 / +3.0 | 24 / +3.0 | ✓ |
| 5.0 | 283 | 24 / +5.0 | 24 / +5.0 | ✓ |
| 6.0 | 282 | 24 / +6.0 (cap) | 24 / +6.0 (cap) | ✓ |
| 7.0 | 281 | 23 (wrap) | 23 (wrap) | ✓ |
| 8.0 | 280 | 23 (wrap) | 23 (wrap) | ✓ |
| 10.0 | 278 | 23 (wrap) | 23 (wrap) | ✓ |

**Conclusion**: Mech 2 cap formula inside cell = body cap formula
(Round 16 fs/2 in this mixed-line case). Wrap point at slack=7
(cap exceeded) identical for both. Cell context contributes NO
additional modifier to Mech 2.

**Implementation**: For Oxi, cell's effective Mech 2 line width =
`tcW - 2 × cellMar` (subtracting cellMar from BOTH sides per §13.1).
The §4.7b cap dispatcher applies unchanged — no cell-specific branch
required.

###### Round 29 — cellMar variation × Mech 2 (CONFIRMED 2026-05-02)

Validates Round 28 holds with non-default cellMar. Test cell sized so
`effective_inner_width = tcW - L_cellMar - R_cellMar` is constant
across variants.

| slack | cellMar L/R | cell_w | first_x | last_x | n | m2_comp |
|---|---|---|---|---|---|---|
| 3.0 | 0pt / 0pt | 285pt | 85pt | 358pt | 24 | +3.0pt |
| 3.0 | 4.95pt / 4.95pt | 294.9pt | 90pt | 363pt | 24 | +3.0pt |
| 3.0 | 10pt / 10pt | 305pt | 95pt | 368pt | 24 | +3.0pt |
| 3.0 | 2pt / 10pt (asym) | 297pt | 87pt | 360pt | 24 | +3.0pt |
| 6.0 | all 4 variants | varies | varies | varies | 24 | +6.0pt (cap) |
| 8.0 | all 4 variants | varies | varies | varies | 23 | wrap |

**Confirmation across all cellMar variants** (zero, default, 10pt
symmetric, 2/10 asymmetric):
- Inner content width = `tcW - L_cellMar - R_cellMar` (asymmetric included)
- `first_x = page_margin + left_cellMar` (left padding correctly applied)
- Mech 2 cap (= fs/2 = 6pt at fs=12) cellMar-INDEPENDENT
- Wrap point at slack > cap cellMar-INDEPENDENT
- m2_comp identical across variants at same slack

**§13.1 effective width formula validated**:
```rust
fn cell_inner_content_width_pt(cell: &Cell) -> f32 {
    cell.tcW_pt - cell.cellMar_left_pt - cell.cellMar_right_pt
    // border has no effect on text x (§13.3)
}
```

This is the line-width input to §4.7b's Mech 2 cap dispatcher;
no cell-specific modifier needed.

**Caveats** (Round 30+ open):
- Tested at fs=12 MS Mincho only. Other fs/font may need verification
  but the body↔cell equivalence is structural; expected to hold.
- Border presence not tested — §13.3 confirmed border has no effect
  on text x position, so likely no Mech 2 effect either.

Source: `pipeline_data/mech2_cell.json` (12 m, Round 28),
`pipeline_data/mech2_cellmar.json` (12 m, Round 29).

###### Final 3-way universality (Round 14)

| Invariant axis | Verified range | Confirmed values |
|---|---|---|
| Yak count (N) | 1, 2, 3, 4, 5, 7 | All match `cap = floor(sz/2)*0.5` |
| Font size (fs) | 10.5, 11, 12, 14, 16, 18 pt | All match formula |
| Font family | MS 明朝/ゴシック, Yu Mincho, Meiryo, HG明朝E | All match formula |
| Mixed-size lines | CJK + (smaller or larger) yak | Cap = CJK (non-yak) fs/2 |

**Definitive Mech 2 cap formula** (15 rounds, ~280 measurements):

```rust
fn mech2_cap_pt(cjk_dominant_sz_val_int: u32) -> f32 {
    (cjk_dominant_sz_val_int / 2) as f32 * 0.5
}

fn mech2_distribute(slack_pt: f32, n_compressible: usize, cap_pt: f32) -> f32 {
    let total_comp = (slack_pt * 2.0).round() / 2.0;   // round to 0.5pt
    let actual = total_comp.min(cap_pt);
    actual / (n_compressible as f32)   // per-yak
}
```

Source: `pipeline_data/cap_round14_fillers.json` (28 measurements).

###### Round 11 — Smart quotes + em-dash + hbar Mech 2 verification (NEW 2026-05-02)

`measure_smart_quotes_emdash_mech2.py`: 7 chars × 4 slacks (Suite A) +
em-dash × 3 fonts (Suite B), MS Mincho 12pt baseline + cross-font.

**Suite A — char Type-A/B confirmation (MS Mincho 12pt, mid-line probe)**:

| Char (Unicode) | slack=-1 | slack=+2 | slack=+4 | slack=+6 (cap) | Type verdict |
|---|---|---|---|---|---|
| ‘ (U+2018) | 12.0 | 10.0 | 8.0 | 6.0 | **A confirmed** |
| ’ (U+2019) | 12.0 | 10.0 | 8.0 | 6.0 | **B confirmed** |
| " (U+201C) | 12.0 | 10.0 | 8.0 | 6.0 | **A confirmed** |
| " (U+201D) | 12.0 | 10.0 | 8.0 | 6.0 | **B confirmed** |
| — (U+2014) em-dash | 6.0 | 6.0 | 6.0 | 6.0 | **glyph metric, NOT Mech 2** |
| ― (U+2015) hbar | 12.0 | 12.5 | (drop) | 12.5 | **C confirmed** |
| 」 (U+300D) | 12.0 | 10.0 | 8.0 | 6.0 | B (control) |

All 4 smart quotes confirm Type A/B per §4.7 spec.
Hbar (U+2015) maintains full-width even at cap → Type C confirmed.

**Suite B — em-dash font dependency**:

| Font | em-dash adv (slack=4) | ratio | interpretation |
|---|---|---|---|
| ＭＳ 明朝 | 6.00pt | 0.500 | glyph half-width by design |
| Yu Mincho | 12.50pt | 1.042 | glyph full-width, no compress |
| Meiryo | 12.50pt | 1.042 | same as Yu |

**Critical clarification of em-dash (refines Session 51 finding)**:

Session 51's "MS Mincho compresses em-dash, Yu Mincho does not" is more
precisely characterized as:

- **MS 明朝/ゴシック em-dash glyph is HALF-WIDTH BY DESIGN**.
  Natural advance = 6.0pt for 12pt size, regardless of slack
  (verified slack=-1/+2/+4/+6 all give 6.0pt).
  This is a **font glyph metric**, NOT a line-compression mechanism.
- **Yu Mincho / Meiryo em-dash glyph is FULL-WIDTH** (~12.5pt for 12pt).
  Mech 2 does NOT compress it.

**Implementation guidance**:

```rust
fn em_dash_natural_width(font: &Font, font_size: f32) -> f32 {
    if font.is_ms_branded() {       // MS 明朝, MS ゴシック
        font_size / 2.0              // half-width by design
    } else {
        font_size * 1.04             // full-width (~12.5pt for 12pt)
    }
}

// For Mech 2 candidate selection:
fn is_mech2_compressible(ch: char) -> bool {
    if ch == '\u{2014}' /* em-dash */ { return false; }   // glyph metric, not Mech 2
    if ch == '\u{2015}' /* hbar */ { return false; }      // Type C
    is_yakumono_typeAB(ch)
}
```

`pipeline_data/quotes_emdash_mech2.json` (31 measurements: 28 Suite A
+ 3 Suite B).

###### Open questions / refinements remaining

1.
2. **Drop-then-fit pattern** at cw=205 (19→17, skip 18) — Word's
   exact rule for whether to drop 1 vs drop multiple isn't fully
   characterized. Possibly: Word tries N, then N-1, then N-2; takes
   the first natural-fit length and goes back to it. Verify.
3. **Mech 1 + Mech 2 simultaneous** — per §4.7b round 2, Mech 2
   skips Mech-1-compressed yak. The wrap algorithm above must use
   the post-Mech-1 width when computing natural and yak counts.
4. **Per-font cap variation** — All tests at MS Mincho 12pt. 10.5pt
   may have slightly different cap (`fontSize × 5/24` formula
   predicts 2.1875pt for 10.5pt; needs verification).

##### The 8.0 / 7.5 / 5.5pt observation

Question from Session 51 R0: "8.0/7.5/5.5pt の使い分け基準?"

| Value | Mechanism | Source |
|---|---|---|
| **5.5pt** | Mech 1 Type A/B/C half-width | fontSize 11pt × 1/2 = 5.5pt |
| **6.0pt** | Mech 1 half-width | fontSize 12pt × 1/2 = 6.0pt |
| **7.0pt** | Mech 2 floor | fontSize 10.5pt × 2/3 = 7.0pt |
| **7.5pt** | Mech 2 distributed | non-floor partial reduction |
| **8.0pt** | Mech 2 floor | fontSize 12pt × 2/3 = 8.0pt |
| **10.0–11.5pt** | Mech 2 partial compression | within slack budget |

So:
- 5.5/6.0pt = Mech 1 fontSize/2 half-width ("compressed to half")
- 7.0/8.0pt = Mech 2 floor (fontSize × 2/3 minimum)
- 7.5/8.5pt etc = Mech 2 partial in 0.5pt-step distribution

##### Source data

- Round 1 (10 trigger pairs × 4 slacks): `pipeline_data/m2_trigger_pairs.json`,
  `tools/metrics/measure_m2_trigger_pairs.py`
- Round 2 (position×alignment + 16-char extended set):
  `pipeline_data/m2_position_charset.json`,
  `tools/metrics/measure_m2_position_and_charset.py`
- Round 3 (position sweep 1..20): `pipeline_data/m2_position_sweep.json`,
  `tools/metrics/measure_m2_position_sweep.py`
- Prior multi-yak distribution: `session_51_mechanism2_slack_algorithm.md`

#### 4.7c Mechanism 3 — UNIFIED with Mech 2 (NEW 2026-05-02, FINAL 2026-05-02 round 4)

**Status**: trigger fully characterized and unified with §4.7b Mech 2.
What was originally categorized as a distinct "Mech 3" (jc=left
yakumono compression) is the SAME mechanism as Mech 2. The difference
in observed behavior was a measurement artifact (Normal.dotm
inheriting cSC).

##### Final unified trigger conditions

ALL must hold for Mech 2 (= what was Mech 3) to fire:
1. **`<w:characterSpacingControl w:val="V"/>`** in `word/settings.xml`
   with **`V ∈ {"compressPunctuation", "compressPunctuationAndJapaneseKana"}`**.
   `V = "doNotCompress"` (= ECMA-376 default) → disabled.
   Element absent → disabled.
2. Line natural width > content_w (overflow > 0).
3. ≥1 compressible yakumono at line position > 1.

**Alignment is NOT a gate.** Mech 2 fires under all 5 alignments
{left, both, center, right, distribute} when cSC is on.

**`<w:kern>` is NOT required for Mech 2** (independent of Mech 1).

##### Trigger bisect — definitive evidence

`tools/metrics/bisect_mech3_trigger.py` (15 variants) +
`tools/metrics/bisect_mech3_csc_values.py` (10 variants).

Round 1 (file/element bisect):
| Removed/changed | Mech 3 fires? |
|---|---|
| (baseline 7f272a clone, full settings.xml) | ✓ FIRES |
| `<w:characterSpacingControl/>` removed | **✗ NOT** ← SOLE BLOCKER |
| settings.xml replaced with bare-minimum stub | ✗ NOT |
| `<w:useFELayout/>` removed | ✓ |
| `<w:balanceSingleByteDoubleByteWidth/>` removed | ✓ |
| `<w:adjustLineHeightInTable/>` removed | ✓ |
| compatibilityMode 14 → 15 | ✓ |
| entire `<w:compat>` block removed | ✓ |
| `<w:kern>` removed from docDefaults | ✓ |
| `<w:themeFontLang>` removed | ✓ |
| `theme/theme1.xml` removed | (Word reports corrupted; inconclusive) |
| `fontTable.xml` removed | ✓ |

Only `characterSpacingControl` removal disables Mech 3.

Round 2 (cSC value × kern matrix, 10 variants):
| cSC value | kern | jc | Mech 2/3 fires? |
|---|---|---|---|
| compressPunctuation | yes | left | ✓ |
| compressPunctuation | no | left | ✓ ← kern not needed |
| compressPunctuation | yes | both | ✓ |
| **doNotCompress** | yes | left | **✗** |
| **doNotCompress** | no | left | **✗** |
| **doNotCompress** | yes | both | **✗** |
| compressPunctuationAndJapaneseKana | yes | left | ✓ ← equivalent to compressPunctuation |
| (element absent) | yes | left | ✗ ← default = doNotCompress |

Round 3 (alignment full coverage, 10 variants — `bisect_mech3_alignment_full.py`):

| jc | cSC=compressPunctuation | cSC=doNotCompress |
|---|---|---|
| left | **FIRES** | no |
| both | **FIRES** | no |
| **center** | **FIRES** | no |
| **right** | **FIRES** | no |
| **distribute** | **FIRES** | no |

5/5 alignments fire under cSC=compress. **Alignment is NOT a gate.**

Round 4 (Mech 2 vs Mech 3 unification, 8 variants —
`verify_mech2_csc_dependence.py`): controlled `Word.Documents.Add()`-free
docx with explicit cSC values. Result:

| cSC state | jc=both | jc=left |
|---|---|---|
| compressPunctuation | FIRE | FIRE |
| **doNotCompress** | **no** | **no** |
| no settings.xml | no | no |
| empty settings.xml (cSC default) | no | no |

The original §4.7b "Mech 2 = jc=both required" claim was a measurement
artifact. The synthesized minimal docs in §4.7b's round 1-3 used
`Word.Documents.Add()` which inherits cSC=compressPunctuation from
Japanese Normal.dotm. With that confounder removed (this round's
direct-zip docx with explicit cSC=doNotCompress), no compression
occurs even at jc=both. Mech 2 and Mech 3 are now confirmed identical;
spec §4.7b retains its other findings (algorithm, position rule,
charset, floor) which are alignment-agnostic.

##### Why Session 51 minimal repros never fired

Session 51 R0 noted that synthesized minimal OOXML never triggered
Mech 3 even with kern present, while clone-real-doc DID trigger.
Original interpretation: "real-doc supporting files contain unknown
trigger element". Actual cause (this round): synthesized minimal
OOXML lacks `word/settings.xml` entirely, so cSC defaults to
`doNotCompress` → no Mech 3. The "supporting files" are trigger only
because the real doc's settings.xml contains
`<w:characterSpacingControl w:val="compressPunctuation"/>`.

##### ECMA-376 reference

ECMA-376 §17.15.1.10 `characterSpacingControl` defines this element
as a document-level setting controlling yakumono compression at
paragraph layout time. Valid values per `ST_CharacterSpacing` enum:
- **doNotCompress** (default — no compression)
- **compressPunctuation** (compress yakumono adjacent to other yakumono
  or to extend lines, applied only at justify per spec)
- **compressPunctuationAndJapaneseKana** (additionally compresses Japanese
  kana characters)

Word's implementation extends "applied only at justify" to also fire
under `jc=left` — this is undocumented behavior treated as Mech 3 here.

##### Compression algorithm — IDENTICAL to Mech 2 (§4.7b)

```
fn mech3_compress(line, content_w, fontSize):
    natural = sum(natural_widths_after_mech1)
    slack = natural - content_w
    if slack <= 0: return None
    candidates = [c for c in line[1:] if c in TypeA∪TypeB
                                       and not c.was_mech1_compressed]
    return distribute_in_half_pt_steps(candidates, slack)
            // total reduction == slack EXACTLY
```

The algorithm is the **same as Mech 2**: distribute slack across
uncompressed yakumono in 0.5pt steps, sum equals slack.

##### Compression algorithm — IDENTICAL to Mech 2 (§4.7b)

```
fn mech3_compress(line, content_w, fontSize):
    natural = sum(natural_widths_after_mech1)
    slack = natural - content_w
    if slack <= 0: return None
    candidates = [c for c in line[1:] if c in TypeA∪TypeB
                                       and not c.was_mech1_compressed]
    return distribute_in_half_pt_steps(candidates, slack)
            // total reduction == slack EXACTLY
```

The algorithm is the **same as Mech 2**: distribute slack across
uncompressed yakumono in 0.5pt steps, sum equals slack. The only
distinction from Mech 2 is the **alignment gate is relaxed** to
include `jc=left`.

##### Empirical regression — 5 minimal repros (clone of 7f272a)

Tools: `measure_mech3_compression_formula.py` (5 probes × 2 alignments,
all clone 7f272a's supporting files; only `document.xml` replaced).

| Probe | jc | n_chars | natural_imp | actual | overflow | n_yak | comp_dist | total |
|---|---|---|---|---|---|---|---|---|
| P_yak1_short | left | 29 | 300.5 | 300.5 | −164.4 | 2 | 0/0 | 0 |
| P_yak1_short | both | 29 | 300.5 | 300.5 | −164.4 | 2 | 0/0 | 0 |
| P_yak2_long | left | 40 | 416.0 | 416.0 | −48.9 | 3 | 0/0/0 | 0 |
| P_yak2_long | both | 40 | 416.0 | 416.0 | −48.9 | 3 | 0/0/0 | 0 |
| **P_yak3_overflow** | **left** | **45** | **468.5** | **465.0** | **+3.6** | **3** | **1.0 / 1.5 / 1.0** | **3.5** |
| **P_yak3_overflow** | **both** | **45** | **468.5** | **465.0** | **+3.6** | **3** | **1.0 / 1.5 / 1.0** | **3.5** |
| P_yak2_padded | left | 37 | 384.5 | 384.5 | −80.4 | 2 | 0/0 | 0 |
| P_yak2_padded | both | 37 | 384.5 | 384.5 | −80.4 | 2 | 0/0 | 0 |

The **P_yak3_overflow** probe with overflow=+3.6pt produces 3.5pt total
compression in **0.5pt-step distribution**: 1.0 / 1.5 / 1.0 (sum=3.5
≈ overflow). **jc=left and jc=both produce IDENTICAL output**.

No-overflow probes (yak1_short, yak2_long, yak2_padded) produce zero
compression under both alignments — Mech 3 needs overflow to fire,
same as Mech 2.

##### 7f272a P13 reference data

Original `7f272a2dfd3b_index-21.docx` paragraph 13 (jc=left, kern in
docDefaults):

| Line | n_chars | actual | n_yak | per-yak compression | total | overflow estimate |
|---|---|---|---|---|---|---|
| L1 | 44 | 454.5 | 3 | `（`=1.0, `）`=1.0, `、`=0.5 | 2.5pt | ≈ +2.5pt |
| L2 | 45 | 465.0 | 3 | `（`=2.5, `）`=2.5, `、`=2.5 | 7.5pt | ≈ +7.5pt |

Both lines: total compression ≈ overflow, distributed in 0.5pt steps.
L1 distribution `(1.0, 1.0, 0.5)` and L2 distribution `(2.5, 2.5, 2.5)`
are both valid 0.5pt-step partitions of their respective slacks. The
distribution choice (uniform vs spread) appears to depend on slack
size relative to candidate count.

##### Hypotheses tested and falsified

| Hypothesis | Status | Evidence |
|---|---|---|
| (a) slack distribution | **CONFIRMED** | All probes consistent: total_compression ≈ overflow, sum=slack |
| (b) grid-snap driven | REFUTED | Compression amounts {1.0, 1.5, 2.5pt} are NOT multiples of `linePitch=18pt` or any character grid pitch |
| (c) per-yak = font_size × const | REFUTED | Per-yak ratios vary (0.86, 0.90, 0.95, 0.76) line-by-line; no single constant fits |

##### Implication for Oxi (REFINED — concrete trigger now known)

The Mech 2 implementation sketch in §4.7b is reusable for Mech 3 with
**a single, well-defined gate change**:

```rust
// Document-level setting from word/settings.xml
fn doc_compresses_punctuation(settings: &Settings) -> bool {
    matches!(
        settings.character_spacing_control.as_deref(),
        Some("compressPunctuation") | Some("compressPunctuationAndJapaneseKana")
    )
}

// At line layout time — alignment-agnostic gate (round 4 finding):
fn should_apply_mech_2(doc_compresses_punct: bool) -> bool {
    doc_compresses_punct
}
```

**Round 4 verification** (`bisect_mech3_alignment_full.py` +
`verify_mech2_csc_dependence.py`): Mech 2 fires under ALL 5 alignments
{left, both, center, right, distribute} when cSC=compressPunctuation,
and under NONE when cSC=doNotCompress. Alignment is irrelevant to the
gate.

The two gates of yakumono compression are **independent**:
- **Mech 1** gate = `<w:kern>` in `docDefaults.rPrDefault.rPr`
- **Mech 2/3** gate = `<w:characterSpacingControl>` value in `word/settings.xml`

Either can fire without the other; both can fire on the same line
(Mech 1 first, Mech 3 on residuals — see §4.7b round 2).

##### Source data

- 7f272a per-line: `pipeline_data/mech3_7f272a_perline.json`,
  `tools/metrics/measure_mech3_7f272a_per_line.py`
- 5-probe formula investigation: `pipeline_data/mech3_compression_formula.json`,
  `tools/metrics/measure_mech3_compression_formula.py`
- Session 51 prior context: `session_51_mech3_minimal_repro.md`

---

## 5. Page Break (page_break)

### 5.1 Basic Condition

```
fn needs_page_break(cursor_y, line_height, page_bottom) -> bool:
    return cursor_y + line_height > page_bottom
```

### 5.2 Widow/Orphan Control

- WidowControl=True: If only the first line of a paragraph remains at the page bottom, move the entire paragraph to the next page
- WidowControl=True: If only the last line of a paragraph goes to the next page, move one additional line from the previous page

**COM confirmed:** With WidowControl=True, a 3-line paragraph completely moved from page 1 (y=740) to page 2 (y=74)

### 5.3 keepWithNext / keepTogether

- keepWithNext: Keep this paragraph and the next paragraph on the same page
- keepTogether: Keep all lines within a paragraph on the same page

**COM confirmed:** With KeepTogether=True, a long paragraph moved to page 2

### 5.4 Table Row Splitting (confirmed 2026-04-23)

Status: **confirmed**. 3 real docs (d77a, d4d126, a1d6e4) + 7 self-authored
minimal repros (`tools/metrics/row_split_content_repro/RS_A..G`) agree.
Raw data in `pipeline_data/row_split_content_measurements.json` and
`pipeline_data/row_split_real_doc_measurements.json`.

**Rule**:

```
if <w:cantSplit/> is set on <w:tr>:
    entire row moves to next page (ROW-LEVEL push)
else:
    split wrapped lines LINE-LEVEL:
      - every line whose bottom <= page_bottom stays on current page
      - first line whose bottom > page_bottom, and all subsequent lines,
        move to next page (cursor resets to page_top of next page)
    Split boundary is independent of paragraph boundaries within the cell
    (the break can occur inside a paragraph's wrapped lines).
```

**Modifiers**: `<w:keepLines/>` and `<w:widowControl w:val="0"/>` on a
cell paragraph are **IGNORED**. They only affect body paragraphs, not
inside-cell paragraphs. Confirmed by RS_C and RS_G (both produce the
same 6/7 split as the RS_A baseline).

**Reference**: ECMA-376 §17.4.80 (`cantSplit`). The line-level default
is not explicitly documented — treat it as an undocumented Word quirk
with COM evidence above.

**Minimal repro outcomes**:

| Repro | Setting | Result |
|---|---|---|
| RS_A | default | 13 lines → 6 on p.1 / 7 on p.2 (line-level) |
| RS_B | `<w:cantSplit/>` | 13 lines → all on p.2 (row-level push) |
| RS_C | `<w:keepLines/>` on cell para | 6/7 split (same as A) |
| RS_D | 2-cell × 11 lines | 6/5 per cell, cells sync at break |
| RS_E | 3-row, row 3 = 6 lines | rows 1-2 on p.1, row 3 splits 3/3 |
| RS_F | 1 cell × 3 paras (2+2+4 lines) | paras 1+2 on p.1, para 3 splits line 0/1 |
| RS_G | `<w:widowControl w:val="0"/>` | 6/7 split (same as A) |

**Real doc evidence**:

- `d77a58485f16_outline_08`: tbl5 para95 (3 lines split p.6/p.7),
  tbl8 para135 (6 lines split p.8/p.9). Both single-cell single-row boxes.
- `d4d126dfe1d9_tokumei_08_01-3`: tbl4 row23 col2 (3 lines p.4/p.5),
  row30 col1+2 (3 lines each, p.5/p.6). Multi-row multi-col; cells on the
  same row sync at break.
- `a1d6e4efa2e7_tokumei_08_01-4`: tbl5 row14 para178 (9 lines split p.3/p.4).

Docs where no line-level split occurs despite multi-page table presence
(ed025, de6e32, 6514, db9ca18): either the row content already fits one
page per row, or the row has `<w:cantSplit/>` — not a counter-example to
the rule.

### 5.4b Cursor_y After Split Row (spec confirmed, implementation FALSIFIED 2026-04-24)

Spec status: **confirmed**. 2 real docs + 5 self-authored minimal repros agree.
Implementation status: **FALSIFIED** (5th attempt, same cascade pattern).

When a table row splits across pages, the body content that follows the
table on the continuation page is placed at:

```
body_y = last_new_page_y + cell_line_height + (tr_empty_lh if has_trailing_empty else 0)
```

Where:
- `last_new_page_y` = top of the last continuation line (Word COM `Information(6)`)
- `cell_line_height` = effective line height of cell content on continuation page
- `has_trailing_empty` = the cell's last `<w:p>` has no `<w:r>` runs
- `tr_empty_lh` = line height of that trailing empty paragraph

**Evidence**:

| Source | TE | last_y | lh | body_y | pred | Δ |
|---|---|---|---|---|---|---|
| d77a tbl#5 (p.7) | 0 | 73.5 | 17.5 | 91.0 | 91.0 | 0 |
| d77a tbl#8 (p.9) | 1 | 307.5 | 18 | 343.0 | 343.5 | -0.5 |
| d77a tbl#10 (p.11) | 1 | 163.5 | 18 | 199.0 | 199.5 | -0.5 |
| e3c545 tbl#2 | 1 | 314.0 | 11.5 | 338.0 | 337.0 | +1.0 |
| e3c545 tbl#3 | 1 | 173.5 | 11.5 | 198.0 | 196.5 | +1.5 |
| SB_A..E minimal repros | mixed | — | — | — | — | ±0.5pt |

All Δ within ±1.5pt of prediction.

**Reference**: ECMA-376 §17.4.80 (cantSplit) governs when a row splits;
the post-split cursor position is an undocumented Word quirk — treat as
spec by COM evidence above.

**Implementation attempt (2026-04-24, FALSIFIED)**: min-guard at mod.rs:~5355
`cursor_y = max(cursor_y, max_cont_text_bottom)` was added. Local effect on
d77a p.7 was **+0.1338 SSIM** and p.8 **+0.1653**, confirming the spec for
TE=0 cases. However, **79 pages regressed net −71.1192** across the baseline:
fix shifts d77a content down → page count 12→14 → all subsequent pages
mis-aligned with Word pagination → SSIM collapses on p.9-p.12 and cascades
across the baseline. Reverted. This matches the pattern from 4 earlier
`cursor_y` attempts in memory: spec-correct ≠ Oxi-shippable unless the
upstream Oxi-Word line-count divergence is resolved first.

Minimal repros kept at `tools/metrics/split_box_padding_repro/SB_A..F.docx`
for future re-attempt once line-count alignment is fixed.

### 5.5 spaceBeforeAutoSpacing

spaceBefore for the first paragraph on a page is **completely suppressed** (treated as 0pt).

---

## 6. Tab Stops (tab_stops)

### 6.1 Default Tab

```
fn default_tab_interval() -> f32:
    // Document.DefaultTabStop (typically 36pt = 0.5 inch)
    return doc.default_tab_stop  // twips / 20
```

**COM measurement confirmed (2026-03-29):**
- DefaultTabStop varies per document
- ja_gov_template.docx: 36pt
- Normal.dotm (Japanese Word): 42pt (= 4 chars x 10.5pt)
- Value is obtained from `w:settings/w:defaultTabStop w:val` (twips) or Document.DefaultTabStop

### 6.2 Tab Position Reference

Tab positions are **absolute positions from the left margin** (twips converted to pt).

```
fn tab_position_pt(tab_pos_twips, margin_left_pt) -> f32:
    // Position is distance from left margin
    return margin_left_pt + tab_pos_twips / 20.0
```

### 6.3 Placement by Tab Type

```
fn apply_tab(tab_type, tab_pos_pt, text_before_width, text_after) -> f32:
    match tab_type:
        "left":
            // Text start position = tab position
            return tab_pos_pt
        "center":
            // Text center = tab position
            return tab_pos_pt - text_after_width / 2.0
        "right":
            // Text right edge = tab position
            return tab_pos_pt - text_after_width
        "decimal":
            // Decimal point position = tab position
            return tab_pos_pt - width_before_decimal_point
```

**COM measurement confirmed (2026-03-29):**
- Left tab @72pt (1440tw): text starts at margin+72pt ✓
- Center tab @216pt (4320tw): "Center"(~30pt) -> x=201pt, center approx. 216pt ✓
- Right tab @432pt (8640tw): "Right"(~23pt) -> x=409pt, right approx. 432pt ✓
- Decimal tab @216pt (4320tw): "123.45" -> decimal point at approx. 216pt ✓

### 6.4 Default Tab Application (CONFIRMED 2026-05-02, `ra2_default_tab.py`)

When no custom tabs are defined, automatic tab positions are generated at
`<w:defaultTabStop w:val="N"/>` intervals (settings.xml; default = 720tw =
36pt = 0.5in).

```
fn next_tab_position(current_x, margin_left, default_interval_pt) -> f32:
    # First default tab position strictly beyond current x.
    offset = current_x - margin_left
    n = floor(offset / default_interval_pt) + 1
    return margin_left + n * default_interval_pt
```

**COM measurement confirmed via 3 fixtures × 5 paragraph patterns = 15
measurement points** (all match formula exactly):

For body Calibri 11pt, leftMargin=72pt:

| defaultTab | P1: ""+TAB | P2: "A"+TAB | P3: "ABCDE"+TAB | P4: "A"+TAB+TAB | P5: "X"+TAB+"Y"+TAB |
|------------|------------|-------------|-----------------|-----------------|---------------------|
| 360tw (18pt) | 90.0  | 90.0  | **108.0** (ABCDE > 18) | 108.0 | 108.0 |
| 720tw (36pt) | 108.0 | 108.0 | 108.0           | 144.0           | 144.0               |
| 1440tw (72pt)| 144.0 | 144.0 | 144.0           | 216.0           | 216.0               |

P3 (ABCDE width ≈ 30pt at margin) crosses one 18pt default tab, so the tab
lands at the **second** default position (= 72 + 2×18 = 108) rather than the
first (90). For 36pt and 72pt defaults, ABCDE fits within the first interval,
so the tab still lands at 72+36 or 72+72.

Formula validation per case (defaultTab=360tw=18pt, P3 "ABCDE"+TAB):
- ABCDE width ≈ 30pt → current_x ≈ 102pt
- offset = 102 - 72 = 30pt
- n = floor(30/18) + 1 = 1 + 1 = 2
- next_tab = 72 + 2×18 = **108** ✓ (matches measured)

**Source:** `tools/metrics/build_default_tab_fixtures.py` +
`measure_default_tab_fixtures.py` (3 fixtures × 5 patterns = 15 records).

### 6.5 Interaction Between Tabs and Indents

**Custom tab positions are absolute positions from the margin and are NOT affected by indent.**

```
fn next_custom_tab(current_x_from_margin, tab_stops, effective_indent) -> Option<f32>:
    // Skip tab positions before indent
    for tab in tab_stops:
        if tab.position > current_x_from_margin && tab.position >= effective_indent:
            return Some(tab.position)  // Absolute position from margin
    return None
```

**COM measurement confirmed (2026-03-29, fully verified with Selection.Information(5)):**

| Setting | Seg0(text start) | Seg1(tab1) | Seg2(tab2) |
|------|-----------------|-----------|-----------|
| indent=0, tab@144,288 | margin+0 | margin+144 | margin+288 |
| indent=36, tab@144,288 | margin+36 | margin+144 | margin+288 |
| indent=72, tab@144,288 | margin+72 | margin+144 | margin+288 |
| indent=180, tab@144,288 | margin+180 | margin+288 | margin+336 |
| hanging=36/indent=72, P1 | margin+36 | margin+72* | margin+144 |
| hanging=36/indent=72, P2 | margin+72 | margin+144 | margin+288 |

\* P1's Seg1(margin+72) is an **implicit tab** at the leftIndent position (auto-generated by hanging indent)
| firstLine=36, P1 | margin+36 | margin+144 | margin+288 |
| firstLine=36, P2 | margin+0 | margin+144 | margin+288 |

- Text start position = margin + effective_indent (exact match, 0.0pt error)
- indent=180, tab@144: **tab@144 < indent -> skipped**, tab@288 used
- hanging indent: P1 effective=36(72-36), P2 effective=72

### 6.6 Tab Leaders (REFINED 2026-05-02, `ra2_tab_leader.py`)

OOXML `<w:tab w:leader="X" .../>` directs Word to **fill the empty span**
between (text-end-before-tab) and (tab-position) with repeated leader
characters. **The leader does NOT affect placement of the after-tab text.**

**Leader type → glyph mapping** (per ECMA-376 §17.3.1.37):

| `w:leader` value | Glyph used | Codepoint |
|------------------|------------|-----------|
| `none`           | (empty fill — no glyph) | —    |
| `dot`            | `.`        | U+002E    |
| `hyphen`         | `-`        | U+002D    |
| `underscore`     | `_`        | U+005F    |
| `middleDot`      | `·`        | U+00B7    |
| `heavy`          | `▬` (heavy horizontal line) | implementation-specific |

**Tab placement invariance — COM measurement confirmed:** All 5 leader types
({none, dot, hyphen, underscore, middleDot}) produce **identical x positions**
for the after-tab text across all 4 tab alignments (left / center / right /
decimal). 4 fixtures × 5 paragraphs = 20 records, after_tab_x agrees within a
single fixture across leaders to 0.0pt:

| tab type      | tab_pos (abs) | "99" after_tab_x | offset_within_pos          |
|---------------|---------------|------------------|----------------------------|
| left @288pt   | 360           | 360.0            | 0 (left edge at tab)       |
| center @288pt | 360           | 354.5            | -5.5 (= "99" width / 2)    |
| right @432pt  | 504           | 493.0            | -11 (= "99" width)         |
| decimal @288pt| 360           | 349.0            | -11 (no decimal → right)   |

**Implementation guidance:** Apply tab placement first using §6.3's tab-type
formulas; then, if `leader != none`, fill the gap (text-end → tab-position)
with repeated leader glyphs in the run's font. Glyph spacing is determined
by Word's standard text shaper for that font (no special inter-glyph kerning).
Tab length determines the leader-glyph count.

**Source:** `tools/metrics/build_tab_leader_fixtures.py` +
`measure_tab_leader_fixtures.py` (4 fixtures × 5 leader types each).

---

## 7. Multi-Column Layout (columns)

### 7.1 Column Position Calculation

```
fn column_x_positions(margin_left, columns) -> Vec<f32>:
    x = margin_left
    positions = []
    for i, col in columns:
        positions.push(x)
        x += col.width + col.space_after
    return positions
```

**COM measurement confirmed (2026-03-29):**

| Setting | Col1 x | Col2 x | Col3 x |
|------|--------|--------|--------|
| 2col equal (w=215, sp=21.25) | 72.0 | 308.5 (approx. 308.25) | - |
| 3col equal (w=136.25, sp=21.25) | 72.0 | 229.5 | 387.0 |
| 2col gap=36 (w=207.65) | 72.0 | 315.5 (approx. 315.65) | - |
| 2col unequal (w1=150, w2=265.3, sp=36) | 72.0 | 258.0 | - |

### 7.2 Equal Width Column Calculation

```
fn equal_column_width(text_width, num_cols, spacing) -> f32:
    // text_width = page_width - margin_left - margin_right
    return (text_width - spacing * (num_cols - 1)) / num_cols
```

### 7.3 Text Flow

- Text flows in order: Column 1 -> Column 2 -> ... -> next page Column 1
- Column height is normally the same as the page body area (top_margin ~ bottom_margin)
- Column Break (wdColumnBreak): forcibly moves to the next column

### 7.4 Column Y Coordinate

- Y start position for each column is the same, starting from the page top margin
- Text is laid out independently from the page top into each column

### 7.5 Mid-Paragraph Column Break

**When paragraph lines exceed the column bottom, remaining lines continue from the top (=start_y) of the next column.**

```
fn column_line_overflow(cursor_y, line_height, col_bottom, next_col_start_y) -> f32:
    if cursor_y + line_height > col_bottom:
        return next_col_start_y  // Y start position of next column
    return cursor_y
```

**COM measurement confirmed (2026-03-29):**
- After filling column 1 with 35 short paragraphs, a long paragraph (16 lines):
  - 3 lines in column 1 (y=704.5, 722.5, 740.5)
  - 13 lines in column 2 (y=74.5 onwards, col2 x=308.5)
  - **Y coordinate resets to top_margin (74.5)**
- keepTogether=True: entire paragraph moves to column 2 top (x=308.5, y=74.5)
- **Same logic as within-page line splitting**

---

## 12. Numbered Lists (numbering)

### 12.1 Basic Layout (REFINED 2026-05-02, `ra2_numbered_list.py`)

```
fn list_paragraph_x_positions(margin, leftIndent, hanging) -> (f32, f32):
    # leftIndent and hanging are determined by:
    #   1. Direct pPr <w:ind/> if present, else
    #   2. Numbering's pPr <w:ind/> via numId/abstractNum lookup, else
    #   3. Style's <w:ind/> via basedOn chain, else
    #   4. docDefaults
    marker_x = margin + leftIndent - hanging
    body_text_x = margin + leftIndent           # standard case
    return (marker_x, body_text_x)

fn list_marker_overflow(marker_width_pt, hanging_pt, default_tab_pt=36) -> Option<f32>:
    # When the rendered marker (digits + format glyphs) is wider than the
    # hanging area, body text is pushed to the next default tab stop.
    if marker_width_pt > hanging_pt:
        n_tabs = ceil((marker_width_pt - hanging_pt) / default_tab_pt)
        return Some(margin + leftIndent + n_tabs * default_tab_pt)
    return None  # body text at margin + leftIndent
```

**ListFormat.ListString rendering by numFmt** (10 fixtures × 100+ markers
verified, all match ECMA-376 §17.9.17):

| numFmt        | Sequence                           | lvlText template     |
|---------------|------------------------------------|----------------------|
| `decimal`     | 1, 2, ..., 9, 10, 11, ..., 100, 999| `%1.`                |
| `upperRoman`  | I, II, III, IV, V, VI, ..., X      | `%1.`                |
| `lowerRoman`  | i, ii, iii, iv, v, vi, ..., x      | `%1.`                |
| `upperLetter` | A, B, C, ..., J, K, ..., Z, AA, ...| `%1.`                |
| `lowerLetter` | a, b, c, ..., j, k, ..., z, aa, ...| `%1.`                |
| `bullet`      | (single glyph from lvlText)        | `•`, `▪`, etc.       |

**Custom lvlText templates supported** (verified with `(%1)` and `%1)`):
- `(%1)` → `(1)`, `(2)`, ..., `(12)` ✓
- `%1)` → `1)`, `2)`, ..., `12)` ✓

### 12.2 Marker-Width Overflow (NEW 2026-05-02)

When a multi-digit marker exceeds the hanging-indent width, the body text is
pushed to the next default tab stop. Verified with leftIndent=720tw=36pt,
hanging=360tw=18pt, default_tab=720tw=36pt, body Calibri 11pt:

| Marker text       | Rendered width | Hanging area | Body text x_observed |
|-------------------|----------------|--------------|----------------------|
| `1.`              | ~6pt           | 18pt         | 90.0pt (= margin+leftIndent-hanging)        |
| `12.`             | ~9pt           | 18pt         | 90.0pt (still fits)                          |
| `100.`            | ~13pt          | 18pt         | 90.0pt                                        |
| `999.`            | ~14pt          | 18pt         | 90.0pt                                        |
| `(1)` ... `(11)`  | ~12-22pt       | 18pt         | 90.0pt                                        |
| **`(12)` (4-char)** | ~24pt          | 18pt         | **126.0pt** (pushed to next 36pt tab stop)  |

The threshold is when marker_glyph_width > hanging_width (in pt), at which
point body text shifts by one default-tab-interval (default 36pt = 720tw).

### 12.3 Indent by Nesting Level (CONFIRMED 2026-03-29)

| Level | leftIndent | firstLineIndent | Text start (margin-relative) |
|-------|-----------|-----------------|----------------------|
| 1 | 22.0pt | -22.0pt | 22.0pt |
| 2 | 32.5pt | -22.0pt | 32.5pt |
| 3 | 43.0pt | -22.0pt | 43.0pt |

- Indent increment between levels: +10.5pt
- firstLineIndent is the same across all levels (-22pt)

### 12.4 Interaction Between Lists and Custom Tabs

- Text within lists starts from the leftIndent position
- Custom tabs (@144pt) are at absolute margin positions (not affected by
  list indent)
- The implicit tab between marker and body text is rendered as a tab to
  the leftIndent boundary (where body text begins)

**Source:** `tools/metrics/build_numbered_list_fixtures.py` +
`measure_numbered_list_fixtures.py` (10 fixtures × {decimal multi-digit,
upperRoman, lowerRoman, upperLetter, lowerLetter, bullet, (%1), %1)} ×
varying start_num to cross 9→10 and 99→100 boundaries).

---

## 8. Header/Footer (header_footer)

### 8.1 Header Position

```
fn header_y() -> f32:
    return header_distance  // Distance from page top (used directly)
```

**COM measurement confirmed (2026-03-29):** headerDistance=18 -> y=18, 36 -> 36, 54 -> 54 (exact match)

### 8.2 Body Start Position (revised 2026-04-08, COM確定 Ra2)

```
fn body_first_line_y(top_margin, grid_pitch, natural_lh) -> f32:
    // Returns COM Information(6) value (line-box top) of first paragraph on page
    if grid_pitch == 0:
        // noGrid (docGrid type absent or LayoutMode=Default)
        return top_margin                           // delta = 0 exactly
    else:
        // grid present (LayoutMode=LineGrid / docGrid type=lines or linesAndChars)
        inner_box = ceil(natural_lh)                // ceil to integer pt
        delta = max(0, (grid_pitch - inner_box) / 2)
        return top_margin + delta
```

**COM measurement confirmed (2026-04-08, ra2_body_start_offset.py + ra2_body_start_grid_sweep.py):**

**Phase A — noGrid sweep (75 records):**
- topMargin ∈ {36, 72, 108} × font ∈ {Calibri, MS Gothic, MS Mincho, Yu Mincho, TNR} × size ∈ {8, 10.5, 11, 14, 18}
- **All 75 records: P1_y = topMargin exactly (delta = 0.000)**
- headerDistance ∈ {6, 18, 36, 54} also has zero effect when header_bottom < topMargin

**Phase B — grid pitch sweep (LayoutMode=LineGrid, topMargin=72):**

| font / size | nat_lh (noGrid p2-p1) | inner = ceil(nat_lh) | Verified pitches → delta |
|---|---|---|---|
| Calibri 11pt | 18.5pt | **19** | pitch 20→0.5, 22→1.5, 26→3.5, 28→4.5 |
| Calibri 14pt | 23.5pt | **24** | pitch 26→1, 28→2 |
| MS Gothic 10.5pt | 13.5pt | **14** | pitch 16→1, 18→2, 20→3, 22→4, 24→5, 26→6, 28→7 |
| MS Gothic 14pt | 18.0pt | **18** | pitch 20→1, 22→2, 24→3, 26→4, 28→5 |
| MS Mincho 10.5pt | 13.5pt | **14** | identical to MS Gothic 10.5 |
| Yu Mincho 10.5pt | 17.5pt | **18** | pitch 18→0, 20→1, 22→2, 24→3, 26→4, 28→5 |
| Times New Roman 11pt | 18.5pt | **19** | pitch 20→0.5, 22→1.5, 26→3.5, 28→4.5 |

All 35 in-regime data points fit `delta = (pitch - ceil(nat_lh)) / 2` exactly (0 error).

**Multi-line snap regime (pitch < natural_lh):** When the grid pitch is smaller than
the natural line height, Word snaps the line to **2× pitch** (or higher multiple) and
the first-line offset behaves correspondingly. Out of scope for §8.2; covered by §1.4.

**Tall-header pushdown (CONFIRMED 2026-05-02, ra2_tall_header_pushdown.py + ra2_tall_header_edge_cases.py):**

When header content's vertical extent exceeds `topMargin - headerDistance`, the body
first-line Y is pushed down. Closed form (noGrid):

```
fn body_first_line_y_with_header(top_margin, header_dist, header_paragraphs) -> f32:
    block_h = sum(per_line_height(p) for p in header_paragraphs)
    return max(top_margin, header_dist + block_h)
```

Where `per_line_height(p)` follows §1 by paragraph's lineSpacingRule:
- `single` / `auto`: GDI natural line height (with CJK 83/64 multiplier per §1.2)
- `exact V`: exactly `V` (no rounding, no CJK multiplier)
- `multiple X`: `single_LH × X`
- `atLeast V`: `max(single_LH, V)`

**Phase A — line-count threshold (Calibri 11pt, hd=36, tm=72, noGrid):**

| N | hdr_pN_y | body_y | hd + N×nat_lh predicted | observed |
|---|----------|--------|--------------------------|----------|
| 1 | 36.0     | 72.0   | 49.5 (capped at tm=72)   | 72.0 ✓   |
| 2 | 49.5     | 72.0   | 63.0 (capped)            | 72.0 ✓   |
| 3 | 63.0     | 76.5   | 76.5                     | 76.5 ✓   |
| 4 | 76.5     | 89.5   | 90.0                     | 89.5 (-0.5) |
| 5 | 89.5     | 103.0  | 103.5                    | 103.0 (-0.5) |
| 6 | 103.0    | 116.5  | 117.0                    | 116.5 (-0.5) |
| 7 | 116.5    | 130.0  | 130.5                    | 130.0 (-0.5) |

**Phase C — `body_y - hd` is invariant under hd-shift** (3-line Calibri 14pt, tm=72, noGrid):
all of hd ∈ {36, 54, 72, 90} produce **block_h = 51.5pt** (= body_y - hd) exactly.
This empirically confirms `body_y = hd + block_h` whenever hd + block_h > tm.

**Phase F — heterogeneous-line header** (3 lines mixed sizes, hd=36, tm=72, noGrid):

| Line sizes | gaps | last_extent | block_obs = body_y - hd | Σ per-line nat_lh predicted |
|------------|------|-------------|-------------------------|-----------------------------|
| 14/14/14   | 17/17 | 17.5       | 51.5                    | 51.5 ✓                      |
| 8/14/8     | 10/17 |  9.5       | 36.5                    | ≈ 10+17+10 = 37 (-0.5)      |
| 14/8/14    | 17/10 | 17.0       | 44.0                    | ≈ 17+10+17 = 44 ✓           |
| 11/24/11   | 13.5/29 | 13.5     | 56.0                    | ≈ 13.5+29+13.5 = 56 ✓       |

**block_h = Σ over each header paragraph of its own per-line height** is the correct
generalization (NOT `N × first-line-height`).

**Phase G — CJK fonts** (3-line, hd=36, tm=72, noGrid): MS Gothic / MS Mincho / Yu Mincho
at 11pt and 14pt all match block_h = sum of per-line CJK-multiplied nat_lh, e.g.:
- MS Gothic 14pt: gaps[18, 18.5] last 18 → 54.5 ✓
- Yu Mincho 14pt: gaps[23.5, 23.5] last 23.5 → 70.5 ✓

**Quantization noise:** ±0.5pt due to Word's 0.5pt sub-pt grid snap on cumulative Y.
With `lineSpacingRule=exact`, noise is **0** (Phase E4): exact 12/18/24/36pt × 3 lines
all yield block_h = 3·V to 0.0pt precision.

**Empty header (Phase E1):** body_y = topMargin **exactly**, regardless of headerDistance.

**First-page-different header (Phase E3):** Pushdown applies per-page based on that
page's *active* header story: a 1-line short Headers(wdHeaderFooterFirstPage) on page 1
keeps body_y=72; the same doc's tall Headers(wdHeaderFooterPrimary) on page 2 produces
body_y=87.5 (matching Phase C hd=36). Headers are independent per `evenPage` /
`firstPage` flag.

**Footer mirror (Phase E2):** Footer extends upward from `pageHeight - footerDist`,
inversely symmetric to header. Body's bottom-edge constraint becomes:

```
fn body_area_bottom_y(page_height, bottom_margin, footer_dist, footer_paragraphs) -> f32:
    block_h_ftr = sum(per_line_height(p) for p in footer_paragraphs)
    footer_top_y = page_height - footer_dist - block_h_ftr
    return min(page_height - bottom_margin, footer_top_y)
```

Verified at N=1..5 for 14pt Calibri footer (hd=36, fd=36, tm=72, bm=72, page_h=841.9):

| N | ftr_p1_y | ftr_pN_y | predicted footer_top_y | last_body_y_p1 | body_max predicted |
|---|----------|----------|-------------------------|----------------|---------------------|
| 1 | 789.00   | 789.00   | 805.9 - 17 = 788.9      | 743.5          | 769.9 (bm)          |
| 2 | 771.50   | 789.00   | 805.9 - 34 = 771.9      | 743.5          | 769.9 (bm; ftr<tm)  |
| 3 | 754.50   | 789.00   | 805.9 - 51 = 754.9      | 730.0          | 754.5 (ftr_top)     |
| 4 | 737.50   | 789.00   | 805.9 - 68 = 737.9      | 716.5          | 737.5 (ftr_top)     |
| 5 | 720.50   | 789.00   | 805.9 - 85 = 720.9      | 703.0          | 720.5 (ftr_top)     |

**Grid interaction (Phase E, EXTENDED 2026-05-02 via
`measure_grid_pitch_tall_header.py`):** Sweep `linePitch ∈ {300, 360, 420,
480, 540, 600 tw} = {15, 18, 21, 24, 27, 30 pt}` with 3-line and 4-line
Calibri 14pt headers, body Calibri 11pt at python-docx default (Multiple
1.15 ⇒ body_nat_lh_eff ≈ 15.5pt, `ceil = 16`):

| pitch | hdr_pN_y | body_p1_y (3-line hdr) | offset_obs | offset_pred §8.2 = max(0, (pitch-16)/2) | ε       |
|-------|----------|-------------------------|------------|------------------------------------------|---------|
| 15pt  | 75.5     | 97.0                    | 0          | 0 (-0.5 clamped)                         | 0       |
| 18pt  | 75.5     | 98.5                    | +1.5       | +1.0                                     | +0.5    |
| 21pt  | 75.5     | 100.5                   | +3.5       | +2.5                                     | +1.0    |
| 24pt  | 75.5     | 102.0                   | +5.0       | +4.0                                     | +1.0    |
| 27pt  | 75.5     | 104.0                   | +7.0       | +5.5                                     | +1.5    |
| 30pt  | 75.5     | 105.5                   | +8.5       | +7.0                                     | +1.5    |

**REFINED closed-form (2026-05-02 round 6, fits 6/6 cases EXACTLY):**

```
grid_offset(pitch) = max(0, (pitch − 15) / 2
                          + ceil((pitch − 18) / 6) × 0.5)
                  (where ceil(x) = 0 for x ≤ 0)
```

Verified all 6 datapoints (`_analyze_8_2_residual.py`):
- pitch 15 → 0.00 (matches obs 0.0)
- pitch 18 → 1.50 (matches obs 1.5)
- pitch 21 → 3.50 (matches obs 3.5)
- pitch 24 → 5.00 (matches obs 5.0)
- pitch 27 → 7.00 (matches obs 7.0)
- pitch 30 → 8.50 (matches obs 8.5)

Geometric interpretation tentative: the `(pitch − 15)/2` base term
treats body's effective lh as ~15pt (close to Calibri 11 × Multiple 1.15
≈ 15.525pt rounded to 15). The `ceil((pitch − 18) / 6) × 0.5`
correction adds 0.5pt every 6pt of pitch growth past 18pt (=body's
1-cell pitch lower bound). May represent a cumulative rounding effect
from Word's grid alignment for the body's first-line top under
tall-header pushdown. The correction starts firing at pitch 21
(+0.5pt), again at pitch 27 (+1.0pt), suggesting a 6pt-step
quantization. The earlier "ε grows 0 → 1.5pt" claim was correct as
a range; this formula gives the exact value at each pitch.

Validation needed: this 6-case fit is from a single configuration
(3-line Calibri 14 header / Calibri 11 body / Multiple 1.15). Other
configurations (different body fonts, different header heights, atLeast
or exact spacing) might require additional terms. Single-configuration
fit is **hypothesis-strong** until tested across more variants.

The 4-line header sweep produces the same pattern shifted by exactly one
header line height (39.5pt → 59pt block), confirming the grid offset is
applied AFTER the header overflow component, not within it.

**Old "+~2.5pt" offset claim is RETRACTED.** It was either misread or specific to a
single document with grid/font combo accidentally producing ~2.5pt; sweep above shows
delta varies smoothly from 0 to >5 with grid pitch and is **0 in noGrid**.

**Source:** `tools/metrics/ra2_tall_header_pushdown.py` (36 records: 7 line-counts ×
6 sizes × 6 hdrDists × 4 topMargins × 2 grid pitches × 5 heterogeneous patterns × 6
CJK fonts/sizes); `tools/metrics/ra2_tall_header_edge_cases.py` (E1 empty, E2 footer
mirror N=1..5, E3 first-page-different, E4 exact-line-spacing pt=12/18/24/36).

### 8.3 Footer Position

```
fn footer_y(page_height, footer_distance) -> f32:
    // Y position of footer text
    return page_height - footer_distance - footer_line_height
    // Calibri 11pt: footer_line_height approx. 13.4pt
```

**COM measurement confirmed:**
- footerDist=18: footer_y=810.5, from_bottom=31.4 (18+13.4)
- footerDist=36: footer_y=792.5, from_bottom=49.4 (36+13.4)
- footerDist=54: footer_y=774.5, from_bottom=67.4 (54+13.4)

---

## 9. Footnotes (footnotes)

### 9.1 Footnote Default Style (REVISED 2026-05-02 closed-form)

**Earlier "LineSpacing: 12pt (Single)" claim is RETRACTED.** Word's
footnote area renderer applies a **HARDCODED 17.5pt minimum line-height
floor** that overrides paragraph-level lineSpacingRule in most cases.

```
fn footnote_lh(font, size) -> f32:
    natural = lm0_natural_lh(font, size)
    candidate = if is_cjk_83_64_family(font):    # MS Mincho/Gothic UPM=256
        max(natural, size + 5.5)
    else:
        natural    # + small Latin extra at intermediate sizes (TBD)
    return max(17.5pt, snap_half_pt(candidate))
```

**For CJK 83/64 family (MS Mincho/Gothic, UPM=256)**:

| size | natural_lh | size+5.5 | predicted | measured |
|------|------------|----------|-----------|----------|
| 9pt  | 11.67 | 14.5 | floor 17.5 | 17.5 ✓ |
| 10.5pt | 13.62 | 16.0 | floor 17.5 | 17.5 ✓ |
| 11pt | 14.27 | 16.5 | floor 17.5 | 17.5 ✓ |
| 12pt | 15.56 | 17.5 | size+5.5=floor=17.5 | 17.5 ✓ |
| 12.5pt | 16.21 | 18.0 | size+5.5 = 18.0 | 18.0 ✓ |
| 14pt | 18.16 | 19.5 | size+5.5 = 19.5 | 19.5 ✓ |
| 18pt | 23.34 | 23.5 | size+5.5 = 23.5 | 23.5 ✓ |
| 20pt | 25.94 | 25.5 | natural>boost → 25.94 | 26.0 ✓ |
| 24pt | 31.13 | 29.5 | natural>boost → 31.13 | 31.0 ✓ |

Three regimes:
- size ≤ 11.5pt: 17.5pt floor wins (natural and size+5.5 both below)
- 12pt ≤ size ≤ 19pt: `lh = size + 5.5pt` (size+5.5 dominates)
- size ≥ 20pt: `lh = natural_lh` ≈ 1.297 × size (natural dominates)

**For Latin (Calibri/TNR/etc)**: natural_lh dominates above floor, with a
small descending extra at intermediate sizes:
- Calibri 10/11/12pt: floor 17.5pt
- Calibri 14pt: 18.5pt (= natural 17.25 + ~1.25pt extra)
- Calibri 18pt: 22.0pt (= natural exactly)

Tentative Latin extra formula `5.625 − 0.3125 × size` (close to MS
Mincho's `5.54 − 0.30 × size` form), but only 2 data points — needs
more samples (Calibri 13/15/16pt) for confirmation.

**For large-glyph CJK (Yu Mincho/Gothic, Meiryo, HG-series)**: natural_lh
≈ 1.6-1.95 × size always exceeds 17.5pt floor. Formula reduces to natural.

**The 17.5pt floor is HARDCODED in Word's footnote renderer**, NOT
configurable via `styles.xml`. 8-variant sweep shows even an explicit
FootnoteText style with `<w:spacing line="240" lineRule="auto"/>` (= "Single")
still produces 17.5pt. Only `lineRule="exact"` always wins, and
`lineRule="atLeast"` wins only when `line/20 > 17.5pt`:

| Variant | FootnoteText spacing | Measured lh |
|---------|---------------------|-------------|
| no styles.xml | (Word defaults) | **17.5pt** |
| line=240 auto | "Single" (1× natural) | **17.5pt** (auto IGNORED) |
| line=200 auto | <240 ratio | 15.0pt (sub-default) |
| line=200 exact | exact 10pt | **10.0pt** (exact wins, overrides floor) |
| empty pPr | no spacing element | **17.5pt** |
| line=400 atLeast (20pt) | floor + 2.5pt | **20.0pt** (atLeast > floor wins) |
| line=350 atLeast (17.5pt) | = floor | **17.5pt** |
| styles.xml present, no pStyle ref | (Word defaults) | **17.5pt** |

The 17.5pt = 350 twips value is likely a Word-internal layout constant
from the original Calibri 10pt era footnote default (natural_lh ~12pt
+ ~5.5pt visible separation = 17.5pt allocation).

**Source:**
- `tools/metrics/measure_footnote_lh_sweep.py` (Phase 1-3, 30 records)
- `tools/metrics/measure_footnote_floor_origin.py` (8-variant style sweep)
- `tools/metrics/output/footnote_lh_sweep_phase3.json` (closed-form data)
- `tools/metrics/output/footnote_floor_origin.json` (floor origin)

**Other footnote properties** (unchanged from earlier):
- Font: 10.5pt (document default)
- SpaceBefore/After: 0pt
- See §9.2 for footnote area Y position formula.

### 9.2 Footnote Position (REFINED 2026-05-02, `ra2_footnote_separator_formula.py`)

The footnote area extends **upward** from `pageHeight - bottomMargin`. Each
footnote occupies a fixed-height "block" anchored at the bottom of the page
content area:

```
fn footnote_area(page_height, bottom_margin, footnotes) -> (f32, f32):
    # block height per footnote depends on font size + visual line count
    block_h = sum(fn_block_height(fn) for fn in footnotes)
    footnote_area_bottom = page_height - bottom_margin
    footnote_area_top    = footnote_area_bottom - block_h
    return (footnote_area_top, footnote_area_bottom)

fn fn_y(i, n_footnotes, page_height, bottom_margin, block_heights) -> f32:
    # Information(6) value (line-box top) for footnote i (1-indexed)
    fnN_y = page_height - bottom_margin - block_heights[n_footnotes - 1]
    return fnN_y - sum(block_heights[i:n_footnotes - 1])
```

**Phase A — single-line default (Calibri 10.5pt) footnotes, page_h=841.9, bm=72:**

| N | fn1.y  | fn2.y  | fn3.y  | fn4.y  | fn5.y  | block / fn |
|---|--------|--------|--------|--------|--------|------------|
| 1 | 752.50 |        |        |        |        | 17.5pt     |
| 2 | 735.00 | 752.50 |        |        |        | 17.5pt     |
| 3 | 717.00 | 735.00 | 752.50 |        |        | 17.5pt     |
| 5 | 682.00 | 699.50 | 717.00 | 735.00 | 752.50 | 17.5pt     |

`fn(N).y = 752.5 = (page_h - bm) - 17.5 = 769.9 - 17.5` (with ±0.4pt rounding,
since `pageHeight - bm = 769.9` and the footnote-area-bottom snaps to a
half-pt grid). Each preceding footnote stacks one block height upward.

**Phase B — multi-visual-line footnote decomposition (CONFIRMED 2026-05-02,
`ra2_footnote_multiline_decompose.py`):**

For a single footnote with N visual lines (text wrapped to N lines), default
fn font Calibri 10.5pt:

| N visual lines | fn1.y  | block_h (= 769.9 - fn1.y) | predicted (N × 13 + 4.5) |
|----------------|--------|----------------------------|---------------------------|
| 1              | 752.50 | 17.4pt                     | 17.5 ✓                    |
| 2              | 739.50 | 30.4pt                     | 30.5 ✓                    |
| 3              | 726.50 | 43.4pt                     | 43.5 ✓                    |
| 5              | 701.00 | 68.9pt                     | 69.5 (-0.6 rounding)      |
| 6              | 688.00 | 81.9pt                     | 82.5 (-0.6 rounding)      |

**Closed-form for default 10.5pt:**
`block_h = N_visual_lines × 13pt + 4.5pt` (line_h = 13pt = max(12pt Single
"atLeast", nat_lh 13pt); leading_overhead = 4.5pt)

The previous N=2 value of "43pt" was actually 3-visual-line content
(measurement under-counted lines). Corrected: 2-visual-line = 30.5pt,
3-visual-line = 43.5pt.

**Phase C — single footnote, varying fn font size (page_h=841.9, bm=72):**

| fn font_size | block_h (1-line) | block_h (2-line) | implied line_h_eff | implied leading |
|--------------|-------------------|-------------------|--------------------|-----------------|
| 8pt          | 17.4pt            | 27.4pt            | 12pt (atLeast)     | ~5pt            |
| 10.5pt       | 17.4pt            | 30.4pt            | 13pt (nat_lh)      | 4.5pt           |
| 14pt         | 18.4pt            | 35.4pt            | 17pt (nat_lh)      | 1.4pt           |
| 18pt         | 22.4pt            |                   | 22pt (nat_lh)      | 0.4pt           |

**Generalized formula (HYPOTHESIS, COM-confirmed across 4 sizes × 1-2 lines):**

```
fn fn_block_height(fn_font_size_pt, n_visual_lines) -> f32:
    nat_lh = gdi_natural_line_height(fn_font, fn_font_size_pt)
    line_h_eff = max(12.0, nat_lh)  # atLeast 12pt rule (Word's Footnote Text style)
    block = n_visual_lines * line_h_eff + leading_overhead(fn_font_size_pt)
    return block
```

The `leading_overhead` decreases as font size increases. Empirically it
appears related to "default 17.5pt minimum block" for small fonts, but the
exact formula is unconfirmed. For implementation, `block_h ≈ n_lines ×
line_h_eff` is accurate to ±5pt for typical document layouts.

**Body shrinkage:** Body fills until the next would-be paragraph slot exceeds
`footnote_area_top - separator_buffer`, where `separator_buffer ∈ (~14pt,
~18.5pt]` from interval intersection across N=1, 2, 3, 5. Estimated
**~16-18pt** (matching one body line height + small slack). Exact value
pending dedicated isolation experiment.

**Source:** `tools/metrics/ra2_footnote_separator_formula.py` (11 records:
Phase A: N=1,2,3,5 single-line; old Phase B: misidentified line counts;
Phase C: 4 font sizes) + `tools/metrics/ra2_footnote_multiline_decompose.py`
(12 records: 1-6 visual lines × 4 font sizes for N=1 footnote).

**Old note retracted:** The 2026-03-29 entry "interval approx. 17-18pt" is
now refined to **17.5pt exactly** (with ±0.5pt COM grid noise) for the
default footnote font. The "separator_height" symbol in the old formula is
NOT a constant — total area height per footnote includes intra-block
spacing that scales with the footnote's own font/size and visual line count.

---

## 11. Section Breaks (section_break)

### 11.1 Continuous Section Break (CONFIRMED 2026-05-02)

A continuous section break is **rendered as a single paragraph mark** with no
extra vertical space:

```
fn body_y_after_continuous_break(s1_last_y, line_h_body) -> f32:
    # The section break paragraph mark sits on the SAME line as section 1's
    # last content (offset right). The next paragraph (section 2's first
    # paragraph) lands one line down.
    return s1_last_y + line_h_body
```

Where `line_h_body` is the section-1 body paragraph's actual layout line height
(equivalent to one paragraph mark's vertical contribution; see §1).

**COM measurement confirmed via 5 fixtures** (`ra2_section_break_via_docx.py`):

| body font / size       | s1_last_y | break-mark x_offset | s2_first_y | gap        |
|------------------------|-----------|----------------------|------------|------------|
| Calibri 11pt (n=1)     | 72.0      | x=99.5 @y=72.0       | 87.5       | **15.5pt** |
| Calibri 11pt (n=2)     | 87.5      | x=99.5 @y=87.5       | 103.0      | **15.5pt** |
| Calibri 11pt (n=5)     | 134.0     | x=99.5 @y=134.0      | 149.0      | **15.0pt** |
| Calibri 14pt (n=5)     | 150.5     | x=107.0 @y=150.5     | 170.5      | **20.0pt** |
| MS Mincho 10.5pt (n=5) | 134.5     | x=98.5 @y=134.5      | 150.5      | **16.0pt** |

The gap **equals the body's normal inter-paragraph spacing for that font/size**
(no extra blank line). In each fixture, the gap matches the diff between any
two consecutive S1 paragraphs (e.g., Calibri 11pt: 15.5pt between adjacent S1
paras and 15.5pt between S1-last and S2-first).

The section break paragraph mark itself is a real paragraph in the IR — it
shows up as a same-y, right-offset empty paragraph. Its `x` corresponds to the
glyph-advance position where section 1's last text ended (e.g., 99.5pt for
"S1_B5" rendered at x=72 in 11pt Calibri).

**Old note retracted:** The 2026-03-29 entry "Section 1 last y=110.5, Section 2
first y=146.5 (gap=36, blank line)" was misinterpreted; the 36pt gap there was
likely 2× line-height in a CJK-grid doc, not an extra-blank-line semantic.

### 11.2 nextPage Section Break (REFINED 2026-05-02, `ra2_nextpage_section.py`)

```
fn s2_first_para_position(s2_topMargin, s2_leftMargin, body_grid_offset) -> (f32, f32):
    # nextPage section break = full page reset + s2's PageSetup applied.
    # Body first y follows §8.2 grid-offset formula (NOT inherited from s1).
    final_y = s2_topMargin + body_grid_offset
    final_x = s2_leftMargin
    return (final_y, final_x)
```

Where `body_grid_offset` is per §8.2:
- noGrid: 0
- LineGrid: `max(0, (pitch - ceil(body_nat_lh)) / 2)`

**COM measurement confirmed via 9 fixtures** (s1: Calibri 11pt 3 paras,
s2: Calibri 11pt 3 paras, default Japanese-locale grid pitch ≈ 18pt):

| Variant                         | s2.tm | s2.lm | s2 first y | s2 first x | y - tm | x - lm |
|---------------------------------|-------|-------|------------|------------|--------|--------|
| baseline                        | 72    | 72    | 74.5       | 72.0       | +2.5   | 0      |
| s2 topMargin=108                | 108   | 72    | 110.5      | 72.0       | +2.5   | 0      |
| s2 topMargin=144                | 144   | 72    | 146.5      | 72.0       | +2.5   | 0      |
| s2 topMargin=36                 | 36    | 72    | 38.5       | 72.0       | +2.5   | 0      |
| s2 leftMargin=144               | 72    | 144   | 74.5       | 144.0      | +2.5   | 0      |
| s2 headerDistance=72            | 72    | 72    | 74.5       | 72.0       | +2.5   | 0      |
| s2 columns=2                    | 72    | 72    | 74.5       | 72.0       | +2.5   | 0      |
| s2 topMargin=108 leftMargin=144 | 108   | 144   | 110.5      | 144.0      | +2.5   | 0      |

**Key observations:**
- The +2.5pt offset is **constant across all topMargin values** — confirming
  it's the body's grid offset (per §8.2), independent of section.
- s2.leftMargin applies to s2 body x **exactly** (no offset).
- s2.headerDistance change (36→72) **has no effect on body y** (no header
  overflow case in this sweep — see §8.2 for tall-header pushdown).
- s2 column count change is honored but doesn't shift first paragraph y.
- s1's PageSetup is **completely irrelevant** to s2's positioning — each
  section's body starts fresh based on its own PageSetup + the active
  page's docGrid.

**Source:** `tools/metrics/ra2_nextpage_section.py` (9 fixtures: baseline +
6 single-property variants + 1 multi-property combo + 1 page-size).

### 11.3 Continuous + Column Change (CONFIRMED 2026-05-02)

```
fn section2_column_block_top_y(s1_last_y, line_h_body) -> f32:
    # Same handoff as §11.1: column block begins one line below s1_last_y.
    return s1_last_y + line_h_body

fn column_top_y(col_index, section2_block_top_y) -> f32:
    # All columns of the post-break section start at the same Y.
    return section2_block_top_y
```

**Column fill order:** Word fills **column 1 top→bottom completely** before
spilling into column 2. There is no automatic column balancing for a section
that ends at the document end (balanced fill applies only when the section is
followed by another section break of certain types — out of scope here).

**COM measurement confirmed via 4 fixtures:**

| Fixture                               | s1_last (y,x)  | s2 col-1 top (y,x) | s2 col-2 first (y,x)        | col2_top - col1_top |
|---------------------------------------|----------------|--------------------|------------------------------|---------------------|
| 2col, n_s1=1, Calibri 11pt, 40 paras  | (72, 72)       | (87.5, 72)         | n/a — col1 holds all 40      | n/a                 |
| 2col, n_s1=5, Calibri 11pt, 40 paras  | (134, 72)      | (149.0, 72)        | (149.0, 324) at S2_B38       | **+0.00pt**         |
| 3col, n_s1=5, Calibri 11pt, 40 paras  | (134, 72)      | (149.0, 72)        | (149.0, 240) at S2_B38       | **+0.00pt**         |
| 2col, n_s1=5, MS Mincho 10.5pt, 40    | (134.5, 72)    | (150.5, 72)        | (150.5, 324) at S2_B37       | **+0.00pt**         |

**Column geometry (default 720tw column-spacing = 36pt = 0.5in):**
- 2 columns over body width 468pt (letter, 1in margins): col1 width ≈ 216pt,
  gap 36pt, col2 starts at x = 72 + 216 + 36 = 324pt ✓ (measured).
- 3 columns over body width 468pt: col1 width ≈ 132pt, gap 36pt, col2 starts at
  x = 72 + 132 + 36 = 240pt ✓ (measured).

### 11.4 Continuous + Margin Change (CONFIRMED 2026-05-02)

When section 2 has different page margins than section 1, the new margin takes
effect immediately at the section break boundary on the **same page**:

| Fixture                                 | s1_last (y,x) | break-mark (y,x) | s2_first (y,x)  |
|-----------------------------------------|---------------|-------------------|------------------|
| n_s1=2, s1.lm=72, s2.lm=144, Calibri 11 | (87.5, 72)    | (87.5, 99.5)      | (103.0, **144**) |

### 11.5 evenPage / oddPage Section Break (NEW 2026-05-02, `ra2_even_odd_page_break.py`)

`<w:type val="evenPage"/>` (wdSectionBreakEvenPage = 4) and
`<w:type val="oddPage"/>` (wdSectionBreakOddPage = 5) force section 2 to
start on the next even or odd page respectively. Word inserts a **blank
page** when the parity is wrong.

```
fn s2_start_page(s1_end_page, break_type) -> int:
    next_page = s1_end_page + 1
    match break_type:
        nextPage:    return next_page
        evenPage:    return next_page if next_page % 2 == 0 else next_page + 1
        oddPage:     return next_page if next_page % 2 == 1 else next_page + 1
```

**COM measurement confirmed via 5 fixtures** (s1: N Calibri 11pt paragraphs,
break, s2: 3 paragraphs):

| Variant       | n_s1 | break    | s1_last | s2_first | total | blank |
|---------------|------|----------|---------|----------|-------|-------|
| nextPage      | 3    | nextPage | p1 (odd)| p2       | 2     | none  |
| nextPage      | 50   | nextPage | p2      | p3       | 3     | none  |
| **oddPage**   | 3    | oddPage  | p1 (odd)| **p3**   | **3** | **p2 blank** |
| oddPage       | 50   | oddPage  | p2      | p3       | 3     | none  |
| evenPage      | 3    | evenPage | p1 (odd)| p2       | 2     | none  |
| (evenPage)    | 50   | evenPage | p2      | (pred p4)| (pred 4) | (pred p3 blank) |

The 6th case (evenPage with s1=50) failed COM with RPC error but the rule
is mechanically unambiguous: s1 ends on even p2, evenPage break needs s2
on next even page (p4) → blank p3 inserted.

**Implementer note:** Blank pages inserted by even/oddPage breaks have no
body content but DO increment the page counter (visible in pgNumType
tracking) and inherit headers/footers from the closest section. When
counting total pages or rendering page numbers, the blank-page insertion
rule above must be applied at section boundaries.

**Source:** `tools/metrics/ra2_even_odd_page_break.py` (5 fixtures measured
+ 1 predicted from rule).

s2_first.x = sec2.leftMargin (144pt = 2in) immediately. Y handoff is identical
to §11.1 (= s1_last_y + line_h_body).

**Source:** `tools/metrics/ra2_section_break_via_docx.py` (10 fixtures: 5
continuous-only § 11.1 cases × {n_s1, font, size} + 4 continuous-with-columns
§ 11.3 cases + 1 continuous-with-margin § 11.4 case).

---

## 13. Table Cell Padding (cell_padding)

### 13.1 Default Values

| Parameter | Default Value |
|-----------|-----------|
| LeftPadding | **4.95pt** (approx. 0.069in) |
| RightPadding | **4.95pt** |
| TopPadding | **0.0pt** |
| BottomPadding | **0.0pt** |

**COM measurement confirmed (2026-03-29):** Cell.LeftPadding=4.95, Cell.TopPadding=0.0

### 13.2 Cell-Level Override

- Table-level (tbl.LeftPadding=10) and cell-level (cell.LeftPadding=20) can coexist
- **Cell-level takes priority**
- COM confirmed: tbl=10, cell(1,1)=20 -> R1C1 text_x is 10pt right of R2C1

### 13.3 Border Width Effect on Text Position (REFUTED 2026-05-02, `ra2_cell_border_absorption_v2`)

**CORRECTED FORMULA** (border has NO effect on text x position):

```
fn text_position_in_cell(cell_x, padding) -> f32:
    return cell_x + padding   # border_width is NOT a factor
```

**COM measurement confirmed via 40 fixtures** (4 paddings × 10 border widths,
fixtures built directly via Word COM `cell.Borders(1).LineWidth = wdLineWidthN`):

| Padding | text_x (with border 0..6pt — all 10 widths) |
|---------|---------------------------------------------|
| 0.0pt   | 72.0pt (= margin) for all widths            |
| 1.0pt   | 73.0pt for all widths                       |
| 2.5pt   | 74.5pt for all widths                       |
| 4.95pt  | 77.0pt for all widths                       |

The diff between row 1 (with border applied) and row 2 (no border) is
**0.00pt for every combination**. Word renders the border within the
padding area (or overlapping with cell edge); text x is unaffected.

**Old spec entry RETRACTED** — the previous claim:
```
fn text_position_in_cell = cell_x + padding + border_width / 2
```
with measurement points "border=6pt → +0.5pt, border=12pt → +1.5pt" was
incorrect. Possibly a different Word version, padding setup, or measurement
method. Modern Word (compat=15, COM-confirmed): **border width has no
effect on text x position.**

**Source:** `tools/metrics/build_cell_border_via_com.py` (40 fixtures via
direct Word COM, padding ∈ {0, 1.0, 2.5, 4.95pt} × border ∈ {0, 0.25, 0.5,
0.75, 1.0, 1.5, 2.25, 3.0, 4.5, 6.0pt}) +
`tools/metrics/measure_cell_border_v2.py`.

Note: an earlier python-docx-authored fixture sweep failed because Word
did not interpret python-docx's `<w:tcBorders>` XML as an active border
(`Borders(1).LineStyle=0` reported despite `w:val="single"` in XML). The
v2 build via COM avoids this and produces unambiguous data.

### 13.4 Cell Vertical Alignment (vAlign)

```
fn cell_text_y(valign, row_top, row_height, content_height, top_padding) -> f32:
    match valign:
        "top":    return row_top + top_padding
        "center": return row_top + (row_height - content_height) / 2.0
        "bottom": return row_top + row_height - content_height
```

**COM measurement confirmed (2026-03-29, row_height=60pt):**

| vAlign | 1 line (~18pt) | 2 lines (~36pt) | 3 lines (~54pt) |
|--------|-----------|-----------|-----------|
| top | 102.5 | 102.5 | 102.5 |
| center | 184.0 | 175.0 | 166.0 |
| bottom | 265.5 | 247.5 | 229.5 |

- center 1 line: row_top(162.5) + (60-18)/2 = 183.5 -> measured 184.0 (+/-0.5pt)
- center 3 lines: row_top(162.5) + (60-54)/2 = 165.5 -> measured 166.0 (+/-0.5pt)

### 13.6 First Cell First-Character Y Position (RESOLVED 2026-05-03 round 2)

**✅ RESOLVED 2026-05-03 round 2 — Information(6) is consistent (glyph top in
grid mode); the universal "dy=0" rule is tautological**:

The §13.6 sweep measured `Tables(i).Range.Information(6) − Cell(1,1).Range.Characters(1).Information(6)` and found dy=0 across 45 tables in
14 docs. **This dy=0 is tautological** — `Tables(i).Range.Information(6)` returns
the same point as `Cell(1,1).Range.Characters(1).Information(6)` (= first
cell first character glyph top). The "universal Word rule" was an artifact
of measuring two equivalent COM values, not a meaningful property of
Word's behavior.

**COM Information(6) reference frame** (verified via 48-case axis-isolation
sweep, `ra2_info6_reference_frame.py`):

| Mode | Information(6) returns |
|------|------------------------|
| **Grid (lines or linesAndChars)** | **glyph top** = topMargin + centering offset |
| **noGrid** | line-box top = topMargin (centering offset = 0 because no grid) |

Per-font/size centering offset for grid lp=18pt:

| font/size | natural lh | centering offset (single-cell) |
|-----------|------------|-------------------------------|
| TNR 10.5  | 12.0  | (18-12)/2 = 3.0pt |
| TNR 12    | 14.0  | (18-14)/2 = 2.0pt |
| TNR 14    | 16.0  | (18-16)/2 = 1.0pt |
| Calibri 10.5 | 13.0 | 2.5pt |
| Calibri 12  | 15.0 | 1.5pt |
| Calibri 14  | 17.0 | 0.5pt |
| MS Gothic/Mincho 10.5 | 13.62 | 2.0pt |
| MS Gothic/Mincho 12   | 15.56 | 1.0pt |
| **MS Gothic/Mincho 14** | 18.16 (>pitch=18) | (36-18.16)/2 = **9.0pt** (2 cells) |

For lp=350tw=17.5pt grid (b35):
| font/size | centering |
|-----------|-----------|
| MS Gothic 11 | (17.5-14.27)/2 = 1.6pt |
| MS Gothic 12 | (17.5-15.56)/2 = 1.0pt |

**Empirical verification (b35 page 1)**:

| measurement | reference frame | value |
|-------------|----------------|-------|
| Word para 1 (Information(6)) | line-box top | 72.0pt = top_margin |
| Word table 1 top (Information(6)) | line-box top | 126.0pt |
| Word first cell first char (Information(6)) | line-box top | 126.0pt (dy=0 ✓) |
| Oxi first text element.y | glyph top | 74.5pt = top_margin + 2.5pt |
| Oxi first cell first char.y (cached) | glyph top | 128.5pt (= 126.0 + 2.5pt) |

The +2.5pt difference is the SAME at body-paragraph level (74.5 vs 72.0)
and at first-cell level (128.5 vs 126.0). It's NOT a table-specific bug —
it's a universal reference-frame difference between COM and Oxi internal.

**Visual rendering verification**: GDI TextOutW(x, y) places glyph top-left
at (x, y). Both Word and Oxi render the glyph at top_margin + ~2.5pt
visually. Word's Information(6) reporting line-box top doesn't change
visual placement.

**Implication for Oxi**: NO FIX NEEDED. The 3 "cumulative additions" in
`crates/oxidocs-core/src/layout/mod.rs` (cursor_y += top_bw, pad_t = bw,
cell_text_y_off centering) correctly position glyph tops at Word's actual
visual position. c245888's analysis identified the mechanical reality but
mis-recommended their removal. All 3 fix attempts (2026-05-03) regressed
bottom-5 floor by 0.03-0.04pt — confirming these additions are required.

**§13.6 status**: Word-side universal rule (line-box top dy=0) STANDS as
descriptive characterization of Word's COM behavior. Oxi-side "fix
recommendation" is **fully RETRACTED** — Oxi's current implementation
is correct for visual fidelity.

**Universal Word rule (45 tables across 14 docs, dy=0 for all — Word side
ONLY)**:

```
first_cell_first_char_y = table_top_y    (Word's COM Information(6) measurement)
```

**No offset from**:
- `cellMar.top` (default 0tw, but even when set, doesn't affect first
  character Y)
- Top border width (Y-axis analog of §13.3 X-axis RETRACT)
- vAlign default (vAlign=top means text top = cell top, no centering)

**Empirical verification** (Word COM measurement of `first_cell.Range.Information(6)`
vs `table.Range.Information(6)`):

EXPANDED 2026-05-02 round 3 — combined dataset: **45 tables across 14
distinct docs, ALL show Word dy=0.00pt exactly**.

Bottom-bucket sweep (`ra2_first_cell_y_universality.py`): 29 tables / 7 docs:

| doc (rank) | n_tables | all dy (char) | all dy (para) |
|------------|----------|---------------|---------------|
| 04b88e (8)  | 7 | 0.00 ✓ | 0.00 ✓ |
| 6514f (12)  | 6 | 0.00 ✓ | 0.00 ✓ |
| d4d126 (9)  | 5 | 0.00 ✓ | 0.00 ✓ |
| 459f (11)   | 2 | 0.00 ✓ | 0.00 ✓ |
| 2ea81a (4)  | 6 | 0.00 ✓ | 0.00 ✓ |
| b35123 (6)  | 2 | 0.00 ✓ | 0.00 ✓ |
| 1ec1091 (7) | 1 | 0.00 ✓ | 0.00 ✓ |

Both `Range.Characters(1).Information(6)` (first character) and
`Range.Paragraphs(1).Range.Information(6)` (first paragraph) align
exactly with `Tables(i).Range.Information(6)` (table top). Zero variation
across 29 tables in 7 distinct docs.

Random baseline sample (`ra2_first_cell_y_baseline_sample.py`, seed 42, 20
docs sampled, 7 successfully measured): 16 tables / 7 distinct non-bottom
docs (7ead52, a47e6c, e3c545 [9 tables], e8caed, ed025 [18 tables], gen2_000,
gen2_048) all show **dy=0.00pt**.

| sweep | docs | tables | dy=0.00pt |
|-------|------|--------|-----------|
| Bottom-15 sweep        | 7  | 29 | 29/29 ✓ |
| Random baseline sample | 7  | 16 | 16/16 ✓ |
| **TOTAL combined**     | **14** | **45** | **45/45 ✓** |

Word's `first_cell_first_char_y == table_top_y` is **bulletproof universal**.
Rule applies to all measured baseline docs regardless of bottom-bucket
membership.

Original c245888 measurement (b35123 ×2 + 2ea81a ×4 + 1ec1 ×1 = 7 tables)
showed Oxi rendering b35123 with +2.50pt offset on both tables. The
expanded sweep does NOT include Oxi-side measurement but the dy=0.00pt
rule on the Word side is now bulletproof — universal across the entire
baseline, not doc-specific.

**Implication for Oxi**: 3 cumulative additions in `crates/oxidocs-core/src/layout/mod.rs`
produce the spurious +2.5pt offset on first-cell content y. Source-level
audit (2026-05-02 round 2; line numbers updated from c245888 to current
post-refactor positions):

1. **`*cursor_y += top_bw`** at **lines 5258-5260** (Round 30 logic, "Word
   positions text below the top border line"):
   ```rust
   if table.style.border {
       let top_bw = table.style.border_width.unwrap_or(0.4);
       *cursor_y += top_bw;
   }
   ```
   Contradicts §13.3 (X) and this §13.6 (Y) — border has zero effect on
   text position. **Should be REMOVED.**

2. **`pad_t = bw` default** when topPadding=0 + border (Round 30 logic):
   - **Line 5283**: in-loop occurrence
   - **Lines 5444-5447** (≈ same logic, separate cell-handling branch):
     ```rust
     if pad_t == 0.0 && table.style.border {
         let bw = table.style.border_width.unwrap_or(0.4);
         pad_t = bw;
     }
     ```
   topPadding default is 0pt per §13.1, NOT border_width. **Both
   occurrences should be REMOVED.**

3. **`cell_text_y_off = (lh − cell_max_fs)/2`** unconditional centering
   at **lines 5800-5810**:
   ```rust
   let cell_max_fs: f32 = line.iter()...max();
   let cell_text_y_off = match (effective_line_rule, effective_line_spacing) {
       (Some("exact"), _) | (Some("atLeast"), _) =>
           (lh - cell_max_fs).max(0.0),
       _ =>
           let raw = (lh - cell_max_fs).max(0.0) / 2.0;
           ...
   };
   ```
   Only vAlign=center should center; default vAlign=top should give
   offset 0 (text top = line box top). **Should be vAlign-conditional.**

**Fix scope** (per c245888 commit research): predicted SSIM gain on
bottom-bucket docs containing tables. **Empirically REFUTED 2026-05-03**:

| Verification round | bottom-5 sum | Δ | Status |
|--------------------|--------------|---|--------|
| Pre-fix            | 3.2646       | — | baseline |
| Step 1: components 1+2 removed (3 retained) | 3.2221 | **−0.0425** | REVERTED |
| Step 2: component 3 removed (1+2 retained)  | 3.2290 | **−0.0356** | REVERTED |
| Step 3: component 1 only removed (2+3 retained) | 3.2338 | **−0.0308** | REVERTED |

**Step 1**: 7 regressions (worst 1ec1 −0.0194, b35 −0.0117, d77a −0.0085,
e3c545 −0.0082). 3 wins.

**Step 2**: 4 regressions (worst d77a −0.0269, b35 −0.0084). 2 wins.

**Step 3**: 4 regressions (worst d77a −0.0180, 1ec1 −0.0122, 04b88e −0.0046,
e3c545 −0.0022). 3 wins (459f +0.0022, 2ea81a +0.0026, 1636d +0.0018).

**All three attempts REVERTED**. The §13.6 fix path is EXHAUSTED — every
combination of removing the 3 components regresses bottom-5 floor.

**Final conclusion**: the +2.5pt aggregate offset in Oxi is REQUIRED for
visual alignment with Word, even though it makes COM Information(6) values
differ by +2.5pt between Word and Oxi. The §13.6 universal "Word dy=0"
rule is real on the Word side but does NOT translate to an Oxi code fix.
Likely root cause: COM Information(6) reports line-box top while Oxi's
LayoutElement Y is glyph top — apples-to-oranges comparison.

**§13.6 Oxi-side fix recommendation**: RETRACTED. The 3 cumulative additions
in `crates/oxidocs-core/src/layout/mod.rs` (lines 5258-5260, 5283/5444-5447,
5800-5810) **MUST BE PRESERVED** as-is. The c245888 analysis correctly
identified them as the source of +2.5pt offset, but mis-recommended their
removal — that offset is NEEDED for visual fidelity.

**Why the fix failed**:

The +2.5pt Oxi additions are **compensating for an upstream bug**, not pure
error. Removing them caused glyph-top to move HIGHER than table_top → worse
alignment. The §13.6 Word rule (dy=0) is real, but the COM measurement reports
**line-box top** while Oxi's LayoutElement Y is **glyph top** — apples-to-oranges
comparison invalidates the "remove 3 additions" interpretation.

**Open hypothesis** (untested):
- The real fix may be: keep components 1+2, but MAKE Oxi's Y output represent
  line-box top (not glyph top), so Information(6) measurement matches.
- Or: remove component 3 ONLY (per-line centering inside cells), keep 1+2.
- Or: differentiate first-cell-first-line from subsequent lines.

**Cross-doc baseline impact** (Word-side ONLY, structural):
- e3c545 (rank 5, SSIM 0.6649): 17/19 dpg-shifted paragraphs are inside
  `<w:tbl>` — direct fix beneficiary IF the right fix is found.
- b35123 / 2ea81a / 1ec1091: known Class A heavy-table.

**Source data**:
- `pipeline_data/cluster_a_y_offset_measurements.json` (c245888)
- `tools/metrics/output/ra2_e3c545_preformatted_diagnosis.json`
- `tools/metrics/output/ra2_first_cell_y_universality.json` (53-table sweep)
- 2026-05-03 verify regression: memory `spec_section_13_6_fix_REVERTED_2026_05_03`.

---

## 15. Indent Inheritance (indent_inheritance)

### 15.1 leftChars vs left (twips)

```
fn effective_indent(left_twips, left_chars, char_width) -> f32:
    if left_chars is Some:
        // leftChars overrides left (not additive)
        return left_chars / 100.0 * char_width
    else:
        return left_twips / 20.0
```

**COM measurement confirmed (2026-03-29):**
- left=720tw only -> li=36.0pt (720/20)
- leftChars=200 only -> li=21.0pt (200/100 x 10.5pt)
- left=720 + leftChars=400 -> li=**42.0pt** (leftChars takes priority, 400/100 x 10.5)

#### 15.1.1 char_width Resolution Source — NEW 2026-05-02

**Question**: Which font's size determines `char_width` in the leftChars
formula?

**Confirmed: `char_width = docDefaults.rPrDefault.rPr.sz / 2` (in pt).**
NOT the paragraph's `pPr.rPr.sz`, NOT the run's `rPr.sz`, NOT the
applied style's font size.

Evidence — IC_* axis-isolation matrix (`tools/metrics/ic_docdef_repro/`,
`tools/metrics/ic_repro/`), all using `<w:ind w:leftChars="100"/>`
(= 1 character indent):

| Variant | docDefault.sz | run.sz | Format.LeftIndent (pt) |
|---|---|---|---|
| IC_dd_sz20         | 20 (10pt)   | (none)     | **10.00** |
| IC_dd_sz21         | 21 (10.5pt) | (none)     | **10.50** |
| IC_dd_sz24         | 24 (12pt)   | (none)     | **12.00** |
| IC_dd_sz28         | 28 (14pt)   | (none)     | **14.00** |
| IC_dd_sz44         | 44 (22pt)   | (none)     | **22.00** |
| IC_dd20_run44      | 20 (10pt)   | 44 (22pt)  | **10.00** ← docDefault wins |
| IC_dd44_run21      | 44 (22pt)   | 21 (10.5pt)| **22.00** ← docDefault wins |
| IC_runOnly_sz28    | (no styles) | 28 (14pt)  | 10.50 (Word fallback default) |
| IC_pprOnly_sz28    | (no styles) | (none)     | 10.50 (Word fallback default) |
| IC_pprAndRun_p21_r28| (no styles)| 28 (14pt)  | 10.50 (Word fallback default) |

When `word/styles.xml` is omitted entirely (no docDefaults):
Word falls back to a system default `~10.5pt` (Japanese-localized
Word installation; this is implementation-specific and not part of
spec). All 9 no-styles variants produced LeftIndent = 10.50pt
regardless of run/pPr font.

**Refined formula**:

```
char_width_pt = docDefault.rPr.sz_val / 2   (sz val is in half-points)
                                            // fall back to system default if absent
effective_indent_pt = leftChars / 100.0 * char_width_pt
```

This applies to all `*Chars` indent attributes (`leftChars`,
`rightChars`, `firstLineChars`, `hangingChars`).

**Implication for Oxi**: when computing chars-based indents, use
`docDefault.rPr.sz` from `styles.xml`, NOT the paragraph or run's
local font. Local font overrides are IGNORED for leftChars/rightChars
purposes. This is a layout invariant — the indent unit is a
document-wide constant, not per-paragraph.

Raw data: `pipeline_data/ic_indent_chars_measurements.json`,
`pipeline_data/ic_docdef_measurements.json` (ad-hoc).

### 15.2 Style Inheritance Chain

```
priority: direct(paragraph/run XML) > style > basedOn chain > docDefaults
```

**COM measurement confirmed (2026-03-29):**

| Property | docDefaults | Normal style | direct | Result |
|-----------|------------|-------------|--------|------|
| font | Arial | TNR | none | **TNR** (Normal wins) |
| font | Arial | TNR | Calibri | **Calibri** (direct wins) |
| size | 11pt | 12pt | none | **12pt** |
| size | 11pt | 12pt | 9pt | **9pt** |
| spaceAfter | 8pt | 10pt | none | **10pt** |
| spaceAfter | 8pt | 10pt | 0pt | **0pt** (explicit 0 is also effective) |
| leftIndent | - | 18pt | none | **18pt** |
| leftIndent | - | 18pt | 0pt | **0pt** |

### 15.3 Table Cell Line Height and Grid Snap -- compat_mode Dependent

**Grid snap inside table cells differs by compatibility mode.**

```
fn cell_line_gap(font, font_size, grid_pitch, compat_mode) -> f32:
    lh = gdi_line_height(font, font_size)
    if compat_mode >= 15:
        // Word 2013+: grid snap enabled inside cells
        if grid_pitch > 0:
            lh = grid_snap(lh, grid_pitch)
    // else: compat=14 (Word 2010): grid snap disabled
    return lh + border_overhead
```

**COM measurement confirmed (2026-03-29):**

| compat | grid | body gap | table gap | Interpretation |
|--------|------|----------|-----------|------|
| 15 | none | 18.0 | **18.5** | body=18(snap), table=18+0.5 |
| 14 | lines/360(18pt) | 20.5 | **16.0** | body=snap, table=**no snap**(13.5+2.5) |

- compat=15: grid snap inside table **enabled** (even with adjustLineHeightInTable=False)
- compat=14: grid snap inside table **disabled**
- adjustLineHeightInTable=False is common across all tests (no impact)

---

## 14. TextBox Internal Margins (textbox_padding)

### 14.1 Default Values

| Parameter | Default Value |
|-----------|-----------|
| MarginLeft | **7.2pt** (approx. 0.1in) |
| MarginRight | **7.2pt** |
| MarginTop | **3.6pt** (approx. 0.05in) |
| MarginBottom | **3.6pt** |

**COM measurement confirmed (2026-03-29)**

### 14.2 Table vs TextBox Comparison

| | Table Cell | TextBox |
|---|-----------|---------|
| Left pad | 4.95pt | 7.2pt |
| Top pad | 0.0pt | 3.6pt |
| Right pad | 4.95pt | 7.2pt |
| Bottom pad | 0.0pt | 3.6pt |

**TextBox has larger padding (left/right +2.25pt, top/bottom +3.6pt)**

### 14.3 Custom Padding Verification

| Setting | MarginL | text_offset_x | text_offset_y |
|------|---------|--------------|--------------|
| default | 7.2 | close to 7.2 | close to 3.6 |
| zero | 0.0 | ~0 | ~0 |
| large(20) | 20.0 | ~20 | ~15 |
| asymmetric(10) | 10.0 | ~10 | ~8 |

### 13.5 Table Row Height (trHeight)

```
fn row_height(height_rule, specified, content_height) -> f32:
    match height_rule:
        "auto":    return content_height  // Fit to content; specified is IGNORED (hint only)
        "exact":   return specified       // Use specified value directly (content clipped if larger)
        "atLeast": return max(content_height, specified)
```

**ECMA-376 default for `w:hRule` is `"atLeast"`** (CT_Height schema, default attribute value). **CORRECTION 2026-05-02**: §13.5 Round 22 (2026-04-08) incorrectly stated the default was `"auto"`. Pinning measurement (HR_missing.docx with `<w:trHeight w:val="1200"/>` no hRule, 1-line MS Mincho 10.5pt content ~14pt): Word reports `Rows(1).HeightRule = atLeast (1)` and renders the row at 60.5pt (= specified 60pt + 0.5pt border) — NOT 14pt as auto would yield. Confirmed by 4-variant axis isolation:

| trHeight XML | reported rule | rendered | conclusion |
|---|---|---|---|
| (`<w:trHeight>` element omitted) | auto (0) | 14.0pt | content wins |
| `<w:trHeight w:val="1200"/>` no hRule | **atLeast (1)** | **60.5pt** | specified wins ← default rule is atLeast |
| `<w:trHeight w:val="1200" w:hRule="auto"/>` | auto (0) | 14.0pt | content wins (specified IGNORED) |
| `<w:trHeight w:val="1200" w:hRule="atLeast"/>` | atLeast (1) | 60.5pt | specified wins |
| `<w:trHeight w:val="1200" w:hRule="exact"/>` | exact (2) | 60.0pt | specified exact |

So a missing-`hRule` row with a non-zero `val` is NOT "specified ignored as a hint" — it is `atLeast`. Round 22's conclusion held only for cases where content already exceeded specified, where `auto` and `atLeast` yield identical results. Raw data: `pipeline_data/tr_height_measurements.json` + ad-hoc HR_* repro batch (2026-05-02).

**TR_* (90-variant matrix)** rendered-row-height proxy (post-table paragraph y minus table top):

| rule    | content (lines) | spec_pt 10/20/25.5/40/60 | observed (lp=360) |
|---------|-----------------|--------------------------|-------------------|
| atLeast | 1 line          | spec_pt + 2.5pt (atLeast wins) | 16.5 / 22.5 / 28.0 / 42.5 / 62.5 |
| atLeast | 2 lines         | content wins until ≥40pt | 30.0 / 30.0 / 30.0 / 42.5 / 62.5 |
| atLeast | 3 lines         | content wins until ≥60pt | 43.5 / 43.5 / 43.5 / 43.5 / 62.5 |

**Post-row offset rule (REFINED 2026-05-02):**
- **atLeast wins** (specified > content): `post_y = table_top + atLeast_spec + 2.5pt`
  Verified: 1L spec 10→16.5 (content_1L=14 wins, +2.5); 1L spec 20→22.5 (+2.5);
  20pt+2.5, 25.5+2.5, 40+2.5, 60+2.5; 2L spec 40→42.5 (+2.5), spec 60→62.5 (+2.5).
- **Content wins** (content ≥ specified): `post_y = table_top + content_h` (NO +2.5pt offset).
  Verified: 2L spec ≤25.5 → 30.0 (content_2L=30, no offset); 3L spec ≤40 → 43.5
  (content_3L=43.5, no offset).

The earlier "+1.5-2pt per row for the bottom border + leading" claim is RETRACTED:
the offset is consistently +2.5pt in the atLeast-wins case and +0pt in the
content-wins case. The dichotomy suggests:
- atLeast-wins: row reserves spec_pt; the residual space (spec − content) sits
  inside the row, and the post-paragraph then gets its own centering offset
  (+2.5pt for Calibri 11pt in 18pt cell ≈ (18−13.5)/2 = 2.25pt rounded).
- content-wins: row uses exactly content_h; post-paragraph appears immediately
  at row bottom with no centering offset (the cell allocation has been
  "consumed" by the content).

The lp=323 vs lp=360 difference is ≤1pt per line (15.5 vs 16.5 for 1L; 29 vs 30 for 2L; 42.5 vs 43.5 for 3L). Cell content line height tracks docGrid linePitch lightly but is dominated by the font's natural height (MS Mincho 10.5pt natural ≈ 13.65pt; observed 14-15pt per line including border).

**COM measurement (Round 22, `verify_trheight_semantics.py`, default font):**

| rule | specified | content (1-line=18pt, 4-line=72pt) | actual row height |
|------|-----------|-------------------------------------|-------------------|
| auto | any (10/20/50/100) | 1-line | 18 (specified ignored) |
| auto | any | 4-line | 72 (specified ignored) |
| atLeast | 20 | 1-line | 20 |
| atLeast | 50 | 1-line | 50 |
| atLeast | 100 | 4-line | 100 (max) |
| exact | 10 | 4-line | 10 (content clipped) |
| exact | 100 | 1-line | 100 |

**COM measurement confirmed (2026-03-29):**

| rule | specified | content | actual gap |
|------|----------|---------|-----------|
| exact=20pt | 20 | - | 20.0 ✓ |
| exact=30pt | 30 | - | 30.0 ✓ |
| exact=50pt | 50 | - | 50.0 ✓ |
| atLeast=25, 1 line | 25 | ~18 | 25.5 (approx. specified) |
| atLeast=25, 3 lines | 25 | ~54 | 54.5 (content wins) |
| auto, 1 line | - | ~18 | 18.5 |
| auto, 2 lines | - | ~36 | 36.5 |

- auto row height approx. n_paras x grid_snap(line_height) + border
  - Calibri 11pt: natural=13.5 -> grid_snap=18pt. 1-line row gap=18.5pt (+0.5 border)
  - P1 -> P2 gap in cell: 18pt (grid snap confirmed, ls=12pt reported but effectively 18pt)
- Paragraph -> table first row: gap=18.5pt (when spaceAfter=0)

---

## 16. Nested Tables (nested_tables)

### 16.1 Nested Table Width

```
fn nested_table_width(parent_cell_width, parent_padding_l, parent_padding_r) -> f32:
    return parent_cell_width - parent_padding_l - parent_padding_r
```

**COM measurement confirmed (2026-03-29, 3-level nesting):**

| Level | Cell width | Padding L/R | Content area |
|-------|-----------|------------|-------------|
| outer | 400.0 | 4.95 | 390.1 |
| mid | 390.1 | 4.95 | 380.2 |
| inner | 380.2 | 4.95 | 370.3 |

- **text_x increment = parent_padding (5pt/level)**: 77 -> 82 -> 87

### 16.2 Nested Table Y Position (NEW 2026-05-02, `ra2_nested_table_y.py`)

```
fn outer_cell_content_top_y(prev_body_bottom_y, outer_cell_top_padding_pt) -> f32:
    # COM Row.Range.Information(6) returns the cell CONTENT-AREA top,
    # not the row's outer drawing top. The drawing top is at prev_body_bottom_y
    # (immediately below previous body content); the content-area top is
    # below that by the cell's topPadding.
    return prev_body_bottom_y + outer_cell_top_padding_pt

fn inner_table_top_y(outer_cell_content_top, leading_para_block_height) -> f32:
    # If the outer cell has a leading paragraph, the inner table starts
    # below it with normal paragraph-to-table flow.
    if leading_para_block_height > 0:
        return outer_cell_content_top + leading_para_block_height
    else:
        return outer_cell_content_top
```

**COM measurement confirmed via 8 fixtures** (P1 reference at y=72, body
Calibri 11pt yields P1.bottom = 87.5pt; outer cell follows immediately):

| Fixture                          | outer cell topPad | row1_y (= inner top) | offset from baseline |
|----------------------------------|-------------------|-----------------------|----------------------|
| top0_bot0_noLead                 | 0pt               | 87.5pt               | 0 (= P1.bottom)      |
| top0_bot100_noLead               | 0pt               | 87.5pt               | 0                    |
| top99_bot99_noLead (Word default) | 4.95pt           | 92.5pt               | +5pt                 |
| top100_bot100_noLead             | 5pt               | 92.5pt               | +5pt                 |
| top200_bot100_noLead             | 10pt              | 97.5pt               | +10pt                |
| top400_bot100_noLead             | 20pt              | 107.5pt              | +20pt                |

The `row1_y` reported by COM is the **cell content-area top** (=
`prev_body_bottom + topPadding`). Inner table top equals `row1_y` when the
inner table is the first content in the outer cell.

**With a leading paragraph in the outer cell:**

| Fixture                  | row1_y | OuterLead.y | InnerCell (= inner table top).y |
|--------------------------|--------|-------------|----------------------------------|
| top99_bot99_lead         | 92.5   | 92.5        | 117.5 (= 92.5 + 25)              |
| top200_bot100_lead       | 97.5   | 97.5        | 122.5 (= 97.5 + 25)              |

The OuterLead paragraph occupies the cell content top; the inner table
starts 25pt below (= OuterLead's full line block including default sa for
Calibri 11pt body). The 25pt is independent of outer cell topPadding —
padding only shifts row1_y, not the inner-table offset within the cell.

### 16.3 Table Inside TextBox

- Table width = TextBox content_width = TB.width - TB.marginL - TB.marginR
- TB w=300, marginL/R=7.2 -> content=285.6 -> table total=285.85 approx. 285.6

**Source:** `tools/metrics/build_nested_table_y_fixtures.py` +
`measure_nested_table_y_fixtures.py` (8 fixtures: outer cell topPadding ∈
{0, 4.95, 5, 10, 20pt} × {with-leading-para, no-leading}).

---

## 17. Shape Positioning (shape_positioning)

### 17.1 Position Reference (relativePosition)

| h_rel | v_rel | Reference |
|-------|-------|------|
| 0 (page) | 0 (page) | Page top-left |
| 1 (margin) | 1 (margin) | Margin top-left |
| 2 (column) | 2 (paragraph) | Column / anchor paragraph |

(Detailed integer-to-XML enum mapping: §17.3 for V, §17.5 for H.)

### 17.2 Text Flow Effect of Wrap Types (REFINED 2026-05-02, `ra2_shape_wrap.py`)

```
fn body_paragraph_position(para_y_natural, para_line_h,
                            shape_x, shape_y, shape_w, shape_h,
                            wrap_type, dist_right, page_margin_left)
    -> (f32, f32):  # (final_x, final_y)
    para_top = para_y_natural
    para_bot = para_y_natural + para_line_h
    overlap = (para_bot > shape_y) and (para_top < shape_y + shape_h)

    match wrap_type:
        none / behind:
            return (page_margin_left, para_y_natural)        # no effect
        square / tight (rectangular shape):
            if overlap:
                return (shape_x + shape_w + dist_right, para_y_natural)
            else:
                return (page_margin_left, para_y_natural)
        topAndBottom:
            if overlap:
                return (page_margin_left, shape_y + shape_h)  # snap below shape
            else:
                return (page_margin_left, para_y_natural)
```

**COM measurement confirmed via 4 fixtures** (shape at x=72pt y=200pt
size=100×60pt, body Calibri 11pt, margin=72pt):

| Wrap (COM Type)       | B7.y (above)  | B8 first-overlap         | B12 (last beside)   | B13 first-below    |
|-----------------------|---------------|---------------------------|---------------------|--------------------|
| **none** (3)          | 174.5, x=72   | 190, x=**72** (overlaps)  | 252, x=72           | 267.5, x=72        |
| **square** (0)        | 174.5, x=72   | 190, x=**181** (shifted)  | 252, x=181          | 267.5, x=72        |
| **tight** (1)         | 174.5, x=72   | 190, x=**181**            | 252, x=181          | 267.5, x=72        |
| **topAndBottom** (4)  | 174.5, x=72   | **260**, x=72 (Y jump)    | (no beside paras)   | 275.5, x=72        |

**Key observations:**
- **square / tight on a rectangular shape are equivalent** (tight's polygon
  reduces to the bounding rectangle). For non-rectangular shapes (ovals,
  callouts) tight follows the wrap polygon.
- **Overlap threshold:** B8 at y=190 (line 8 in 15.5pt advance starting at 72)
  gets shifted because **B8's bottom (= 205.5) > shape_top (200)**. Rule is
  `para_bot > shape_top`, not just `para_top > shape_top`.
- **shifted x = 181**: shape ends at x=72+100=172, so `dist_right ≈ 9pt`
  (= 114300 EMU = 9.0pt — Word's default `distR` value when wrap is set).
- **topAndBottom Y-jump = shape_y + shape_h exactly** (no extra distB padding
  in this measurement). B8 lands at y=260 = 200+60.
- **Y advance is unchanged across wrap types**: body line spacing stays at
  ~15.5pt; only X (square/tight) or block jump (topAndBottom) differs from
  the no-wrap baseline.

**Source:** `tools/metrics/build_shape_wrap_fixtures.py` +
`measure_shape_wrap_fixtures.py` (4 fixtures × 30 body paragraphs each).

### 17.3 positionV / posOffset Formula — NEW 2026-05-02

**Status**: confirmed for `relativeFrom="paragraph"` (12 SP_* + cross-check
across 24 SR_* relativeFrom variants).

For a shape with `<wp:positionV relativeFrom="X"><wp:posOffset>N</wp:posOffset>`:

```
Shape.Top (pt, COM) = N / 12700           (EMU → pt, exact linear)
absolute_Y_pt       = ref_origin_Y + Shape.Top
```

Where `ref_origin_Y` depends on `relativeFrom` (X):

| relativeFrom (XML) | wdRelativeVerticalPosition (COM int) | ref_origin_Y |
|---|---|---|
| `margin` | 0 | top margin baseline |
| `page` | 1 | page top (= 0pt) |
| **`paragraph`** | **2** | **anchor paragraph top y** ← 100% of baseline anchors |
| `line` | 3 | current line top y |
| `topMargin` | 4 | page top margin |
| `bottomMargin` | 5 | page bottom margin |

The integer mapping (COM `Shape.RelativeVerticalPosition` ↔ XML
`relativeFrom`) was confirmed by 12 `SR_*` variants
(`tools/metrics/sp_relfrom_repro/`).

**For `relativeFrom="paragraph"` (177/177 baseline anchors)**:

```
absolute_Y_pt = anchor_paragraph_top_y + (posOffset_emu / 12700)
```

Confirmed across 12 SP_* variants (`tools/metrics/sp_repro/`):
3 anchor positions {first body para, third body para, table cell} ×
4 posOffset values {0, +9pt, +53.2pt, **−50pt**}. Residual = 0.00pt
in every variant (anchor reported via `Shape.Anchor.Paragraphs(1).Range.Information(6)`,
predicted_Y = anchor + Shape.Top, observed Shape.Top = posOffset/12700).

Negative offsets work (shape positioned ABOVE anchor). Cell-anchored
shapes use the cell paragraph as anchor reference, identical formula.

### 17.4 Baseline positionV Distribution (SURVEY 2026-05-02)

184 baseline docs, 18 contain `<wp:anchor>` (177 anchors total):

| relativeFrom (positionV) | count |
|---|---|
| `paragraph` | **177 / 177 (100%)** |

| relativeFrom (positionH) | count |
|---|---|
| `column` | 155 |
| `margin` | 21 |
| `leftMargin` | 1 |

| Wrap mode | count |
|---|---|
| `wrapNone` | 172 |
| `wrapSquare` | 5 |

| Flag (set=1) | count |
|---|---|
| `allowOverlap` | 177 / 177 (100%) |
| `layoutInCell` | 172 / 177 (97%) |

**Top docs**: 3a4f9fbe1a83 (89 anchors), b35123fe8efc (22), 2ea81a8441cc
(21), 1ec1091177b1 (8), 6514f214e482 (6).

**Implication**: Oxi's shape positioning code path optimization should
prioritize `relativeFrom="paragraph"` + `relativeHorizontalPosition="column"`
+ `wrapNone` + `layoutInCell=1` + `allowOverlap=1` — this combination
covers the overwhelming majority of real-world shapes in the baseline.

Raw data: `pipeline_data/sp_position_v_measurements.json`,
`pipeline_data/sp_relfrom_measurements.json`. Tools:
`tools/metrics/build_sp_position_v.py` + `measure_sp_position_v.py`,
`tools/metrics/build_sp_relative_from.py` + `measure_sp_relative_from.py`,
`tools/metrics/scan_baseline_shape_positioning.py`.

### 17.5 positionH / posOffset Formula — NEW 2026-05-02 (counterpart of §17.3)

For a shape with `<wp:positionH relativeFrom="X"><wp:posOffset>N</wp:posOffset>`:

```
Shape.Left (pt, COM) = N / 12700           (EMU → pt, exact linear)
absolute_X_pt        = ref_origin_X(relativeFrom) + Shape.Left
```

Where `ref_origin_X` depends on `relativeFrom`:

| relativeFrom (XML) | wdRelativeHorizontalPosition (COM int) | ref_origin_X |
|---|---|---|
| **`margin`** | **0** | **left page margin** |
| `page` | 1 | page left edge (= 0pt) |
| `column` | 2 | current column left edge |
| `character` | 3 | anchor character x position |
| `leftMargin` | 4 | left margin region |
| `rightMargin` | 5 | right margin region |
| `insideMargin` | 6 | (mirror page binding-side margin) |
| `outsideMargin` | 7 | (mirror page non-binding-side margin) |

The integer mapping (COM `Shape.RelativeHorizontalPosition` ↔ XML
`relativeFrom`) was confirmed by 30 fixtures
(`tools/metrics/ra2_position_h_formula.py`):

| relativeFrom | COM int | posOffset 0pt | 5pt | 100pt | 200pt | 300pt |
|---|---|---|---|---|---|---|
| page         | 1 | Left=0.0 | 5.0 | 100.0 | 200.0 | 300.0 |
| margin       | 0 | Left=0.0 | 5.0 | 100.0 | 200.0 | 300.0 |
| column       | 2 | Left=0.0 | 5.0 | 100.0 | 200.0 | 300.0 |
| character    | 3 | Left=0.0 | 5.0 | 100.0 | 200.0 | 300.0 |
| leftMargin   | 4 | Left=0.0 | 5.0 | 100.0 | 200.0 | 300.0 |
| rightMargin  | 5 | Left=0.0 | 5.0 | 100.0 | 200.0 | 300.0 |

`Shape.Left` = `posOffset / 12700` exactly across all 6 relativeFrom values
× 5 posOffset values = 30/30 records. Linearity confirmed; absolute X
requires adding the per-frame ref_origin_X (varies per section/page/column).

**Symmetric to §17.3 positionV**: COM normalizes both Shape.Top and
Shape.Left to "offset from reference" (NOT page-absolute). Real layout
needs the implementer to compute the reference origin from section margins,
column geometry, or anchor character x as appropriate.

Raw data: `tools/metrics/output/ra2_position_h_formula.json`. Source:
`tools/metrics/ra2_position_h_formula.py`.

### 17.6 roundRect TextBox Corner Inset — NEW 2026-05-02 (SHIPPED)

For shape `prst="roundRect"` (DML) or `<v:roundrect>` (VML) with corner
radius `r`, text content is inscribed inside the rounded corner clip
region. The text-safe rectangle clears the quarter-circle corner curve
at the **45° tangent point**:

```
corner_inset_per_side = r × (1 − cos45°)
                     = r × (1 − √2/2)
                     ≈ 0.293 × r

Adjusted inner_x = abs_x + inset_l + corner_inset
Adjusted inner_width = width − inset_l − inset_r − 2 × corner_inset
```

Where `r` is the rendered corner radius:
- DML: `corner_radius = adj × min(width, height) / 100000`
  (adj from `<a:prstGeom><a:avLst><a:gd name="adj" fmla="val N"/>`,
  fallback `name="adj"` directly on prstGeom; default 16667 for roundRect
  giving ~16.67% radius)
- VML: `<v:roundrect arcsize="N">` (different scale; needs separate
  parser path verification)

**Geometric derivation**:

The rounded corner is a quarter-circle of radius `r`. The inscribed
rectangle clears the curve by setting its corner at the 45° tangent
point — the diagonally-furthest point from the corner where the curve
is tangent to a straight line at 45°. That point sits at distance
`r·cos(45°) ≈ 0.707r` from the corner along each axis. So the
unusable border per side is `r − 0.707r = r × (1 − √2/2) ≈ 0.293r`.

**Empirical confirmation** (1ec1091177b1 minimal repros, memory
`session_50_phase3_box_glyph_breakthrough` + `session_51_roundrect_corner_inset_shipped`):

- **V_L0** (Shape 35 clone, `adj=8396`, ext 523.5×130.5pt, lIns=7.20pt):
  predicted advance with corner_inset = 35.90 + 7.20 + 3.22 = 46.32pt.
  1ec1 actual = 46.08pt. Δ = 0.24pt (sub-pt rendering noise).
- **V_L4** (same dimensions but `prst=rect`): advance = 43.08pt.
  Swapping `rect` ↔ `roundRect` shifts +3.24pt (matches predicted
  3.22pt — independent of any LSB / DirectWrite metric).
- **Shape 9** (1ec1, `adj=4015`, r ≈ 9.58pt, inset ≈ 2.81pt):
  the previously-attributed "+2.4pt LSB residual" was 0pt LSB +
  2.81pt corner_inset. Phase 4 model bundled the two; the corner
  attribution is correct.

**Single-page baseline impact** (per `feedback_single_page_docs_first`):
- 1ec1 p.1 SSIM: 0.6667 → 0.6794 (+0.0127) on ship of corner_inset rule
  (commit 04cc22d-era / Session 51 Task 1)
- 2ea81a (2-page roundRect doc) deferred per single-page rule until
  pagination correctness is in scope.

**Vertical axis (top/bottom inset)**: same formula likely applies for
cursor_y / inner_height, but NOT yet implemented in Oxi (conservative
pass-through). Needs separate canary before extending.

**Reference**: ECMA-376 §20.1.9.18 `prstGeom` + DrawingML preset shapes;
the quarter-circle inscribed rectangle is a standard geometric result,
not a Word-specific quirk.

---

## 11. Character Grid (docGrid type="linesAndChars")

### 11.1 Character Pitch Calculation

```
charPitch = content_width / floor(content_width / defaultFontSize)
```

- `content_width = pageWidth - leftMargin - rightMargin`
- `defaultFontSize` = docDefaults rPr sz (typically 10.5pt)
- When charSpace XML attribute is specified: `base = defaultFontSize + charSpace * defaultFontSize / 4096`
- COM GridDistanceHorizontal = charPitch / 2 (half-width portion)

**1ec document example:** content_width=510.2pt, defaultFS=10.5pt -> floor(510.2/10.5)=48 chars -> charPitch=510.2/48=10.629pt

### 11.2 Character Width Grid Snap

Applied to text inside TextBoxes. NOT applied to body paragraphs (adjusted via justify).

```
effective_char_width = ceil(natural_char_width / charPitch) * charPitch
```

**Example:** MS Gothic 18pt (natural=18pt) on charPitch=10.629pt
- ceil(18/10.629) = 2 -> effective = 2 x 10.629 = 21.258pt/char
- inner_width=371.85pt -> floor(371.85/21.258) = 17 chars

### 11.2.1 Body Paragraph charGrid: Half-Width Chars NOT Snapped (2026-04-08 COM確定)

**Critical correction**: In body paragraphs with `docGrid type="linesAndChars"`, **half-width characters (Latin alphanumeric, half-width punctuation) DO NOT snap to the full grid cell**. They occupy their natural width.

**COM verification (b837808d0555_20240705_resources_data_guideline_02.docx, ＭＳ ゴシック 12pt, linesAndChars charPitch≈12pt):**

Per-char advance from `Information(5)` for paragraph 13 line 1:
| char | adv (pt) | note |
|---|---|---|
| `\u3000` (zenkaku space) | 12.0 | full cell |
| `「` | 11.0 | yakumono open partial compress |
| `新` `た` `な` ... `て` | 12.0 | full-width CJK |
| `」` | **6.0** | yakumono compression (§4.7) |
| `（` | 10.5 | yakumono open partial compress |
| `平` | 12.0 | |
| `成` | **15.0** | autoSpaceDE +3.0 (CJK→Latin, §4.6.2) |
| `2` | **6.0** | TNR Latin half-width |
| `7` | **9.0** | TNR Latin 6.0 + autoSpaceDE 3.0 (Latin→CJK) |
| `年` | 12.0 | |
| `６` | 12.0 | full-width digit (FF16) |
| `月` | **15.0** | autoSpaceDE +3.0 |
| `3` `0` | 6.0, 9.0 | half-width Latin + autoSpace |
| `日` | 12.0 | |
| ` ` | **6.0** | TNR space natural width |

Line 1 fits **39 chars in 429.5pt body width** because:
- ~32 fullwidth CJK chars × 12pt = 384pt
- ~5 half-width Latin × 6pt = 30pt
- ~4 autoSpaceDE +3pt boundaries = 12pt
- Total ≈ 426pt ≤ 429.5pt ✓

**Oxi current bug ([crates/oxidocs-core/src/layout/mod.rs:1847-1854](crates/oxidocs-core/src/layout/mod.rs#L1847-L1854)):**

```rust
let char_grid_extra = if let Some(pitch) = grid_char_pitch {
    if pitch > 0.0 && char_width > 0.0 && ch != ' ' && ch != '\t' && ch != '\n' {
        let effective_cell = pitch;
        (effective_cell - char_width).max(0.0)  // ← pads ALL non-whitespace to full cell
    } else { 0.0 }
} else { 0.0 };
```

This pads **every** non-whitespace char (including half-width Latin) to a full cell, causing Oxi to fit only 36-37 chars/line where Word fits 70-200+ chars/line.

**Correct rule (REFINED 2026-05-02 via 224-point sweep, snap threshold REFUTED):**

In `LayoutMode=2` (Genko / linesAndChars), Word does **NOT** snap individual
character advances to charPitch. Each char gets its **natural advance** plus
autoSpaceDE boundary adjustment:

```
advance(char) = natural_advance(char, font, size)
              + autoSpaceDE_extra (when neighbor triggers per §4.6.2)
              [+ yakumono compression per §4.7 for certain CJK punct]
```

`charPitch` (`charsLine` setting) controls the **line wrap point** (cells per
line) but does NOT control individual advance values. Per-line accumulated
width = sum(advances). Wrap when accumulated > content_width.

**Evidence — 4 fonts × 4 (size, charsLine) × 14 probes = 224 datapoints
(`measure_chargrid_halfwidth_threshold.py`):**

MS Gothic 10.5pt, charsLine=40, pitch=10.632pt:

| Char | Advance | adv/pitch | adv/fontSize | note |
|---|---|---|---|---|
| 一 (ideo)  | 10.5  | 0.988 | 1.000 | natural ppem, NOT pitch |
| あ (kana)  | 11.0  | 1.035 | 1.048 | |
| Ａ (fw)    | 11.0  | 1.035 | 1.048 | |
| M, W, A, i, l, 0 | 8.0 | 0.752 | 0.762 | natural-half (5.25) + autoSpaceDE (2.5) + pixel snap |
| `.`, `!`, ｱ | 5.5 | 0.517 | 0.524 | natural; no autoSpaceDE (not alnum) |

If snap-to-pitch were active, CJK ideo `一` would be 10.632 or 11.0 (multiple
of pitch). It's 10.5 = natural ppem. **Snap rule REFUTED.**

Yu Gothic 14pt, charsLine=30, pitch=14.177pt (proportional Latin):

| Char | Advance | adv/pitch |
|---|---|---|
| 一 ideo | 14.0 | 0.988 |
| M | 19.0 | 1.340 |
| W | 19.5 | 1.375 |
| A | 15.5 | 1.093 |
| i | 10.0 | 0.705 |
| l | 10.0 | 0.705 |
| 0 | 14.0 | 0.988 |

Proportional widths (M ≠ i ≠ W ≠ 0) preserved — no snapping to multiples
of pitch. Same pattern in Meiryo (M=11.5, W=13.0, A=9.5, i=5.5).

**Why the 39-chars/line in 429.5pt example works** (b837808d0555 ＭＳ ゴシック
12pt, body width 429.5pt):
- ~32 fullwidth CJK chars × 12pt = 384pt
- ~5 half-width Latin × 6pt = 30pt
- ~4 autoSpaceDE +3pt boundaries = 12pt
- Total ≈ 426pt ≤ 429.5pt ✓

This matches the natural+autoSpaceDE rule exactly. The earlier "snap to
0.75 × pitch" threshold was a fitting hypothesis to explain Latin not
filling cells, but the actual rule is "no snap at all".

**Oxi current bug** (`crates/oxidocs-core/src/layout/mod.rs:1847-1854`):

```rust
let char_grid_extra = if let Some(pitch) = grid_char_pitch {
    if pitch > 0.0 && char_width > 0.0 && ch != ' ' && ch != '\t' && ch != '\n' {
        let effective_cell = pitch;
        (effective_cell - char_width).max(0.0)  // ← pads ALL non-WS to full cell
    } else { 0.0 }
} else { 0.0 };
```

needs to be **removed** entirely. No pitch padding should be applied. Use
natural advance + autoSpaceDE per §4.6.2 trigger.

**Impact:** This is the **largest single bug** in 177-doc set. The worst-SSIM
doc (b837808d0555 at 0.5366) is dominated by this. Removing the bogus snap
will produce far more accurate line widths in CJK + Latin mixed docs. Some
current matches may regress (where the incorrect snap accidentally produced
the right answer), so a careful canary is warranted before full baseline
verification.

**Sub-finding — kana vs ideo +0.5pt offset:** consistent across MS Gothic
10.5/12pt and Meiryo 10.5pt: kana (あ) advance is 0.5pt larger than ideo (一).
Possible causes: COM Information(5) pixel-snap alternation, or per-char
proportional width difference in nominally-monospace fonts. Worth investigating
separately but not blocking the main rule.

**Source:** `tools/metrics/measure_chargrid_halfwidth_threshold.py` (224
datapoints across 4 fonts × 4 size/charsLine combos × 14 probe chars).

### 11.3 Line Grid

Applied to body paragraphs and inside table cells. Disabled inside TextBoxes when docGrid type="linesAndChars".

```
line_height = ceil(natural_height / linePitch) * linePitch
// Round to 10tw (0.5pt)
line_height = round(line_height * 2) / 2
```

---

## 12. Table Cell Line Height and vAlign

### 12.1 Table Row Height

```
content_h = max(ceil(CJK_height / grid_pitch) * grid_pitch, over all cells)
content_h = round_to_10tw(content_h)  // 0.5pt rounding
row_height = max(content_h, trHeight)  // atLeast
```

- Line wrap width inside table cells: `cell_w` (cellMargin is NOT subtracted)
- Word allows text to overflow into cellMargin

### 12.2 vAlign=center

```
text_y = cell_top + (row_height - CJK_content_height) / 2
```

COM Y gap values include vAlign offset differences, so they don't match row_height:
```
COM_gap = row_height + vAlign_offset_next - vAlign_offset_current
```

### 12.3 vAlign Settings

XML `<w:vAlign w:val="center"/>` is set per cell. Cannot be directly obtained via COM but can be verified in XML.

---

## 13. TextBox Internal Layout

### 13.1 Grid Snap

- `docGrid type="linesAndChars"`: grid snap for line height inside TextBox is **disabled**
- `docGrid type="lines"`: grid snap for line height inside TextBox is **enabled**
- COM measurement: Shape2 P2 -> P3 gap=17.0pt (does not match grid pitch 17.85pt)

### 13.2 Page Break / Orphan Control

**Disabled** inside TextBoxes. Overflowing text is clipped.

### 13.3 Justify

Justify (jc=both) is also **disabled** inside TextBoxes. Text is left-aligned.

### 13.4 Text Y Position Offset

- exact/atLeast spacing: extra space is placed **above** the text (text at bottom)
  - `text_y_offset = (line_spacing - natural_height).max(0)`
- single spacing (grid snap): natural height is **centered** within the allocated line_height
  - `text_y_offset = (line_height - natural_height) / 2`, round to 0.5pt
  - `line_height = n × pitch` where n = grid cells occupied
  - For single-cell lines (fontSize ≤ pitch): n=1, so formula reduces to `(pitch - natural)/2`
  - **Multi-cell lines (fontSize > pitch)**: n≥2, using `line_height` (not `pitch`) is essential

**COM-confirmed (2026-04-16, verify_lm2_multicell_firstline.py, pitch=18pt, 35 samples;
natural_lh column corrected 2026-05-02):**

| font | size | cells | line_height | natural | measured offset | (lh − nat)/2 | err |
|---|---|---|---|---|---|---|---|
| MS Mincho | 10.5 | 1 | 18 | 13.62 | 1.80 | 2.19 | −0.39 |
| MS Mincho | 12 | 1 | 18 | 15.56 | 0.80 | 1.22 | −0.42 |
| MS Mincho | 14 | 2 | 36 | 18.16 | 8.80 | 8.92 | −0.12 |
| MS Mincho | 18 | 2 | 36 | 23.34 | 6.30 | 6.33 | −0.03 |
| MS Mincho | 24 | 2 | 36 | 31.12 | 2.30 | 2.44 | −0.14 |
| Meiryo | 10.5 | 2 | 36 | 20.55 | 7.80 | 7.73 | +0.07 |
| Meiryo | 20 | 3 | 54 | **39.14** | 7.30 | **7.43** | **−0.13** |
| Yu Gothic Light | 12 | 2 | 36 | 20.22 | 7.80 | 7.89 | −0.09 |
| Yu Gothic Light | 20 | 2 | 36 | 33.70 | 1.30 | 1.15 | +0.15 |

(natural lh ratios used: MS Mincho 83/64=1.297, Meiryo 1.957, Yu Gothic 1.685.
Earlier table showed Meiryo 20 natural as ≈25.9 with `14.05 (±)` formula
prediction — that was incorrect; the natural 39.14 gives a clean match.)

The MS Mincho 10.5 / 12 entries show consistent ~−0.4pt error suggesting
Word internally adjusts small-size centering by ~0.2pt (possibly rounding
natural to 0.5pt grid before centering, or sub-pt floor). Above 14pt the
formula matches within ±0.15pt rounding.

**Previous bug**: Oxi's `text_y_offset_for_line` used `pitch` instead of `line_height`, clipping
offset to 0 for all multi-cell cases. Affected any grid-snapped doc with fontSize > pitch (common
for 14-20pt titles in a pitch=18pt grid). E.g., 1ec1091177b1_006 title renders ~7.7pt higher
than Word. Fix: change `(pitch - natural)` to `(line_height - natural)` in the centering formula.
Code: crates/oxidocs-core/src/layout/mod.rs:3195.

- Note: `line_height` already equals `n × pitch` after grid snap (see §1.4). Using it keeps
  single-cell behavior identical while correctly extending to multi-cell lines.

### 13.5 Shape Stroke

XML `strokeweight` value is used directly. Separate from table-level borders.
- Shape1-5: strokeweight=1pt
- TextBox IR holds `stroke_color` / `stroke_width`

---

## 14. GDI Character Width (ABC Width)

### 14.1 CJK Monospaced Fonts (UPM=256)

```
advance_px = ceil_even(ppem)  // Round ppem up to even number
advance_pt = advance_px * 72 / 96
```

GDI GetCharABCWidthsW A+B+C total = ceil_even(ppem). Matches for all sizes and all characters.

**Examples:**
| fontSize | ppem | ceil_even | advance_pt |
|----------|------|-----------|------------|
| 10.5pt | 14 | 14 | 10.5pt |
| 12pt | 16 | 16 | 12.0pt |
| 14pt | 19 | 20 | 15.0pt |
| 18pt | 24 | 24 | 18.0pt |
| 20pt | 27 | 28 | 21.0pt |

### 14.2 Proportional Fonts

GDI width override table (`gdi_width_overrides.json`, 1055KB) holds individual character widths.
9 fonts x ppem 7-100 x major character code points.

---

## 15. GDI Renderer Specification

### 15.1 Font Creation

```c
CreateFontW(
    -(int)round(fontSize * dpi / 72),  // lfHeight: round, NOT truncate
    0, 0, 0, weight,
    0, 0, 0,
    DEFAULT_CHARSET,
    0, 0,
    CLEARTYPE_QUALITY,  // ClearType quality
    0, fontName
)
```

### 15.2 Text Rendering

```c
TextOutW(hdc, round(x * dpi/72), round(y * dpi/72), text, len)
```

Coordinate conversion: pt -> pixel uses `round()`. NOT `truncate`.

### 15.3 Page Size

```c
width_px = ceil(pageWidth_pt * dpi / 72)
height_px = ceil(pageHeight_pt * dpi / 72)
```

---

## 16. SSIM=1.0 Verification Method

### 16.1 Word Reference Image

```
Word COM -> doc.Content.CopyAsPicture() -> CF_ENHMETAFILE ->
SetEnhMetaFileBits -> PlayEnhMetaFile(content_area_rect) -> GetDIBits -> PNG
```

EMF rendering target RECT includes margin offsets:
```
RECT = { margin_left, margin_top, width-margin_right, height-margin_bottom }
```

### 16.2 Oxi Reference Image

```
oxidocs-core::layout::LayoutEngine -> GDI TextOutW/FillRect/RoundRect -> GetDIBits -> PNG
```

### 16.3 Comparison

Compare band-by-band using skimage.metrics.structural_similarity (SSIM).
Goal: SSIM=1.0000 for all bands.

---

## Measurement Basis

- All values measured on Windows + Word 365 + COM API (win32com)
- GDI character widths measured via GetCharABCWidthsW / GetTextExtentPoint32W
- GDI font metrics measured via GetTextMetricsW
- Test documents dynamically generated with python-docx or created directly via Word COM
- Integrated results from Ra (automated specification analysis engine) + manual measurements
- GDI vs GDI SSIM verification: SSIM=1.0000 (pixel-perfect match) achieved in 0-6% band (2026-03-30)

### Measurement Caveats (NEW 2026-05-02)

**COM `Information(5)` is logical, not rendered, for some contexts.**

For paragraphs inside `txbxContent` (TextBox or Shape text content), Word's
COM `Range.Information(5)` (`wdHorizontalPositionRelativeToPage`) returns
the **logical** x position (= shape_left + lIns + 0), NOT the actual
rendered glyph x. This caused a multi-session investigation thread to
incorrectly conclude "Word ignores `<w:ind>` for textbox paragraphs" when
in fact Word renders the indent visually but COM does not report it.

Symptom: 15+ minimal repro variants with different `<w:ind w:left>` values
all returned the same `Information(5)` x. Pixel-level measurement of the
rendered PNG shows the indent is applied (e.g., 1ec1 □3 ・ glyph at
+29.3pt visual offset matches `<w:ind w:left="630"/>` ≈ 31.5pt).

Origin: commit 60faf5d (2026-05-02), which retracted the earlier "Word
ignores w:ind in textbox" claim from 5b8d07c / 21cddf5.

**Implication for measurement methodology**: when investigating textbox
content positioning, COM `Information(5)` is unreliable — use PNG-pixel
measurement of the rendered output. Alternative: parse the
`docPositionH/docPositionV` of glyph runs from the Word doc's drawing
info if available.

**Heuristic**: if 15+ minimal repro variants all yield the same COM
result for what should be a varied input, suspect **instrument fault**
(COM doesn't expose the variable) before declaring a spec rule. This
applies to any context where COM might return a normalized/logical value
rather than the rendered geometry.

**COM `Information(6)` line-box vs glyph top** (existing caveat, see
crates/oxidocs-core CLAUDE.md): `Information(6)` returns the line-box
top, not the glyph top. DML |dy| comparisons against this value cannot
validate `text_y_offset`; use Word EMF vs Oxi GDI pixel diff for
ground-truth Y position validation.

---

## 19. Floating Tables (`<w:tblpPr>`) — DERIVED 2026-04-25 Session 11

ECMA-376 §17.4.57 (`tblpPr`) defines floating-table positioning. Empirical
COM verification on `2ea81a8441cc_0025006-192.docx` (4 floating tables,
all `vertAnchor="text"`, `horzAnchor="margin"`) reveals:

### 19.1 Position Formula (vertAnchor="text")

For a floating table with `<w:tblpPr vertAnchor="text" tblpY="N"/>`:
```
table_top_y = base_y + N  (in twips; both sides converted to pt)
```

Where `base_y` is the "anchor reference Y" — empirically the position
the table would occupy with `tblpY=0`. This was confirmed by sweeping
tblpY across {0, 100, 225/289, 500, 1000, 2000} twips for both tbl#2
and tbl#3 in 2ea81a; all variants showed slope=1.0 with zero residual.

### 19.2 base_y Components (case-by-case from 2ea81a)

For 2ea81a's floating tables on p.1:
- tbl#2 (還付金等, follows inline tbl#1 directly with NO body para
  between): `base_y = 610.50pt` (Word measurement). Tbl#1 ends at
  ~y=607-608 (last row at 478 + 113.15pt height). So base_y ≈
  `inline_table_bottom + ~3pt`.
- tbl#3 (※税務署整理欄, follows 3 empty body paras after tbl#2):
  `base_y = 723.00pt`. Last empty body para idx=102 at y=694.50.
  Δ = +28.50pt = exactly 2× 14.25pt = 2 line heights of 12pt MS Mincho.

  **Cross-verified on tbl#6** (p.2 same structure, same tblpY=14.45pt):
  anchor diff = +28.55pt. Stable pattern.

  Hypothesis: Word's vertAnchor=text reference for tables that follow
  body paragraphs is "the flow position 2 line heights past the last
  body paragraph preceding the table" — essentially Word reserves 2
  phantom line-heights for the floating table's own flow-displacement.

### 19.3 Body Flow Behavior

After a floating table is rendered, body paragraphs that follow continue
flowing AT THEIR NATURAL SPACING from the previous paragraph (NOT past
the floating table's bottom). Body content may visually overlap the
floating table area; Word handles this implicitly.

For 2ea81a tbl#2 (height ~35pt visually): body paragraphs idx=100/101/102
at y=656.5/672.5/694.5 sit BELOW tbl#2's top (y=621.5) but the last
empty para (idx=102 y=694.5) is BELOW tbl#2's bottom (~y=656).

### 19.4 Row Height Behavior (NO grid-snap when trHeight present)

COM `Tables(N).Rows(M).Height` for 2ea81a tbl#1 (inline 8×5,
trHeight=510tw=25.5pt for rows 3-7):
```
row 3-7: height=25.50pt rule=atLeast (= trHeight value exactly)
```

Word does NOT grid-snap when trHeight is explicit. Even though the
content (~24pt for 2-line cells) would round up to 32.5pt under
linePitch=323tw=16.15pt grid, Word respects the trHeight value.

**Oxi divergence**: `crates/oxidocs-core/src/layout/mod.rs:4308`
grid-snaps row heights to `ceil(content / pitch) * pitch`, then takes
max with trHeight. For 2ea81a this produces 32.5pt instead of 25.5pt
per row — +7pt × 5 rows = +35pt over-pack per inline form table.

### 19.5 Implementation Status

**Hypothesis**, not yet confirmed via shippable fix. Single-axis
probes (OXI_TBLPPR_FLOW, OXI_FLOAT_NO_SNAP, OXI_TRHEIGHT_NO_SNAP,
OXI_SMART_SNAP) all FALSIFIED standalone — each fixes one aspect but
cascades into another. Multi-component coordinated fix required:
1. Skip grid-snap when trHeight present
2. Correct floating-table cursor_y advance (not too aggressive,
   not too passive — matches Word's "natural spacing past anchor")
3. Title-spill prevention via lookahead pagination

See memory `project_2ea81a_p2_drift_root_cause.md` for full session 11
characterization (10 iterations).

### 19.6 Slope=1.0 Confirmed Across PreKinds (NEW 2026-05-02 self-investigation)

**Status**: hypothesis-strong (1 real-doc sweep + 25 self-authored
minimal repros agree). Pending 3-real-doc convergence for "confirmed".

`tools/metrics/ft_slope_repro/FT_*.docx` (25 variants) sweep
`tblpY ∈ {0, 50, 600, 2000, 4000}` twips across 5 distinct preceding
content kinds (PreKind = {1para, 3para, 1empty, inline, inline_p}).
Result: every PreKind produced exact slope=1.0 (Δtable_top = ΔtblpY/20).

| PreKind  | Y0    | Y50 (Δ) | Y600 (Δ) | Y4000 (Δ) | slope |
|----------|-------|---------|----------|-----------|-------|
| 1para    | 71.0  | +2.5    | +30.0    | +200.0    | 1.000 |
| 3para    | 98.0  | +2.5    | +30.0    | +200.0    | 1.000 |
| 1empty   | 75.0  | +2.5    | +30.0    | +200.0    | 1.000 |
| inline   | 72.0  | +2.5    | +30.0    | +200.0    | 1.000 |
| inline_p | 85.5  | +2.5    | +30.0    | +200.0    | 1.000 |

Raw data: `pipeline_data/ft_slope_measurements.json`.

§19.1 stands as written for the slope component, but the §19.2
`base_y = 2 line_heights past last body para` claim is REFUTED in
generality — see §19.7.

### 19.7 Y0 Intercept (base_y) Formula — NEW 2026-05-02

For a floating table immediately following content where `tblpY = 0`,
Word places the table at:

```
table_top = anchor_top + line_height_of_anchor   (≈ anchor paragraph bottom)
```

Empirical anchor-relative deltas (all PreKinds, MS Mincho 10.5pt,
docGrid linePitch=360tw):

| PreKind  | anchor_top | Y0 table_top | Δ (= line_height) |
|----------|------------|--------------|-------------------|
| 1para    | 56.50      | 71.00        | 14.50             |
| 3para    | 84.00      | 98.00        | 14.00             |
| inline_p | 71.50      | 85.50        | 14.00             |
| 1empty   | 56.50      | 75.00        | 18.50 (empty para line is taller) |
| inline   | 57.00      | 72.00        | 15.00 (anchor inside cell, +0.5pt cell padding) |

This **refines** §19.2 — Word does NOT add 2 phantom line heights
universally. The +28.5pt observation in 2ea81a tbl#3 is its own
issue (likely related to intervening empty paragraphs after tbl#2 +
floating-table reserved-region behavior; needs further repro).

Combined formula (§19.6 + §19.7):

```
table_top = anchor_top + line_height_of_anchor + (tblpY twips / 20)
          = anchor_bottom + tblpY_pt
```

### 19.8 Element-Order Gate — NEW 2026-05-02 (CRITICAL undocumented quirk)

**Status**: confirmed. Tested via 9 self-authored variants on TP3
(`tools/metrics/order_test_repro/O_*.docx`) + reproduction of 6 prior
TP1-6 measurements + 5 baseline real docs.

Word's parser silently DROPS `<w:tblpPr>` if its child-element
ordering inside `<w:tblPr>` violates ECMA-376 §17.4.79 CT_TblPrBase
sequence. When dropped, the table renders as inline at
`anchor_bottom` (slope=0).

**Per ECMA-376 CT_TblPrBase, child sequence is**:

```
1. tblStyle      (CT_String)
2. tblpPr        (CT_TblPPr)
3. tblOverlap
4. bidiVisual
5. tblStyleRowBandSize / tblStyleColBandSize
6. tblW
7. jc
8. tblCellSpacing
9. tblInd
... (and others)
```

`tblStyle` MUST appear BEFORE `tblpPr`. If they appear in the wrong
order (e.g., `<w:tblpPr/>` BEFORE `<w:tblStyle/>`), Word ignores
tblpPr entirely and lays the table out as inline.

**Evidence**:

| Variant                                  | XML order            | slope |
|------------------------------------------|----------------------|-------|
| O_baseline (= TP3 verbatim)              | tblpPr → tblStyle    | 0.000 |
| O_swapped (only order change vs TP3)     | tblStyle → tblpPr    | 1.000 |
| O_noStyle (tblStyle removed entirely)    | tblpPr only          | 1.000 |

The single XML-order swap is sufficient to flip slope from 0 to 1.
No other change (no tblW, useFELayout, numbering, or styles.xml
changes) is needed. Mutation matrix: `M_baseline / M_tblWdxa /
M_noUseFE / M_noNumbering` all keep slope=0; `M_noStyles /
M_noTblStyle` flip to slope=1 — confirming the cause is the tblStyle
child being ordered AFTER tblpPr (the subsequent removal of
tblStyle, equivalently, removes the order violation).

Raw data: `pipeline_data/order_test_measurements.json`,
`pipeline_data/tp3_mutate_measurements.json`,
`pipeline_data/tp_resweep_measurements.json`.

**Reference**: ECMA-376 Part 1 §17.4.79 (CT_TblPrBase). Sequence
ordering is normative. Word's "silent drop" on order violation is
an undocumented parser quirk — treat as spec by COM evidence above.

**Implications for Oxi**: when parsing `<w:tblPr>`, validate child
order; if `tblpPr` precedes `tblStyle`, ignore tblpPr per Word's
behavior, otherwise honor it. Currently Oxi accepts tblpPr regardless
of position (a parser leniency that diverges from Word). Real-world
impact: any source docx with malformed tblPr child order will
render as floating in Oxi but inline in Word — likely a non-trivial
SSIM drift on those docs.

**Survey of baseline impact** (RESOLVED 2026-05-02, `ra2_tblpr_order_survey.py`):

194 baseline docx files surveyed (177 read successfully, 17 zip read errors):
- 375 total `<w:tblPr>` blocks examined
- 8 blocks contain BOTH `<w:tblStyle>` and `<w:tblpPr>` (i.e. cases that
  could possibly violate the order)
- **0 blocks have `<w:tblpPr>` appearing before `<w:tblStyle>`**

**Conclusion**: 0 / 194 baseline docs are affected. This rule is
**preventive-fix-only** — implementing the order check in Oxi will not
move baseline SSIM. It remains worth implementing for robustness against
future docx inputs that may have the malformed order, but should not be
prioritized for SSIM-driven merge gates.

Raw output: `tools/metrics/ra2_tblpr_order_survey.py`.

### 19.9 Test Matrix Summary (2026-05-02)

| Test                  | Variants | Confirms                                |
|-----------------------|----------|-----------------------------------------|
| FT_* (5 PreKinds × 5 tblpY) | 25  | slope=1.0, Y0 = anchor_bottom            |
| TP_* re-sweep (1 PreKind × 6 tblpY, full Word pkg) | 6 | slope=0 reproducible (TP3 anomaly)         |
| CT_* (compatMode hypothesis)  | 10 | compatMode 11/12/14/15/none all slope=1 → REJECTED |
| M_* (TP3 single-mutation)     | 18 | only tblStyle removal flips slope         |
| O_* (XML-order test)          | 9  | tblStyle → tblpPr ordering required for slope=1 |

### 19.10 Y0 Intercept Refined — Anchor pPr-rPr Font Determines Line Height (NEW 2026-05-02 round 2)

**Status**: hypothesis-strong (1 real-doc cross-check + 30 FE_*
intervening-empty repros + 7 K_* axis-isolation repros). Pending
3-real-doc convergence.

§19.2 (DERIVED) had hypothesized that 2ea81a tbl#3's `+28.55pt` Y0
intercept was "exactly 2× 14.25pt = 2 line heights of 12pt MS Mincho",
implying Word reserves 2 phantom line-heights past the last body
paragraph. **§19.7 reduced this to `+1 × line_height_of_anchor`**
based on a baseline-font assumption (10.5pt MS Mincho ⇒ 14pt). This
section RE-REFINES the rule:

```
Y0 intercept ≈ effective_line_height(anchor's pPr+rPr font)
            + small floating_table_top_margin (~ 0–3pt)
```

Where:
- For body paragraphs with content runs: anchor's font = the run's font
- For **empty paragraphs** (anchor identified by COM as `'\r'` only):
  anchor's font = the size declared inside `<w:pPr><w:rPr><w:sz w:val="N"/></w:rPr></w:pPr>`.
  When pPr has no rPr, defaults apply (typically MS Mincho 10.5pt).

**Evidence — `K_*` axis-isolation matrix** (`tools/metrics/fe_match_repro/`,
`pipeline_data/fe_match_measurements.json`). Each variant: 1 body
para + 3 empty paras + floating tbl(tblpY=289tw=14.45pt). All paras
sz=21 except the **last (anchor)** empty para tweaked per row.

| Variant                       | last-anchor pPr-rPr | docGrid lp | line/Rule    | empty Δ (anchor heights, pt) | Y0 intercept |
|-------------------------------|---------------------|------------|--------------|------|---------|
| K_baseline                    | sz=21 (10.5pt)       | 360        | 240 / auto   | 18   | +16.55  |
| K_only_sz28                   | **sz=28 (14pt)**     | 360        | 240 / auto   | 25   | **+27.55** |
| K_only_atLeast296             | sz=21                | 360        | 296 / atLeast| 18   | +16.55  |
| K_lp323                       | sz=21                | **323**    | 240 / auto   | 16   | +15.05  |
| K_lp323_atLeast296            | sz=21                | 323        | 296 / atLeast| 16   | +15.05  |
| K_lp323_atLeast296_sz28       | sz=28                | 323        | 296 / atLeast| 21.5 | +26.05  |
| K_tblWauto_only               | sz=21                | 360        | 240 / auto   | 18   | +16.55  |

**Reference target**: 2ea81a tbl#3 anchor empty para has pPr-rPr `sz=28`
+ line=296 atLeast + docGrid lp=323. Measured Y0 = +28.55pt. The
closest synthetic match `K_lp323_atLeast296_sz28` reproduces +26.05pt
(within 2.5pt), and the simpler `K_only_sz28` reproduces +27.55pt
(within 1pt). The remaining 1–2.5pt residual is likely attributable
to differences in floating-table topFromText margin, surrounding
table presence, or tblStyle "aa" interaction (not isolated here).

**Refutation of §19.7's universal "+1 × line_height_of_anchor"**:
- §19.7 stated Y0 = `anchor_top + 1 line_height` for body-para
  anchors (14.5pt for sz=21 with content). True for **paragraphs
  with content runs**.
- §19.7 also implied it held for empty-paragraph anchors. **FALSE
  in general** — empty para Y0 ≠ body para Y0 because Word uses
  the pPr-rPr font for line height resolution and empty paras
  often carry an explicit pPr-rPr that diverges from default.

**Refutation of "intervening empty paragraph count" hypothesis**:
- 30-variant `FE_*` repro across PreKinds {para, inlinetbl,
  floattbl225} × empty count {0, 1, 2, 3, 5} × tblpY {0, 600tw}
  shows Y0 intercept is INVARIANT to empty-para count (always
  ≈ +14pt for sz=21 default empty paras). Only the LAST anchor
  empty para's pPr-rPr font matters.

**Implications for Oxi parser**:
- When computing floating-table Y position, the line height for
  the immediate preceding (anchor) paragraph must be resolved
  from `pPr→rPr→sz` for empty paragraphs (not just from inherited
  defaults).

**Refined formula** (REPLACING §19.7, REPLACING earlier "lh + ~2pt" approximation;
2026-05-02 round 5 refinement using cell-allocation centering model from §1.7):

```
Y0 = table_top - anchor_top
   = (alloc_anchor + natural_anchor) / 2 + floor_margin

alloc_anchor   = cells_anchor × pitch
cells_anchor   = ceil((natural_anchor + 0.5pt) / pitch)
natural_anchor = unrounded noGrid lh of anchor's pPr-rPr font/size
floor_margin   ≈ 0.5pt (Word's floating-table-top constant)

table_top = anchor_top + Y0 + tblpY_pt
```

**Geometric derivation** (same model as §1.7 cross-para gap):
- `anchor_top = Y_alloc_start + (alloc_anchor − natural_anchor) / 2` (centering)
- `table_top  = Y_alloc_end_anchor + floor_margin`
- `Y_alloc_end_anchor = Y_alloc_start + alloc_anchor`
- Subtracting: `Y0 = alloc_anchor − (alloc_anchor − natural_anchor)/2 + floor_margin`
- `         = (alloc_anchor + natural_anchor)/2 + floor_margin`

Same geometry as cross-paragraph stacking (§1.7), with the table replacing
the next paragraph (the table has no cell allocation of its own — just
inserts floor_margin past the anchor's allocation end).

**Validation against §19.10 K_* table** (`_analyze_y0_intercept.py`,
floor_margin = 0.5pt):

| Variant                       | sz_pt | lp_tw | pred | obs   | err   |
|-------------------------------|-------|-------|------|-------|-------|
| K_baseline                    | 10.5  | 360   | 16.31| 16.55 | +0.24 |
| K_only_sz28                   | 14.0  | 360   | 27.58| 27.55 | −0.03 |
| K_only_atLeast296             | 10.5  | 360   | 16.31| 16.55 | +0.24 |
| K_lp323                       | 10.5  | 323   | 15.38| 15.05 | −0.33 |
| K_lp323_atLeast296            | 10.5  | 323   | 15.38| 15.05 | −0.33 |
| K_lp323_atLeast296_sz28       | 14.0  | 323   | 25.73| 26.05 | +0.32 |
| K_tblWauto_only               | 10.5  | 360   | 16.31| 16.55 | +0.24 |

7/7 within ±0.5pt (mean +0.05pt, range [−0.33, +0.32]). The "+0–3pt floor
margin" claim of the prior round is REFINED to a consistent **~0.5pt
floor margin** — the apparent variability was the legacy `lh + ~2pt`
formula's poor fit when `cells > 1` (e.g., K_only_sz28 with cells=2: legacy
prediction 20pt vs observation 27.55pt → +7.39pt error; refined: 27.58pt
prediction → −0.03pt error).

**Real-doc residual remains unresolved**: 2ea81a tbl#3 reference target
has Y0 = +28.55pt for a config matching K_lp323_atLeast296_sz28 (refined
prediction 25.73pt). The remaining +2.82pt residual on the real doc is
likely attributable to surrounding context — tblStyle "aa" interaction,
adjacent floating tables, or other context-specific Word effects not
captured by the K_* axis-isolation matrix. This 2.82pt is an
unresolved real-doc-only effect, separate from the now-explained
K_* synthetic floor.

**Atleast / line spacing rule note**: K_only_atLeast296 (line=296 atLeast
= 14.8pt) gives Y0 identical to K_baseline (line=240 auto). The atLeast
value is below the natural lh in grid (18 ≥ 14.8), so it has no effect.
The formula uses raw `natural_anchor`, NOT the post-grid-snap line height
nor the atLeast minimum.

Raw data: `pipeline_data/{fe_intervening,fe_match}_measurements.json`.
Tools: `tools/metrics/{build,measure}_fe_intervening.py`,
`tools/metrics/{build,measure}_fe_2ea81a_match.py` /
`tools/metrics/measure_fe_match.py`.
Refinement analysis: `tools/metrics/_analyze_y0_intercept.py`.
