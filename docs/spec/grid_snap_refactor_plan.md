# Grid-snap refactor plan (Bug B Day 22+, multi-week)

## Background

Day 19/20 (2026-05-08) attempted grid-snap removal:
- Day 19 (row_height only): SSIM net -0.6412, 8 regressions
- Day 20 (row + cell line height): SSIM net -1.6562, 33 regressions

Both attempts revealed that grid-snap is coupled with cell-internal vertical
positioning across multiple layout subsystems. Removing it without coordinated
fixes destroys pixel-level alignment that depended on grid quantization.

Day 9 (Session 56) initial assessment: "multi-week architectural" was reconfirmed.

## Phase 1 / SSIM tradeoff observed in Day 19/20

Removing grid-snap improved Phase 1 (page-match) significantly:
- a47e6c: 0.00 → 0.50 (+0.50)
- cb8be:  0.45 → 0.91 (+0.45)
- 459f05: 0.36 → 0.50 (+0.14)
- 04b88e: 0.90 → 0.94 (+0.04)
- (mean +0.0185)

But destroyed SSIM (-1.65 net). Conclusion: grid-snap is partially correct for
Word's behavior — many cells DO get grid-snapped in Word's actual rendering.
The narrow case where Oxi over-applies (vs. Word) is the target, not all cases.

## Dependency categorization

81 references to grid-snap variables in `crates/oxidocs-core/src/layout/mod.rs`.
Grouped into 4 categories:

### L — Line-height snap
Functions: `line_height_inner` (mod.rs:5060), `line_height_for_line_inner` (mod.rs:5172)

Computes single-line vertical height. Snaps to:
- pitch (16.5 / 18 / 20pt) when `snap_to_grid && is_single` — at mod.rs:5144
- atLeast: `max(grid_snap(natural), specified)` — at mod.rs:5122
- 0.5pt round (10tw) for non-snap path — at mod.rs:5151

Coupling concerns:
- `text_y_offset_for_line` uses line_height to compute baseline shift
- Empty paragraphs use ppr_rpr font + grid_pitch
- charGrid mode uses different formula (LM2)

### R — Row-height snap
Function: `layout_table` (mod.rs:5487+)

Computes table row height. Currently:
- Sum of cell content heights
- Apply grid_pitch ceil snap (mod.rs:5664-5675)
- Round to 0.5pt
- Apply trHeight constraint (exact / atLeast)

Coupling concerns:
- Cell content heights themselves are grid-snapped (L category)
- Row height feeds into cursor advance for table block

### C — Cursor advance snap
Function: `layout_paragraph` cursor_y advance (mod.rs:4147+)

Three paths:
- Multiple spacing: cumulative ROUND
- Single LM=0: cumulative CEIL (when raw advances more)
- LM2 charGrid: explicit grid_line snapping (mod.rs:4137+)
- Default: `*cursor_y += line_height` (no quantization)

Coupling concerns:
- mult_cumul_raw is shared across paragraphs
- LM2 path has explicit `target_n` grid line calculation
- charGrid (linesAndChars) different from line-only grid

### E — Estimate snap
Function: `estimate_para_height` (mod.rs:6901+)

Used for page break decisions and table cell height estimation. Returns
a paragraph's total height including line heights, before/after spacing.

Coupling concerns:
- Must match actual rendered height (otherwise page break decisions wrong)
- Used in nested table estimation

## COM ground truth needed

Before refactoring, COM-measure Word's actual behavior for these categories.
Each minimal repro doc should isolate one variable:

### L1-L8: Line height under various conditions

| ID | Doc setup | Expected outcome |
|----|-----------|------------------|
| L1 | snap_to_grid=1, line=Single, grid=lines pitch=330 | snap to 16.5pt |
| L2 | snap_to_grid=1, line=Single, grid=lines pitch=360 | snap to 18pt |
| L3 | snap_to_grid=0, line=Single, grid=lines pitch=330 | natural line height |
| L4 | snap_to_grid=1, line=exact, grid=lines pitch=330 | exact value (no snap) |
| L5 | snap_to_grid=1, line=Multiple 1.15, grid=lines pitch=330 | grid_snap × 1.15? |
| L6 | snap_to_grid=1, line=atLeast 14pt, grid=lines pitch=330 | max(snap, 14pt) |
| L7 | snap_to_grid=1, in table cell, line=Single | does cell snap? |
| L8 | snap_to_grid=0, in table cell, line=Single | natural in cell |

### R1-R6: Row height under various conditions

| ID | Doc setup | Expected outcome |
|----|-----------|------------------|
| R1 | 1 cell, 1 line of 10.5pt content | exact 10.5pt? snap to pitch? |
| R2 | 1 cell, 3 lines of 10.5pt | 3 × snap? sum then snap? |
| R3 | 2 cells, mixed line counts | max of cell heights, then snap? |
| R4 | trHeight=200tw exact | 200tw exact regardless |
| R5 | trHeight=200tw atLeast | max(content, 200tw) |
| R6 | nested table | inner row snap independently? |

### C1-C4: Cursor advance under grid mode

| ID | Doc setup | Expected outcome |
|----|-----------|------------------|
| C1 | linesAndChars (LM2), pitch=330 | cursor at margin + n×pitch |
| C2 | lines (LM1), pitch=330 | cursor at margin + n×pitch? or natural? |
| C3 | After paragraph with snap_to_grid=0 | cursor returns to natural? |
| C4 | After paragraph with line=exact 13pt | cursor at margin + 13pt |

### E1-E2: Estimate behavior

| ID | Doc setup | Expected outcome |
|----|-----------|------------------|
| E1 | Paragraph in table cell | sum of line heights with cell snap |
| E2 | Paragraph in body | sum of line heights with body snap |

## Refactor order

Independent categories first → integrated last.

1. **Phase α-A (Week 1, this session)**: dependency map (this doc) ✓
2. **Phase α-B (Week 1-2)**: COM ground truth via minimal repros L1-L8, R1-R6, C1-C4, E1-E2
3. **Phase β (Week 2-3)**: L category refactor
   - Define new `LineHeightStrategy` enum (BodyGrid, CellGrid, BodyNatural, CellNatural)
   - Replace 4 sites with strategy dispatch
   - Phase 1 + SSIM verify
4. **Phase γ (Week 3-4)**: R category refactor
   - Row height = `RowHeightStrategy` (FromContent, FromTrHeight, FromGrid)
   - Decouple cell line height (L) from row height (R)
   - Phase 1 + SSIM verify
5. **Phase δ (Week 4-5)**: C+E integration
   - Cursor advance becomes deterministic given category L/R outcomes
   - Estimate becomes a pure function of category output
   - Final Phase 1 + SSIM verify

## Success criteria

- Each phase: Phase 1 gate strict (no PASS→FAIL) + SSIM no-regression
- Final: SSIM mean ≥ post-Day-18 (0.8871) + Phase 1 ≥ 37/55
- Stretch goal: Day 19/20 Phase 1 improvements (cb8be 0.45→0.91 etc.) re-achieved with SSIM intact

## Risks

1. **Multiple compensation triangles**: each refactor step may unmask a hidden
   bug that another part of the code was masking. Each step needs full SSIM
   verify before proceeding.
2. **Time investment**: 4-6 weeks dedicated work. Other Phase 1 levers
   (rPr inheritance) shipped in days; this is fundamentally bigger.
3. **Architectural drift**: refactor may diverge from CLAUDE.md "no excuse"
   philosophy. Each category abstraction must map to Word COM-confirmed
   behavior, not speculative engineering.

## Day 22 deliverable

This document. Next sessions:
- Day 23-25: build minimal repro generator for L/R/C/E categories
- Day 26-30: COM measurement campaign
- Day 31+: Phase β implementation
