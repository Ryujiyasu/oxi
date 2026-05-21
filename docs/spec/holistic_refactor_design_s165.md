# Holistic Layout Refactor — Design (S165)

**Status**: Design proposal (not yet implemented)
**Author context**: S164 7-round investigation (2026-05-21)
**Goal**: Fix multiple confirmed Oxi-vs-Word layout disagreements simultaneously to escape the `cascade regression trap` documented in S164.

## Problem statement

S164 confirmed empirically that **isolated layout fixes cause large IoU regression** even when each fix is conceptually correct:

| Round | Fix | b837 IoU change | Mean IoU change |
|---|---|---|---|
| 3 | lenient 全 line | -0.2640 | -0.0190 |
| 4 | per-line fn tracking | -0.4336 | -0.0079 |
| 6 | wrap-render 不整合 (mod.rs:3752) | -0.2938 | -0.0054 |

The mechanism: Oxi has multiple layout disagreements with Word that **happen to cancel out at page-break level** in the current baseline. Fixing one disagreement disrupts this cancel-out chain, causing other paragraphs to misalign — leading to large net regression.

## Confirmed bug locations (S164)

1. **mod.rs:3752 — `effective_first_indent = 0` for charGrid+positive**
   - When docGrid `type="linesAndChars"` and `firstLine > 0`, Oxi zeros the first_line_indent for wrap calc but applies it for render
   - Result: L1 has ~12pt extra wrap budget vs Word; over-fits 1 char/line on 9 b837 paragraphs

2. **`text_y_off` over-estimate at sz=10.5pt**
   - Oxi assigns `text_y_off = 4.0pt` to first-line text within line box (sz=10.5pt, docGrid type="lines")
   - Word's actual text top offset from line top ≈ 1.8pt
   - Discrepancy +2.2pt: visible as -2pt drift in 6+ clean docs (09390/6d6dc/d94cb/gen2/6a39b/8bc929)

3. **`estimate_footnote_h` over-estimate +0.5pt/line**
   - Oxi calls `word_line_height_table_cell` (floor-rounded descent) for fn paragraphs which have `snapToGrid=0`
   - For sz=11pt MS Mincho: estimate 14.5pt vs actual placement 14.27pt
   - 3 fns × 2 lines × 0.5pt = 1.4pt per-page over-reservation (b837 page 1+ cascading)

4. **per-line fn tracking missing** (S164 round 4)
   - `delta_if_current` applied to whole paragraph; fn refs on later lines pre-committed to current page
   - Causes paragraphs with fn on line N>1 to mid-break earlier than necessary

5. **wrap-tolerance over-allowance** (S164 round 5 holistic audit)
   - Oxi allows ~18.5pt overflow past `body_right` for kinsoku-driven burasagari
   - Word's tolerance ~2.85pt
   - Cumulative effect: 9 b837 paragraphs wrap 1-3 lines fewer than Word

## Dependency graph

```
text_y_off (#2)      first_indent (#1)
       \                  /
        \                /
        v                v
    body content y     wrap width    fn estimate (#3)
        |                  |              |
        +------+-----------+              |
               |                          |
               v                          v
         actual line positions     fn area reserve
               |                          |
               +-----------+--------------+
                           |
                           v
                    page break decisions
                           |
                           v
                      IoU score
```

Bugs #1 and #2 affect line position. Bug #3 affects fn reservation. All three feed into page break decisions which produce IoU.

## Refactor strategy

### Phase A: Ground truth measurement (1-2 sessions)

Goal: Build COM-measured reference layout for every baseline doc that can serve as "what Oxi should produce".

**Deliverables**:
1. `tools/metrics/measure_word_full_layout.py` — for each doc, COM-measure:
   - Per-paragraph: page, text_top_y, first_line_x, line_count, indent_l, indent_r
   - Per-page: footnote_area_top_y, body_bottom_y
   - Per-line within paragraphs: line_top_y (= text_top_y of each line)
2. `pipeline_data/word_layout_truth/<doc>.json` — cached COM measurements
3. `tools/metrics/word_truth_diff.py` — compute Oxi vs truth diff (per paragraph, per line, per fn)

**Why**: All S164 attempts fixed code to match a GUESS of what Word does. With COM ground truth, fixes are evidence-driven, and we can verify each phase's effect at the right granularity.

### Phase B: Pin-and-fix (4-6 sessions)

Pick **one doc with confirmed multi-bug pattern** (e.g., b837). Build the entire reference layout. Then fix Oxi to match it.

**Steps**:
1. Pick `b837_p2_p3_boundary` as canonical test case (involves paragraph 39 split)
2. For each Oxi vs Word disagreement on this doc:
   - a. Identify the responsible Oxi code path
   - b. Apply minimum-scope fix (gated behind env var initially)
   - c. Verify b837 layout matches Word at the modified site
   - d. Track all other docs for regression
3. Iterate until b837 matches Word, OR documented carve-out is justified

**Key insight from S164**: each fix must be paired with measurement evidence. The wrap-render 不整合 fix (Round 6) was correct in isolation but broke cascade — the WAY to fix it is to also pair with the page-break decisions that depended on the broken behavior.

### Phase C: Multi-doc validation (2-3 sessions)

Apply all Phase B fixes default-ON, measure full baseline.

**Acceptance criteria**:
- Mean IoU strict increase
- Phase 1 (pagination) pass_rate ≥ 53/55 (no regression)
- No single doc regression > 0.10

If criteria not met:
- Document which docs regress and why
- Either: refine fixes to handle the regressing docs, OR carve them out via per-context gates, OR pivot to different fixes

### Phase D: Cleanup (1 session)

- Remove env-var gates that are now default-on
- Remove legacy code paths
- Update CLAUDE.md with new gate definitions
- Final commit + memory update

## Per-bug fix design

### Fix #1: first_indent for charGrid+positive

Current ([mod.rs:3752](crates/oxidocs-core/src/layout/mod.rs#L3752)):
```rust
let effective_first_indent = if effective_char_pitch.is_some() && first_line_indent >= 0.0 {
    0.0
} else {
    first_line_indent
};
```

Proposed:
```rust
let effective_first_indent = first_line_indent;
```

**Rationale**: render and wrap should use the same value. Phase B will verify this fix on b837 specifically. If b837's other paragraphs regress, root cause likely in another bug — fix those too, don't reverse this.

### Fix #2: text_y_off correction

Need investigation in Phase A:
- Measure Word's actual `text top y - line top y` across font sizes
- Update Oxi's `text_y_offset_for_line` to match
- Specifically for sz=10.5pt MS Mincho: expected ~1.8pt instead of current 4.0pt

### Fix #3: estimate_footnote_h line_height

Proposed ([mod.rs:1782](crates/oxidocs-core/src/layout/mod.rs#L1782)):
- Pass `force_no_grid=true` to `estimate_para_height` when called from `estimate_footnote_h`
- OR change `estimate_para_height_inner` line 8593 to use `word_line_height_no_grid` when `!in_cell && !snap_to_grid`

### Fix #4: per-line fn tracking

S164 round 4 implementation (reverted) can be re-used. Key code:
- Pass `para_fn_heights: HashMap<u32, f32>` to layout_paragraph
- Compute `committed_fn_delta_at_line[i]` from line.fragments fn refs
- Apply `lenient_extra = first_line_extra - committed[line_idx]` in break check

### Fix #5: wrap-tolerance

Investigation needed:
- Where does the ~18.5pt overflow allowance come from?
- Is it `can_hang` path for `。` punctuation?
- Word allows only ~3pt overflow for kinsoku — likely from font glyph extent past advance, not yakumono

Phase B will measure this.

## Risks

**High**:
- Phase B's b837 fix may not generalize — other docs may need different code paths
- Phase A's COM measurement may not capture all relevant Word behavior

**Medium**:
- text_y_off fix touches line-height code shared by 178 docs
- per-line fn tracking adds complexity to break_into_lines path

**Low**:
- first_indent fix is well-localized

## Estimated effort

| Phase | Sessions | Net IoU expected |
|---|---|---|
| A | 1-2 | 0 (measurement only) |
| B | 4-6 | +0.01-0.05 (per-doc, b837 alone) |
| C | 2-3 | +0.01-0.03 (multi-doc) |
| D | 1 | 0 (cleanup) |

**Total**: 8-12 sessions, expected net IoU +0.02-0.08 (mean), b837 IoU +0.05-0.15.

## Alternative: Accept current ceiling

If holistic refactor is deemed too expensive:
- S160 +0.1066 b837 ship remains as ceiling
- Focus on Path B (OOXML coverage) for next session
- Bottom-IoU docs stay at current values: d77a 0.6553, b837 0.6921, etc.

## Decision

**Recommendation**: Begin with Phase A in next session. Phase A is low-risk, produces evidence for all subsequent phases, and exposes whether the multi-bug arc is tractable or fundamentally requires this scope of work.

If Phase A reveals the bugs are even more numerous or complex than the 5 confirmed, fall back to accepting the ceiling and pivoting to Path B coverage.
