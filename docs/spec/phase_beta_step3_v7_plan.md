# Phase β step 3: V7+ minimal repro plan for Word cell snap rule pin

## Background (Day 28 finding)

The Phase β plan in `docs/spec/grid_snap_refactor_plan.md` was built on the
L7=L8 ground truth (`pipeline_data/grid_snap_repros_word.json`) which states
that Word does NOT snap cell paragraph line heights, regardless of `snap=1`
or `snap=0` setting. delta_y = natural height (13.6pt for MS Mincho 10.5pt).

Day 28 diagnosis (V1-V6 + b5f706 PNG measurement) **falsifies** this
universality:

| Source | Cell paragraph dy |
|--------|-------------------|
| L7/L8 minimal repro (Word COM + PNG) | 13pt natural |
| V1-V6 b5f706-mimic minimal repros (Word COM + PNG) | 13pt natural |
| **b5f706 actual Word PNG** | **18pt snap** |

Some hidden trigger in b5f706's structure causes Word to switch to
grid-snap inside cells. V7+ binary search exists to identify this trigger.

## Hypothesis enumeration

Tested already by V1-V6 (ruled out as triggers):
- font: Mincho 10.5pt vs Gothic 10pt — both 13pt
- linePitch: 330 vs 360 — both 13pt
- orientation: portrait vs landscape — both 13pt
- snap=1 explicit vs snap=0 explicit — both 13pt
- Single line spacing inheritance default

To test (suspect, V7+):

| Hyp | Variant | Feature added to V4 mimic | Predicted dy if trigger |
|-----|---------|---------------------------|-------------------------|
| H1  | V7      | balanceSingleByteDoubleByteWidth in settings.xml | 18pt |
| H2  | V8      | tblStyle "Table Grid" reference | 18pt |
| H3  | V9      | vAlign center on cells | 18pt |
| H4  | V10     | tblBorders all sides (insideH, insideV, top/bot/left/right) | 18pt |
| H5  | V11     | 2 cells per row (instead of 1) | 18pt |
| H6  | V12     | 2 rows (instead of 1) | 18pt |
| H7  | V13     | tcMar non-default | 18pt |
| H8  | V14     | Cell shading (w:shd) | 18pt |
| H9  | V15     | trHeight=400 atLeast | 18pt |
| H10 | V16     | Mixed font sizes (9pt + 10pt + 10.5pt within cell) | 18pt |

Combo cases (if no single feature triggers):
- V17 = V11 + V12 (multi-cell + multi-row)
- V18 = V11 + V10 (multi-cell + borders)
- V19 = V12 + V10 (multi-row + borders)

If any of V7-V19 measure dy=18pt, the trigger is identified.
If all measure dy=13pt, fall back to bottom-up approach.

## Top-down execution

For each Vk:
1. Generate via `tools/metrics/gen_b5f706_l7_variants.py` extension
2. COM-measure via `measure_b5f706_l7_variants.py` (Information(6) cursor advance)
3. Word PNG export via `render_b5f706_l7_variants_word.py` + measure glyph stripe
4. Compare dy to V4 mimic baseline (13pt)
5. First Vk where dy ≥ 17.5pt (= 18pt grid-snap) → trigger found

Stop on first 18pt result. Try additional variants only if first sweep all-13pt.

## Bottom-up execution (fallback)

If V7-V19 all 13pt:
1. V20 = strip b5f706 table 1 to 1 row × 2 cells × 1 paragraph each, retain
   ALL b5f706 cell properties (vAlign, shading, borders, tcMar, fonts, etc.)
   COM/PNG-measure: should return 18pt (= b5f706 inheritance)
2. V21 = V20 minus borders → does dy stay 18pt or drop to 13pt?
3. V22 = V20 minus vAlign → measure
4. ... iterate, removing one feature at a time
5. The first feature whose removal flips dy to 13pt is the trigger

## Implementation post-pin

Once trigger condition C is identified:

**Refined Step 2 in mod.rs:5148**:
```rust
// Effective rule: cell snap fires only when condition C is met
let cell_snaps = in_table_cell && C;
if snap_to_grid && is_single && (!in_table_cell || cell_snaps) {
    if let Some(pitch) = grid_pitch {
        if pitch > 0.0 {
            return (((spaced + pitch * 0.5) / pitch) + 0.5).floor().max(1.0) * pitch;
        }
    }
}
```

Pre-implementation regression check on:
- b5f706 (target FAIL doc) — should now match Word PNG
- 5 PASS docs broken by naive Step 2: 338c92, d6fd9a, 8efcd4, 15f9755, d94cb
- L7/L8/V1-V6 — should remain 13pt (no snap path) → no regression

## Success criteria

Phase 1 gate: n_pass ≥ 37 (no PASS→FAIL).
SSIM verify: at least neutral (0 net), preferably positive on b5f706.
Bottom-N floor: no degradation > 0.005.

## Open question

V1-V6 dy=13pt agrees with old L7/L8 measurements. The Phase β plan's L7=L8
finding is **correct for minimal docs**, but does not generalize. The trigger
likely is documented as "auto-snap behavior" in some Word internal rule —
common candidates are:
- Document compatibility mode (compatSetting)
- Section / table style cascading
- Empty body before table (vs immediate table)
- Multi-cell row content interaction

## Day 28 status

NO code change shipped. Working tree clean. All diagnostic tools left in
`tools/metrics/` and `tools/golden-test/repros/grid_snap/`.

Decision deferred to next session: pick top-down (V7-V19) or bottom-up (V20+)
sweep first. Top-down is conceptually cleaner; bottom-up is faster if
multiple features compose.
