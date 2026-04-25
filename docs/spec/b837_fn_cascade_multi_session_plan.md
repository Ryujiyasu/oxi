# b837 footnote cascade multi-session work plan

**Status**: 2026-04-26 design draft. Not yet started.
**Owner**: next session(s) picking up b837 cascade work.
**Reference incidents**: e4b8734 / 2e0e1f0 (Path D false-positive ship + revert).
**Reference memory**: sessions 30, 34, 37, 38, 38b, 38c, 35 (full incident).

## Problem statement

b837808d0555_20240705_resources_data_guideline_02 — only baseline doc with
real `<w:footnoteReference>` refs (25 refs across 7 pages) — has 6 of 7 pages
in the ranks 1-10 of the bottom-5 floor (worst page p.6 = 0.6449, also p.5 =
0.6471, p.2-p.4 in 0.65-0.68 range). The cause is a 3-layer divergence
between Oxi's footnote handling and Word's. **No single layer ships
without regression**. Each layer is mechanically correct in isolation,
but layers 1 and 2 expose downstream drift that layer 3 must address.

## The three layers

### Layer 1 — fn ref re-commit on mid-para page break (mechanically isolated)

**Code location**: `crates/oxidocs-core/src/layout/mod.rs:2049-2060` (line numbers
relative to current main HEAD 7cd922c; will shift as code evolves).

**Bug**: When a paragraph spans pages internally (mid-para break), `commit
6d4fbe0` correctly cleared `footnote_reserve_current=0` to avoid double-counting
the OLD-page commit, but never re-committed refs that LANDED on the NEW page.
Path A (`page_fn_refs[new_page]`, populated by `para_fn_refs_per_page` per-line
attribution from 157bc22) correctly attributes those refs (will emit bodies
post-layout); Path B (`footnote_reserve_current` scalar) sees zero reserve on
NEW page → subsequent body paragraphs use full content_h → body overflows
into Path A's emission space.

**Mechanical effect**: `[FN_PLACE] page_idx=4 n_req=6 fit=0 body_bot=756.5
total_h=0.0` pre-fix → `n_req=6 fit=6 body_bot=558.5 total_h=199.7` post-fix
(b837 p.5).

**Patch** (~14 LOC):
```rust
// After MID_BREAK clears footnote_reserve_current and footnote_ids:
if let Some(new_page_refs) = para_fn_refs_per_page.get(pages_added) {
    for &id in new_page_refs {
        if !footnote_ids_current_page.contains(&id) {
            if footnote_ids_current_page.is_empty() {
                footnote_reserve_current += 6.0;
            }
            footnote_ids_current_page.push(id);
            footnote_reserve_current += estimate_footnote_h(id);
        }
    }
}
```

**SSIM impact when applied alone** (verified 2026-04-26):
- p.4 -0.0105
- p.5 -0.0397 ← cascade exposes per-line drift
- p.6 -0.0020
- p.7 -0.0442 ← cascade
- Net **-0.0911** (reproduces session 30 exactly)

The patch fixes the dropped-fn-bodies bug (p.5 fit=0 → 6) but the corrected
page-distribution exposes pre-existing per-line y misalignment that was
masked by the over-extending body.

### Layer 2 — charGrid firstLineIndent for POSITIVE indent (mechanically isolated)

**Code location**: `mod.rs:3231` (effective_first_indent).

**Bug**: When charGrid (linesAndChars docGrid) is active, `effective_first_indent
= 0` is hardcoded. This is correct for HANGING indents (negative `firstLine`,
e.g., d77a numbered-list paragraphs) but WRONG for POSITIVE indents (e.g., b837
PARA 49: leftIndent=24pt + firstLine=+12pt). The line-1 wrap budget incorrectly
includes the 12pt that should be reserved for indent.

**Mechanical effect**: b837 PARA 49 (37 chars CJK with `（）、` punct, ind
left=480tw + firstLine=240tw) fits 1 line at x=106.90→548.12pt = +23.72pt
past right margin 524.4pt. Word wraps to 2 lines (char 34 break, COM-verified
on 4 instances).

**Patch** (1 line):
```rust
let effective_first_indent = if effective_char_pitch.is_some() {
    first_line_indent.max(0.0)  // honor positive (regular) indent, ignore negative (hanging)
} else {
    first_line_indent
};
```

**SSIM impact when applied with Layer 1** (verified 2026-04-26):
- p.4 -0.0105 → +0.0043 (Layer 2 fixes wrap)
- p.5/p.6/p.7: same as Layer 1 alone (cascade unchanged)
- Net -0.0911 → -0.0776 (Layer 2 helps p.4 by +0.0148)

**d77a sanity** (verified): all 12 pages unchanged with Layer 2 — `.max(0.0)`
correctly preserves hanging-indent behavior.

### Layer 3 — Cross-page line distribution / per-line y alignment (NOT YET DESIGNED)

**Symptom**: After Layer 1+2 corrects b837 page distribution to match Word's
(p.5 has correct paragraph count, fn area renders properly), per-line y
positions on p.5 and p.7 remain mis-aligned, producing -0.0395 / -0.0441
SSIM regressions.

**Hypothesis pool** (none verified):
1. **Line-spacing accumulator carryover**: cumulative ceil rounding on
   multi-line paragraphs that crossed pre-fix page boundaries differs
   from post-fix (because the wrap point changed).
2. **`text_y_offset` / half-leading drift**: previous memory entries
   (sessions 13c-17) ruled this out as primary, but the
   "Information(6) is line-box top" caveat means EMF/COM-based investigation
   is harder; pixel-diff at the line level is needed.
3. **Footnote area top vs body bottom interaction**: the gap between body
   bottom and fn area top (`gap=26.6` post-fix on p.5) may not exactly match
   Word's gap.
4. **`prev_space_after` carryover across the now-correct page break**.

Layer 3 requires:
- **Line-level pixel diff tooling** (existing tile_ssim_heatmap can help)
- **Word EMF y-position parsing** at line granularity (no existing tool)
- **Hypothesis-by-hypothesis falsification** following the Path D rules
  (3+ docs + minimal repro)

## Cross-cutting concerns

### Baseline doc set is too narrow

b837 is the only baseline doc with `<w:footnoteReference>`. ≥3 doc requirement
(Path B) is impossible to satisfy from the existing 177-doc baseline. Options:

**A**: Add 2-3 fn-using docs to the baseline. Search the corpus for
documents with non-trivial fn refs. Run `pipeline.baseline` on them. Accept
the small expansion of 177 → 179-180 docs.

**B**: Author 2-3 minimal repros that exhibit the same mid-para fn break
pattern with controlled doc structure. Add to baseline as artificial fixtures.

**C**: Treat b837 as the sole real-world witness and rely on minimal repros
for the ≥3 dimension. Cite the singularity in the merge gate evidence.

**Recommendation**: Path A then C. Authoring repros is cheap; expanding
baseline is highest-quality evidence.

### Verify hygiene (FIXED in 7cd922c)

The 2026-04-26 incident exposed that `wasm-pack build` alone is insufficient
for verify. The CLAUDE.md fix (commit 7cd922c) makes the GDI rebuild step
explicit. Future sessions MUST follow the updated procedure or risk false
positives.

### Layer 1 might unmask Layer 2 differently when paired

The probe in this session applied Layer 1 + Layer 2 and got net -0.0776.
But that ordering may have masked something. Worth verifying:
- Layer 2 alone (no Layer 1): does Word's `b837 p.4 PARA 49` 2-line wrap
  produce a NEW cascade? Or does it stay aligned because the upstream
  fn-body emission is still wrong (matches Word's wrong-shape)?
- Layer 1 alone vs Layer 2 alone: which lifts more pages closer to Word?

### Other docs that might benefit

If we add fn-using baseline docs, Layer 1 may produce per-doc changes.
Validate that Layer 1's "no-op for non-fn docs" property still holds as
the baseline grows.

## Sequencing

### Session N (next): Add fn-using docs + author minimal repros

- Search corpus for fn-heavy docs. Pick 2-3 with structural variety.
- Author 2 minimal repros: (a) single mid-para break with 3-5 fn refs,
  (b) multi-mid-para break with refs distributed across 3+ pages.
- Run `pipeline.baseline` to extend baseline to 179-180 docs.
- COM-measure all the new docs at line/y level for ground truth (Word
  reference data).
- Commit baseline expansion + COM data as artifacts.

### Session N+1: Layer 3 design

- Apply Layer 1 + Layer 2 to a probe branch.
- Generate per-line y diffs vs Word for b837 p.5 and p.7 (regressed pages)
  AND for the new fn-using docs.
- Identify the dominant per-line drift mechanism (one of the hypotheses
  above, or new).
- Design Layer 3 patch.

### Session N+2: Layer 3 implementation + verification

- Implement Layer 3 patch.
- Full GDI + WASM rebuild + verify on full baseline (179-180 docs).
- Confirm bottom-5 floor improves (or at minimum: no regression).
- Confirm net Δ > 0 strict.
- Commit Layer 1 + Layer 2 + Layer 3 as a SINGLE consistency-merge ship,
  with all three layers' evidence in the commit message.

### Sessions N+3+: Tune / extend

- Add Layer 3 minor improvements as separate confidence-merges.
- Refresh memory entries that built on the 30/34/37/35 sequence.

## Success criteria

The multi-session work is complete when:
- bottom-5 floor strictly improves (3.2645 → 3.30+ likely)
- b837 worst page p.6 = 0.6449 lifts above 0.70+
- All three layers ship in a single commit with full Path D / Path B
  evidence
- The fix is verified to be no-op on non-fn-using docs (preserves the
  Layer 1 invariant)

## Failure modes / abort conditions

- If Layer 3 investigation reveals that the per-line drift is NOT
  recoverable (e.g., requires GDI font metrics changes that affect 100+
  docs): consider keeping b837 as a known-bad doc and pursuing Layer
  1+2 with a Path B "we accept the regression on b837 because the fix
  is correct, regression is per-line drift not yet tractable".
- If baseline expansion reveals NEW fn cascade patterns not covered by
  Layer 1+2: extend the design before shipping.
- If session N+2 verify shows regressions outside b837: revert and
  diagnose. The Layer 1 "no-op for non-fn docs" property is mathematical
  but the broader baseline might find a violation case.

## Reference: build/verify procedure (post-7cd922c)

```bash
# After source edit
cargo check -p oxidocs-core              # syntax + types

# REQUIRED for verify:
cd tools/oxi-gdi-renderer && cargo build --release

# Optional (only if testing browser editor):
cd crates/oxi-wasm && wasm-pack build --target web --release
cp crates/oxi-wasm/pkg/{oxi_wasm.js,oxi_wasm_bg.wasm,*.d.ts} web/

# Cache hygiene:
rm -rf pipeline_data/oxi_png/<doc_id>/      # for each affected doc

# Run:
python -m pipeline.verify <docx_dir>
```

Skipping the GDI rebuild = false positive. See e4b8734 / 2e0e1f0 incident.

## Open questions

1. Does Layer 2 alone (without Layer 1) produce regression on b837? The
   probe in this session always combined them. Need a clean Layer 2-only
   measurement.
2. Are there any baseline docs (not fn-using) where Layer 2 changes
   wrap behavior? Layer 2's `.max(0.0)` clamp is purely the firstLine
   sign-handling — should affect any charGrid + positive-firstLine doc.
3. What is Word's actual algorithm for charGrid + positive firstLine?
   The COM "ignore indent" comment in mod.rs:3110 cites a different
   doc (data_guideline P13). Is there a flag/property that switches
   Word between "ignore" and "apply"?
