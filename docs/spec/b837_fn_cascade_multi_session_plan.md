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

### Layer 2 — charGrid firstLineIndent for POSITIVE indent (multi-step, NOT 1 LOC)

**Original (session 38c) hypothesis**: 1-line patch at `mod.rs:3231`
(`first_line_indent.max(0.0)`) fixes b837 PARA 49 wrap.

**Session N+1 (2026-04-26) RUNTIME VERIFICATION RESULT**: the 1-line patch
**does fire** (probe-confirmed: `effective_first_indent=12.0 charGrid=true`)
but PARA 49 still renders 37 chars on 1 line — wrap behavior unchanged.

**Why the 1-line patch is insufficient**:
1. The 1-line patch correctly increases line-1 wrap budget consumption by 12pt
   (effective_first_indent passed to break_into_lines).
2. At char 37 ("。"), overflow_tw = ~64 → break logic at mod.rs:4486 fires.
3. **BUT** `kinsoku::is_hangable_punct('。') = true` AND `next_ch = None`
   → `can_hang = true` → "。" pushed to current_line as last fragment,
   THEN line break (burasagari rule). Result: line 1 has 37 chars (with
   "。" hanging past margin), line 2 empty.
4. Stage 2 revert (mod.rs:4660-4685) sees `natural_total_width 441.2pt ≤
   available_width 441.2pt` → demand=0 → full revert → all char widths
   back to natural. Renders 37 chars at full natural widths spanning
   x=106.90 → 548.12 (past right margin).

**Layer 2 actual fix is multi-step** — needs ALL of these to make wrap match
Word's char-34 break point:

#### Layer 2a: charGrid available_width formula (HYPOTHESIS — needs COM)

**Hypothesis**: Word's charGrid line-1 budget is
`(charsPerLine - leftChars - firstLineChars) * pitch`, NOT Oxi's twip-based
`(total_cells - (indent_cells - 1)) * pitch`.

For PARA 49: charsPerLine=43, leftChars=2, firstLineChars=1 →
- Hypothesis budget: (43 - 2 - 1) × 10.547 = **421.88pt**
- Oxi current: (43 - 1) × 10.547 = 442.97pt
- Word effective (back-derived from char-34 break): ~408-417pt

**COM investigation needed**: build minimal repros with controlled
(charsLine, leftChars, firstLineChars) tuples and measure Word's actual
break point. Must validate on ≥3 distinct paragraphs before patching.

#### Layer 2b: burasagari rule for "。" with positive firstLineIndent

**Hypothesis**: Word does NOT apply burasagari to "。" when the paragraph
has positive firstLineIndent + the line could break earlier without overflow.
Oxi unconditionally hangs "。" via `is_hangable_punct`.

**COM investigation needed**: examine multiple paragraphs where Word breaks
mid-paragraph without hanging "。". Compare paragraphs WITH positive
firstLine vs WITHOUT to see if burasagari trigger differs.

#### Layer 2c: Stage 2 revert honors first_line_indent

**Hypothesis**: when computing `demand = natural_total_width - available_width`,
line 0 should subtract `first_line_indent` from available. Currently the
revert un-compresses any line that fits naturally, ignoring that first line
has reduced budget.

**Patch shape** (verified to compile, no runtime effect alone in this case
because hang already fired):
```rust
let effective_avail = if li == 0 {
    (available_width - first_line_indent).max(0.0)
} else { available_width };
let demand = (line.natural_total_width - effective_avail).max(0.0);
```

**Status**: Layer 2c is necessary but not sufficient. Must pair with Layer
2a (and possibly 2b) to make the wrap fire at char 35 BEFORE the hang
opportunity at char 37.

#### Why all three sub-layers may be needed together

If Layer 2a tightens budget to e.g. 421.88pt:
- At char 35: current_width = 0 + 34×12 = 408 (line 0, no first_indent in
  charGrid path). 408 + 12 = 420 < 421.88 → no overflow.
- At char 36: 420 + 12 = 432 > 421.88 → overflow_tw = 10.12 × 20 = 202.
  202 > 50 → no absorb → break logic fires.
- "い" at position 35 (0-indexed): is_hangable_punct? "い" hiragana → no.
  → not can_hang → goes to oikomi (push back) path.
- Oikomi pops to find non-prohibited break boundary. Should produce wrap
  after char 34 (Word-correct).

So Layer 2a alone may suffice for this specific case. But other paragraphs
in the corpus may have hangable punct earlier in the line that triggers
burasagari before the wrap budget is exhausted, requiring Layer 2b/2c.

**Action**: do not implement any of Layer 2a/2b/2c without ≥3-doc COM
verification first. Each sub-layer has wide blast radius (charGrid path
affects ~30 baseline docs).

**SSIM impact when applied with Layer 1** (REPLACED — earlier session's
"-0.0911 → -0.0776" was based on the 1-line patch which doesn't actually
change wrap. Real impact requires implementing Layer 2a/2b/2c then
re-measuring.)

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

The earlier probe applied Layer 1 + 1-line Layer 2 and got net -0.0776 (but
that 1-line Layer 2 was insufficient as Session N+1 verified — see Layer 2
section above). After Layer 2 is properly redesigned (2a/2b/2c), re-test:
- Layer 2 alone (no Layer 1): does the corrected wrap propagate fewer
  cascade differences than Layer 1 alone?
- Layer 1 alone vs Layer 2 alone: which lifts more pages closer to Word?
- Layer 1 + Layer 2 (correct): does pairing reduce the -0.0911 regression?

### Other docs that might benefit

If we add fn-using baseline docs, Layer 1 may produce per-doc changes.
Validate that Layer 1's "no-op for non-fn docs" property still holds as
the baseline grows.

## Sequencing (revised after Session N+1 finding)

### Session N (DONE 2026-04-26, commit 949db28)

- ✅ Searched corpus for fn-using docs (only b837 baseline, 1/184).
- ✅ Authored FN_CASCADE_A/B/C minimal repros via direct OOXML.
- ✅ COM-measured + saved `word_com_measurements.json`.

Remaining open: extend baseline to 179-180 docs by running
`pipeline.baseline` on FN_CASCADE_A/B/C (deferred — depends on Layer 2
redesign because cascade-test SSIM measurements need Layer 1+2 working).

### Session N+1 (DONE 2026-04-26, no commit)

- ✅ Applied Layer 1 + 1-line Layer 2 on probe.
- ✅ Verified Layer 2 fires (OXI_LAYER2_PROBE).
- ❌ FALSIFIED: 1-line Layer 2 insufficient — burasagari hangs "。" on
  line 1, all 37 chars stay on line 1 anyway.
- ✅ Probe-attempt Layer 2c (Stage 2 indent) — also insufficient alone.
- ✅ Reverted to clean state (no commit).

### Session N+2 (NEXT): Layer 2 sub-layer COM investigation

**Goal**: pin down Word's actual charGrid + indent algorithm. Without
this, Layer 2a/2b/2c can't be designed accurately.

- Build 5-10 minimal repros varying:
  - charsPerLine (32, 36, 40, 43)
  - leftChars (0, 1, 2, 3) and left twips
  - firstLineChars (0, 1, 2) and firstLine twips
  - paragraph length (just-fits-1-line, just-overflows-1-line, 2 lines)
  - end-of-paragraph char (CJK, "。", "」", Latin)
- COM-measure exact wrap point (per-char Information(10) line number) for
  each. Tabulate Word's effective budget per (leftChars, firstLineChars).
- Compare to Oxi's `(total_cells - (indent_cells - 1)) * pitch` formula.
- Decide: is the formula correct but burasagari rule needs fix? Or is
  formula wrong (Layer 2a)? Or both?
- Document conclusion with ≥3 confirming cases. Append to plan.

### Session N+3: Layer 2 implementation + verification

- Implement the (now-correct) Layer 2 patch (could be 2a, 2b, or 2c, or
  combination).
- Verify on b837 PARA 49 wraps to 2 lines via clean rebuild + layout JSON.
- Verify d77a hanging-indent docs unchanged (sanity).
- Verify ≥3 charGrid+positive-firstLine docs in baseline don't regress.
- Net Δ on b837 alone: should reduce the -0.0911 cascade, ideally toward 0.

### Session N+4: Layer 3 design

- Apply Layer 1 + Layer 2 (now correct) to a probe branch.
- Generate per-line y diffs vs Word for b837 p.5 and p.7 (the cascade-
  regressed pages) AND for FN_CASCADE_A/B/C.
- Identify the dominant per-line drift mechanism (one of the hypotheses
  in the Layer 3 section, or new).
- Design Layer 3 patch.

### Session N+5: Layer 3 implementation + final ship

- Implement Layer 3 patch.
- Full GDI + WASM rebuild + verify on full baseline (179-180 docs).
- Confirm bottom-5 floor improves (or at minimum: no regression).
- Confirm net Δ > 0 strict.
- Commit Layer 1 + Layer 2 + Layer 3 as a SINGLE consistency-merge ship,
  with all three layers' evidence in the commit message.

### Sessions N+6+: Tune / extend

- Add Layer 3 minor improvements as separate confidence-merges.
- Refresh memory entries that built on the 30/34/37/35 sequence.
- Possibly extend baseline to include FN_CASCADE_A/B/C (deferred from N).

## Success criteria

The multi-session work is complete when:
- bottom-5 floor strictly improves (3.2645 → 3.30+ likely)
- b837 worst page p.6 = 0.6449 lifts above 0.70+
- All three layers ship in a single commit with full Path D / Path B
  evidence
- The fix is verified to be no-op on non-fn-using docs (preserves the
  Layer 1 invariant)

## Failure modes / abort conditions

- If Session N+2 (Layer 2 sub-layer COM) reveals that Word's algorithm
  varies per-paragraph (no single charGrid+indent rule covers all cases):
  consider per-paragraph heuristic, but accept that this means Layer 2
  cannot ship as a single rule.
- If Layer 3 investigation reveals that the per-line drift is NOT
  recoverable (e.g., requires GDI font metrics changes that affect 100+
  docs): consider keeping b837 as a known-bad doc and pursuing Layer
  1+2 with a Path B "we accept the regression on b837 because the fix
  is correct, regression is per-line drift not yet tractable".
- If baseline expansion reveals NEW fn cascade patterns not covered by
  Layer 1+2: extend the design before shipping.
- If session N+3 verify shows regressions outside b837: revert and
  diagnose. The Layer 1 "no-op for non-fn docs" property is mathematical
  but the broader baseline might find a violation case (e.g., Layer 2
  changes affect ANY charGrid+positive-firstLine doc, not just b837).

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
