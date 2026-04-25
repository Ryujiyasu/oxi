# Oxi Development Guide

## Project Overview

Oxi is an OSS document processing suite built with Rust + WebAssembly.
The goal is to parse, render, and eventually edit .docx / .xlsx / .pptx files natively in the browser.

## Architecture

- **oxi-common**: Shared OOXML utilities (ZIP, XML, relationships)
- **oxidocs-core**: .docx engine — parser, IR, layout, font metrics
- **oxicells-core**: .xlsx engine — parser, IR
- **oxislides-core**: .pptx engine — parser, IR
- **oxi-wasm**: WebAssembly bindings via wasm-bindgen
- **web/**: Vanilla JS + Canvas editor

## IR Design Principles

The Intermediate Representation (IR) must be language-agnostic and NOT depend on Word-specific internals.
Structure: Document → Page → Block (Paragraph | Table | Image) → Run

## Font Metrics

Font files are NEVER committed to the repository. Only pre-computed metrics tables are included.
Metrics are measured on GitHub Actions Windows runners and stored as data tables.

## Japanese Typography (Kinsoku)

Priority order:
1. Kinsoku processing (line-start/line-end prohibited characters)
2. Character spacing (justification)
3. Ruby (furigana)
4. Vertical writing (basics only)

Reference: JIS X 4051

## Testing

- Golden tests: render .docx with Oxi, compare pixel-by-pixel against Word screenshots
- Test fixtures go in tests/fixtures/
- CI: `cargo test`, `cargo clippy`, `wasm-pack build`

## Build Commands

```bash
cargo build                          # Build all
cargo test                           # Run tests
cargo clippy                         # Lint
cd crates/oxi-wasm && wasm-pack build --target web  # Wasm build (browser editor)
cd tools/oxi-gdi-renderer && cargo build --release  # GDI renderer (verify pipeline)
```

**Two render paths exist** — both must be rebuilt when source changes:
- **WASM** (`crates/oxi-wasm/pkg/`) — used by browser editor at `web/`
- **Native GDI renderer** (`tools/oxi-gdi-renderer/target/release/`) — used by
  `pipeline.oxi_renderer` for SSIM verification (TextOutW pixel-accurate)

`wasm-pack build` does NOT rebuild the GDI renderer. Skipping the GDI rebuild
causes verify to run with a stale pre-patch binary — pre-patch output is
compared to pre-patch baseline, producing false-positive ~0 net Δ even when
the patch has large impact. **2026-04-26 incident**: e4b8734 shipped with
claimed +0.0006 net Δ; rebuild revealed -0.0911 actual; reverted via 2e0e1f0.

## Ra: Autonomous Word Specification Analysis Loop

At the start of each session, check the current state and continue autonomous specification analysis.

### State Management
- Specification: `docs/spec/word_layout_spec_ra.md`
- Measurement data: `pipeline_data/ra_manual_measurements.json`
- SSIM baseline: `pipeline_data/ssim_baseline.json`

### Autonomous Loop Procedure (Tightened 2026-04-09)
1. Read `docs/spec/word_layout_spec_ra.md`, identify unresolved questions
2. Select the highest-impact unresolved question
3. Create Python COM measurement script in `tools/metrics/`
4. Execute on **≥3 distinct documents** + **a minimal repro doc you author yourself**
   that isolates only the spec under test. Append all results to
   `pipeline_data/ra_manual_measurements.json`
5. Analyze. Spec moves to **"hypothesis"** until 3+ docs + minimal repro all agree.
   Only then promote to **"confirmed"**. Single-doc observations are NEVER confirmed
6. Implement confirmed specifications in Rust
7. **Rebuild EVERYTHING that pipeline.verify uses**:
   - `cd tools/oxi-gdi-renderer && cargo build --release` — **REQUIRED** (verify pipeline binary)
   - `cd crates/oxi-wasm && wasm-pack build --target web --release` + copy
     `pkg/{oxi_wasm.js,oxi_wasm_bg.wasm,*.d.ts}` to `web/` — only if also testing
     browser editor; verify pipeline does NOT use WASM
   - `rm -rf pipeline_data/oxi_png/<doc_id>/` for each affected doc (stale PNGs)
   - DML cache regen if structure changed
   Skipping the GDI rebuild → verify uses stale binary → pre-patch output
   compared to pre-patch baseline → false ~0 net Δ. See e4b8734 / 2e0e1f0
   2026-04-26 incident. Stale caches = fake SSIM (see baseline-drift)
8. **Primary verification**: Word EMF vs Oxi GDI pixel diff via `pipeline.verify`
   on the full baseline. DML diff is **secondary only** (Information(6) is line-box
   top, not glyph top — see com-info6-caveat)
9. **Merge gate — two paths** (2026-04-18 updated):

   **Path A — Bottom-N floor (primary, SSIM-driven)**:
   - Compute `pre_b3 = sum of 3 lowest min(SSIM) per doc` from pre-fix baseline
   - Phase 1 (`pre_b3 ≤ 1.5`): N=3. Merge if post-fix bottom-3 sum > pre_b3
   - Phase 2 (`pre_b3 > 1.5`): N=5. Merge if post-fix bottom-5 sum > pre-fix bottom-5 sum
   - Phase切替は不可逆。rank ≥(N+1) は無視。Averages and net Δ are NOT the gate

   **Path B — Confidence merge (secondary, correctness-driven)**:
   For fixes that are *known correct* but don't yet show SSIM gain (e.g., Ruby,
   vertical writing, features affecting few docs in the baseline).
   ALL conditions required:
   - COM-measured on ≥3 distinct docs + self-authored minimal repro
   - Spec reference cited (ECMA-376 §X, JIS X 4051 §Y, or explicit "undocumented
     Word quirk" tag with COM evidence)
   - Bottom-N floor sum does NOT regress (equal is OK, strict decrease is NG)
   - Commit tagged `[confidence-merge]` in message, with evidence section:
     ```
     [confidence-merge] fix(layout): <what>

     Evidence:
     - COM: <doc list>
     - Minimal repro: <path>
     - Spec: <reference or 'undocumented quirk'>
     - Bottom-5: <pre> → <post>
     - Rationale: why this is correct regardless of immediate SSIM impact
     ```
   - Append to `RESEARCH_LOG.md` under a `## Confidence merges` section.

   Why Path B exists: Path A alone biases against Phase C features (Ruby,
   vertical, VML minor) that are specified but affect few baseline docs.
   Without Path B, correct spec implementations pile up unmerged. But the
   gate stays strict: no "I think this is right" without COM + 3 docs + repro.

   **Path D — Internal consistency merge (tertiary, unification-driven)** (2026-04-22 added):
   For fixes that unify two divergent Oxi code paths computing the same thing
   (e.g., estimate vs render line count, different wrap loops). This is NOT a
   claim about Word behavior — it is a claim about Oxi's own internal consistency.
   Because there is no Word-behavior claim, COM measurement is not required.
   ALL conditions required:
   - Demonstrate the divergence with concrete before/after evidence (e.g., "estimate
     produced N lines, render produced M lines for input X, N≠M")
   - Bottom-N floor sum does NOT regress (equal is OK, strict decrease is NG)
   - Net Δ > 0 strict (informational-only in Path A becomes load-bearing here —
     if unifying two paths causes net regression, the unification is wrong)
   - No single-page regression larger than the largest single-page improvement
     (bounds whack-a-mole volatility)
   - Commit tagged `[consistency-merge]` in message, with evidence section:
     ```
     [consistency-merge] fix(layout): <what>

     Divergence:
     - Path A (<where>): <what it computes / how>
     - Path B (<where>): <what it computes / how>
     - Example input: <concrete example showing the mismatch>

     Results:
     - Bottom-5: <pre> → <post>
     - Net Δ: <value>
     - Max improvement: <+value on doc p.N>
     - Max regression: <-value on doc p.N>
     - Improvements / regressions: <counts>

     Rationale: why unifying these paths is correct regardless of SSIM floor
     ```
   - Append to `RESEARCH_LOG.md` under a `## Consistency merges` section.

   Why Path D exists: Path A+B bias against correctness fixes that improve mid-tier
   pages without touching the bottom-5. Internal consistency bugs (two code paths
   disagreeing) are real bugs even when their impact lands off-floor. Path D lets
   those merge with equal-floor, while net Δ + bounded regression prevents
   "I think this is cleaner" refactors from sneaking through.

10. If an EXCEPTION must be carved out for a doc → the original spec is **wrong**,
    not incomplete. Re-derive it from a richer input space (PANOSE, proportional
    flag, etc.) before re-implementing. Do not stack exceptions
11. Return to step 1

### Domain Status (2026-03-28)
- **char_width**: Fallback implemented (MS UI Gothic). No effect on current test documents
- **page_break**: widow/orphan, keepNext/keepTogether implemented. Mid-paragraph page break fixed (net +0.041)
- **spacing**: Collapse (max(sa,sb)) implemented. net +0.71
- **line_height**: Table cell reset implemented. net +0.66
- **grid_snap**: Implemented
- **justify**: docDefaults jc=both inheritance fixed. Justify enabled for all documents
- **SSIM: 0.7496 → 0.8584** Baseline: 177 documents, 352 pages (GDI)
- **w:w text scale (2026-04-14)**: Parse + layout support for character width percentage (w:w val="80" = 80% width)
- **fontTable.xml (2026-04-14)**: Parse PANOSE, charset, family, pitch for font substitution strategy
- **bracketPair Bézier (2026-04-14)**: Curved bracket rendering with κ=0.5523 quarter-circle approximation
- **char_width (2026-03-30)**: Twips-based width calculation (round(advance*fontSize*20/UPM)/20). Matches Word line breaks
- **GDI width overrides**: 9 fonts with complete GDI width tables (1055KB)
- **GDI renderer**: Pipeline switched to oxi-gdi-renderer (TextOutW) for pixel-accurate comparison
- **DML diff tools**: word_dml_extract.py + dml_diff.py for structural layout comparison
- **margin fix (2026-04-10)**: Exact twip margins (removed round_10tw), empty para CJK font, hangingChars parse
- **is_fullwidth fix (2026-04-10)**: Added 7 Unicode blocks (Arrows, Math Operators, Letterlike Symbols, etc.) to CJK fullwidth table. Fixes → overlap
- **twip-priority indent (2026-04-10)**: When both twip and *Chars indent values exist, twip takes priority (pre-computed by Word)
- **LM2 offset fix (2026-04-13)**: Removed centering offset from cursor_y start (cursor starts at topMargin, centering via text_y_offset)
- **VML bracket (2026-04-13)**: VML shape type 185 (double bracket 〔〕) parsed and rendered
- **table x/border (2026-04-13)**: Table border x = margin-padding-border/2. Row height excludes inside-H border overhead
- **bottom margin fix (2026-04-13)**: Exact bottom margin (no 10tw round). Top margin rounds for content Y, bottom stays exact for page break limit
- **Multiple spacing CEIL (2026-04-13)**: LM0 multiple spacing cumulative round uses CEIL not ROUND (MS Mincho 10.5pt×1.15: 310.5tw→320→16.0pt)
- **empty para ppr_rpr (2026-04-14)**: Empty paragraph raw_spaced_tw uses ppr_rpr font (matching line_height_for_line_inner)
- **10tw char width (2026-04-14)**: Character widths rounded to 10tw (0.5pt) matching Word. COM-confirmed 13 font/size, 181 chars
- **cumul raw model (2026-04-14)**: Multiple spacing cumulative raw position model. COM-confirmed 8/9 positions
- **baseline_adjust disabled (2026-04-14)**: No per-fragment baseline shift. CJK and Latin digits share same Y
- **Remaining improvements**: table Y start position, charGrid文字詰め, table cell floating shapes, textbox charGrid, 1ec overflow

### Measurement Template
Correct method for measuring line height is "Y coordinate difference between 2 paragraphs":
```python
y1 = doc.Paragraphs(1).Range.Information(6)  # wdVerticalPositionRelativeToPage
y2 = doc.Paragraphs(2).Range.Information(6)
gap = y2 - y1  # = line_height + spacing
```
`Format.LineSpacing` returns the setting value only, not the actual rendered height.

### Pixel-Driven Improvement Loop (Revised 2026-04-09)

**Word EMF vs Oxi GDI pixel diff** is the primary improvement signal.
DML diff was the primary signal previously, but COM `Information(6)` returns
line-box top (not glyph top), so DML |dy| does not validate `text_y_offset` and
can mask real pixel regressions. DML diff is now **secondary** — useful for
narrowing down *which block* differs, not for confirming a fix.

**Tools:**
- `tools/oxi-gdi-renderer/` — GDI renderer (TextOutW) for Oxi side
- Word EMF path: CopyAsPicture → PlayEnhMetaFile (see ssim_progress)
- `pipeline.verify` — full-baseline pixel diff
- `tools/metrics/dml_diff.py` — secondary, block-level diagnosis only
- `tools/metrics/word_dml_extract.py` — Word COM position cache
  (regenerate whenever layout shape changes)

**Loop:**
1. Pick a single document where Oxi vs Word EMF differs
2. Author a **minimal repro** that isolates the suspected spec
3. COM-measure the repro on ≥3 variants → spec hypothesis
4. Implement
5. Rebuild WASM + clear `pipeline_data/oxi_png/`
6. Pixel diff the repro: must match Word EMF exactly. If not, spec is wrong
7. Run `pipeline.verify` on full baseline
8. **Bottom-N floor check**: per-doc min(page SSIMs), sort ascending.
   N=3 if pre-fix bottom-3 sum ≤ 1.5 else N=5. Merge if post-fix bottom-N sum
   > pre-fix bottom-N sum. Rank ≥(N+1) docs irrelevant
9. Commit when bottom-N sum rises; revert only if it falls or stays equal

### Critical Rules
- No DLL disassembly. Black-box measurement via COM API only
- Never implement from speculation. Always confirm values via COM measurement first
- **Bottom-N floor rule** (2026-04-16 FINAL, phase-based):
  N=3 in Phase 1 (pre-fix bottom-3 sum ≤ 1.5), N=5 in Phase 2 (>1.5).
  Merge if bottom-N sum strictly increases. Rank ≥(N+1) docs outside the gate.
  Phase 2 expansion to bottom-5 prevents whack-a-mole: rank 4-5 regressions
  no longer go silent and re-emerge as future bottom-3 targets
- **3-doc + minimal-repro rule**: a spec is "hypothesis" until 3 distinct real
  docs AND a self-authored minimal repro all agree. Single-doc → never confirmed
- **No EXCEPTION stacking**: if a confirmed spec needs a per-font / per-doc
  carve-out, the spec itself is wrong. Re-derive from a richer input space
- **Verify hygiene** (2026-04-26 expanded after e4b8734 false-positive):
  rebuild **`tools/oxi-gdi-renderer/`** (the binary `pipeline.verify` uses) AND
  delete `pipeline_data/oxi_png/<doc_id>/` for affected docs before every
  verify run. WASM rebuild alone is INSUFFICIENT — it only updates the
  browser editor, not the verify pipeline. Stale GDI binary or stale PNG
  cache = fake SSIM. DML cache must also regen when shapes change
- **Information(6) is not glyph top**: do not use DML |dy| as the merge gate.
  Pixel diff (Word EMF vs Oxi GDI) is the only ground truth

### No Excuses by Design
Ra is built on the premise that there are no valid excuses for layout differences.
- Word's layout is **deterministic** — same input always produces the same output
- Every value is **measurable via COM API** — Y coordinates, line heights, character widths, paragraph spacing
- Any difference = unimplemented specification = identifiable via COM measurement → fixable
- **Specifications are finite. Measurement results are permanent assets.** Once measured, never needs re-derivation
- Fixing one specification gap improves multiple documents simultaneously (convergent structure)
- Not "cannot do" but "not yet done" — purely a matter of measurement count and implementation time

## License

MIT. All third-party crate licenses must be MIT-compatible.
