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

**Three render paths exist** — all must be rebuilt when source changes:
- **WASM** (`crates/oxi-wasm/pkg/`) — used by browser editor at `web/`
- **Native GDI renderer** (`tools/oxi-gdi-renderer/target/release/`) — used by
  `measure_pagination_oxi.py` and as fallback when `OXI_USE_GDI=1`
- **Native DWrite renderer** (`tools/oxi-dwrite-renderer/target/release/`) —
  **DEFAULT for `pipeline.verify`** since Session 50 (commit 04cc22d).
  DirectWrite matches Word's text engine glyph metrics

`wasm-pack build` does NOT rebuild either native renderer. Skipping a rebuild
causes verify to run with a stale pre-patch binary — pre-patch output is
compared to pre-patch baseline, producing false-positive ~0 net Δ even when
the patch has large impact. **2026-04-26 incident**: e4b8734 shipped with
claimed +0.0006 net Δ; rebuild revealed -0.0911 actual; reverted via 2e0e1f0.
**2026-05-07 incident**: Session 56 first Finding 3 verify run reported "0
improved 0 regressed" because DWrite was stale (cargo build in oxi-gdi-renderer
dir does NOT trigger oxi-dwrite-renderer rebuild). Always rebuild **BOTH**
GDI and DWrite before pipeline.verify.

## Ra: Autonomous Word Specification Analysis Loop

At the start of each session, check the current state and continue autonomous specification analysis.

### State Management
- Specification: `docs/spec/word_layout_spec_ra.md`
- Measurement data: `pipeline_data/ra_manual_measurements.json`
- SSIM baseline: `pipeline_data/ssim_baseline.json` (always tracked, gated only at Phase 3)
- Pagination baseline: `pipeline_data/pagination_diff/_summary.json` (Phase 1 sentinel, not gated in Phase 2)
- Element-IoU baseline: `pipeline_data/element_iou_diff/_summary.json` (Phase 2 gate)
- Methodology: `memory/methodology_phase_based.md` (2026-04-28 redesign rationale)

### Current Phase
**Phase 3 (started 2026-05-30, S453, by user decision)** — primary gate
is **SSIM mean ≥ 0.99 + bottom-N floor** (see Merge gate Phase 3 below).

**Why Phase 3 now (not waiting for IoU ≥ 0.99):** Phase 2 plateaued at
mean_iou ≈ 0.9692 and the formal IoU ≥ 0.99 entry criterion was NEVER
met. Session S446-S452 demonstrated WHY it is structurally unreachable:
the Phase-2 gate (`element_iou_diff.py`) (a) subtracts a per-cohort
MEDIAN dy, so any uniform per-doc/per-table offset is ABSORBED = costs
zero IoU (S387/S447), and (b) derives table-cell heights as
gap-to-next-paragraph, inflating them, so a real 2-3pt vertical error on
a 17pt cell is MASKED (S448). I.e. element_iou cannot reward the real
remaining visual fixes (the uniform table-top offset is REAL — SSIM
0.78-0.85 on table pages, S385/S450/S451 — yet Phase-2-invisible). SSIM
is the pixel ground truth that DOES see them. So the gate is switched to
SSIM. The genuinely-new `tools/metrics/cell_iou_v2.py` (median-free,
structural, raw+robust) is the auxiliary diagnostic that localizes the
real per-doc/per-page offsets the old gate hid.

**Phase 3 entry baseline (2026-05-30, pre-fix):** SSIM per-PAGE mean
**0.8829**, per-DOC mean **0.9235**. **After the first Phase-3 ship (S453
cell-glyph +1.5, a8e5981e): per-PAGE 0.8862** (`ssim_baseline.json`
refreshed clean, committed e6050ef9 — this is the current Phase-3 gate
reference). Bottom docs: 1ec1
0.627 (1pg, smallest pin-fix target), b35 0.675, b837 0.698, 683f 0.714,
d77a 0.718, 15076 0.728, 0e7a 0.730. Worst pages: 0e7a p2 0.535 / p7
0.567 / p6 0.575, 683f p2 0.581, d77a p9 0.622.

**Sentinels (must not regress):** Phase 1 pagination 54/55, Phase 2
element-IoU mean 0.9692. Phase 3 stop condition: SSIM mean ≥ 0.99, OR
explicit user judgment that the remaining gap is not worth the cost.
Phase-3 caveat: pagination is 54/55 (not 100%) and IoU is 0.9692 (not
≥0.99), so SSIM bottom-N may carry some residual position noise — prefer
docs whose pagination PASSES when picking bottom-N targets.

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
   - `cd tools/oxi-dwrite-renderer && cargo build --release` — **REQUIRED**
     (DEFAULT renderer for pipeline.verify since Session 50)
   - `cd tools/oxi-gdi-renderer && cargo build --release` — **REQUIRED**
     (used by measure_pagination_oxi.py for Phase 1 gate; also OXI_USE_GDI=1 fallback)
   - `cd crates/oxi-wasm && wasm-pack build --target web --release` + copy
     `pkg/{oxi_wasm.js,oxi_wasm_bg.wasm,*.d.ts}` to `web/` — only if also testing
     browser editor; verify pipeline does NOT use WASM
   - `rm -rf pipeline_data/oxi_png/<doc_id>/` for each affected doc (stale PNGs)
   - `rm pipeline_data/pagination_oxi/<doc_id>.json` for each affected doc
   - DML cache regen if structure changed
   Skipping a rebuild → verify uses stale binary → pre-patch output compared
   to pre-patch baseline → false ~0 net Δ. See e4b8734 / 2e0e1f0 2026-04-26
   incident (GDI). 2026-05-07 incident (DWrite): Session 56 first Finding 3
   verify reported false "0 changes" because DWrite binary was stale (cargo
   in gdi-renderer dir does NOT rebuild dwrite-renderer). Always rebuild
   BOTH. Stale caches = fake SSIM (see baseline-drift)
8. **Primary verification depends on current phase** (see Merge gate below):
   - Phase 1: pagination diff via `tools/metrics/pagination_diff.py` on baseline
   - Phase 2: element IoU diff via `tools/metrics/dml_diff.py` (extended)
   - Phase 3: Word EMF vs Oxi GDI pixel diff (SSIM) via `pipeline.verify`
   SSIM is **always tracked** as a regression sentinel even when not the
   primary gate. DML diff is **secondary diagnostic** for narrowing down
   *which block* differs (Information(6) is line-box top, not glyph top —
   DML |dy| does not validate `text_y_offset` and can mask real pixel
   regressions, so it is not a gate)
9. **Merge gate — phase-based** (2026-04-28 redesigned, replaces former Path A/B/C/D):

   The gate is phase-based. SSIM=1.0 remains the long-term goal — it is
   the gate again at Phase 3 — but during Phase 1-2 it is tracked, not
   gated. See `memory/methodology_phase_based.md` for the full rationale
   (R28-R34 documented why SSIM single-gate cannot move past the cascade
   plateau: 1 page-break bug → 47 low-SSIM pages → impossible to move
   bottom-N floor without fixing root, but gate blocks the root fix
   because intermediate pages don't all improve simultaneously).

   **Phase 1 (current, started 2026-04-28) — Primary gate: pagination correctness**
   - Per doc, pass = (Word page N's paragraph set ⊇ Oxi page N's set, for all N).
     Per-paragraph text-prefix matching, page_delta = oxi_page - word_page,
     pass = all matched paragraphs have page_delta == 0.
   - Tools: `tools/metrics/measure_pagination_word.py` (Word COM,
     per-paragraph page index with R30 collapsed-start fix) →
     `measure_pagination_oxi.py` (drives `--dump-layout` per doc) →
     `pagination_diff.py` (cross-join, per-doc pass/fail + cross-doc
     pass_rate / mean_score).
   - Merge if `n_pass` strictly increases, OR `n_pass` equal AND no
     individual doc transitions PASS → FAIL.
   - SSIM mean / bottom-N is **tracked every commit** but not gated.
     Regression in SSIM mean > 0.005 requires review (catches genuine
     quality regressions that pagination might miss).
   - Phase 1 → Phase 2 transition: pagination pass_rate ≥ 95% sustained
     5+ commits.

   **Phase 2 — Primary gate: element IoU mean ≥ 0.99** (activates after Phase 1)
   - Per element (text block, image, table cell border), compute Word vs
     Oxi bbox IoU. Tool: extend `dml_diff.py` with per-element IoU output.
   - Merge if mean IoU strictly increases AND pagination pass_rate doesn't
     regress AND SSIM mean doesn't drop > 0.005.
   - Phase 2 → Phase 3 transition: IoU mean ≥ 0.99 sustained 5+ commits.

   **Phase 3 — Primary gate: SSIM mean ≥ 0.99 + bottom-N floor** (former Path A reactivated)
   - The old SSIM bottom-N rule reactivates: N=3 if pre-fix bottom-3 sum
     ≤ 1.5 else N=5; merge if post-fix bottom-N sum strictly increases.
   - This works in Phase 3 because cascade is gone (pagination 100%) and
     positions match (IoU ≥ 0.99), so bottom-N is no longer cascade-distorted.
   - Phase 3 stop condition: SSIM mean ≥ 0.99, OR explicit user judgment
     that remaining gap is not worth the cost.

   **Independent metrics (parallel, not phase-gated)**:
   - Round-trip preservation (open → save → reopen, IR equality)
   - Crash-free open rate on the baseline
   - OOXML feature coverage. Phase C features (Ruby, vertical writing,
     OMML) graduate here from former Path B: ship when COM-confirmed
     correct on ≥3 docs + minimal repro, regardless of phase gate impact.
     Tag commit `[coverage]` with COM evidence.

   Why phase-based: SSIM=1.0 is an outcome, not a signal. Pagination/IoU
   are signals (cause-attributable). Optimizing signals → outcome follows.
   The former Path A/B/C/D existed because SSIM single gate had blind
   spots that each Path tried to patch; phase-based gate makes those
   Paths obsolete.

10. If an EXCEPTION must be carved out for a doc → the original spec is **wrong**,
    not incomplete. Re-derive it from a richer input space (PANOSE, proportional
    flag, per-context wrap rule, etc.) before re-implementing. Do not stack exceptions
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
- **cell para spacing collapse S427 (2026-05-29)**: adjacent paragraphs INSIDE a table cell collapse sa(prev)+sb(cur) to max(sa,sb), mirroring the body path. COM-confirmed: 29dc6e tbl1 r2c2 (two empty paras sa=sb=4.35pt exact-12) para gap=16.5pt=line+max NOT 20.7=line+sum; minimal repro R1/R2/R3 (asymmetric sb/sa) all = line+max. Default ON, opt-out OXI_S427_DISABLE. Applied consistently in 3 places (row-height pre-pass, content placement, estimate_table_row_natural_h). Phase 2 mean_iou 0.9651→0.9688; 5 docs up (29dc6e +0.097, a1d6e4 +0.042, 6514f2 +0.035, d4d126 +0.030, de6e32 +0.005), 0 regress; Phase 1 54/55 unchanged; lib 142/0/6
- **Remaining improvements**: table Y start position, charGrid文字詰め, table cell floating shapes, textbox charGrid, 1ec overflow

### Measurement Template
Correct method for measuring line height is "Y coordinate difference between 2 paragraphs":
```python
y1 = doc.Paragraphs(1).Range.Information(6)  # wdVerticalPositionRelativeToPage
y2 = doc.Paragraphs(2).Range.Information(6)
gap = y2 - y1  # = line_height + spacing
```
`Format.LineSpacing` returns the setting value only, not the actual rendered height.

### Phase-Driven Improvement Loop (Revised 2026-04-28)

The improvement loop is gated by the current phase's primary metric (see
"Merge gate" above). SSIM remains the long-term goal but is the gate
only at Phase 3. SSIM is always tracked as a regression sentinel.

**Tools by phase:**
- Phase 1 (pagination): `tools/metrics/measure_pagination_word.py`,
  `measure_pagination_oxi.py`, `pagination_diff.py`. Output:
  `pipeline_data/pagination_diff/_summary.json`
- Phase 2 (element IoU): `tools/metrics/dml_diff.py` (extend with per-element IoU)
- Phase 3 (SSIM): `pipeline.verify` (Word EMF vs Oxi GDI pixel diff),
  `tools/oxi-gdi-renderer/` (Oxi-side renderer). Word EMF path:
  CopyAsPicture → PlayEnhMetaFile (see ssim_progress)
- Always-on: SSIM tracking via `pipeline.verify` (runs every phase, gated only at Phase 3)
- Diagnostic: `tools/metrics/dml_diff.py` for block-level localization
  (do not use DML |dy| as a gate — Information(6) caveat),
  `tools/metrics/word_dml_extract.py` for Word COM position cache
  (regenerate whenever layout shape changes)

**Loop:**
1. Pick a doc that fails the current phase's gate (Phase 1: pagination
   FAIL; Phase 2: low IoU; Phase 3: low SSIM bottom-N)
2. Author a **minimal repro** that isolates the suspected spec
3. COM-measure the repro on ≥3 variants → spec hypothesis
4. Implement
5. Rebuild **BOTH** `tools/oxi-dwrite-renderer/` (default for pipeline.verify
   since Session 50) AND `tools/oxi-gdi-renderer/` (used by measure_pagination_oxi.py)
   + clear `pipeline_data/oxi_png/<doc_id>/` AND
   `pipeline_data/pagination_oxi/<doc_id>.json` for affected docs.
   Cargo build in one renderer's dir does NOT rebuild the other (2026-05-07
   incident: Session 56 first Finding 3 verify reported false "0 changes")
6. Verify on the repro: must match Word for the suspected spec. If not,
   spec is wrong — re-derive from richer input space
7. Run the current phase's gate tool on the full baseline
8. Apply phase-based merge gate (see "Merge gate" above)
9. Commit when gate passes; revert if it doesn't

### Critical Rules
- No DLL disassembly. Black-box COM measurement is preferred. Reading
  open-source reference implementations (LibreOffice
  `sw/source/core/layout/`, etc.) is permitted as accelerator (added 2026-04-28
  with phase-based gate redesign — old "COM only" rule was too restrictive given
  the open-ended spec space)
- Never implement from speculation. Confirm values via COM measurement
  (or via reference implementation reading) before changing layout code
- **Phase-based merge gate** (2026-04-28, replaces former Path A/B/C/D):
  Phase 1 = pagination correctness, Phase 2 = element IoU mean ≥ 0.99,
  Phase 3 = SSIM mean ≥ 0.99 + bottom-N floor. Use the gate for the
  current phase. SSIM is **always tracked** as regression sentinel but
  not always the gate. SSIM=1.0 remains the long-term goal (Phase 3).
  See `memory/methodology_phase_based.md` for context
- **3-doc + minimal-repro rule**: a spec is "hypothesis" until 3 distinct
  real docs AND a self-authored minimal repro all agree. Single-doc →
  never confirmed
- **No EXCEPTION stacking**: if a confirmed spec needs a per-font /
  per-doc / per-context carve-out, the spec itself is wrong. Re-derive
  from a richer input space (R33 41-page regression incident showed
  single-context derivation is insufficient — measure across all
  relevant contexts before claiming a rule)
- **Verify hygiene** (2026-04-26 expanded after e4b8734; 2026-05-07 expanded
  again after Session 56 Finding 3 stale-DWrite incident):
  rebuild **BOTH** `tools/oxi-dwrite-renderer/` (DEFAULT renderer for
  `pipeline.verify` since Session 50, commit 04cc22d) AND
  `tools/oxi-gdi-renderer/` (used by `measure_pagination_oxi.py` for Phase 1
  gate; also `OXI_USE_GDI=1` fallback) AND delete
  `pipeline_data/oxi_png/<doc_id>/` AND
  `pipeline_data/pagination_oxi/<doc_id>.json` for affected docs before
  every verify run. WASM rebuild alone is INSUFFICIENT — it only updates
  the browser editor, not the verify pipeline. **Cargo build in one renderer
  directory does NOT rebuild the other crate** (this caused Session 56's
  first Finding 3 verify run to report false "0 changes" — DWrite binary
  was May 5, predating Track A + Finding 2). Stale GDI binary or stale
  DWrite binary or stale caches = fake metrics. DML cache must also regen
  when shapes change
- **Information(3/5/6) needs collapsed start range** (R30 fix): for
  per-paragraph page/X/Y measurements, use
  `doc.Range(rng.Start, rng.Start).Information(N)`, not `rng.Information(N)`
  directly. The latter returns the active-end position, which lands on
  the *next* page for paragraphs whose trailing range marker overflows
- **Information(6) is not glyph top**: do not use DML |dy| as a merge gate.
  Pagination diff (Phase 1) and pixel diff (Phase 3) are the ground truths
  for their respective phases

### No Excuses by Design (revised 2026-04-28)

Ra was originally built on the premise that there are no valid excuses
for layout differences. Some founding axioms turned out to be empirically
falsified across Sessions 38-45 (R21 plateau, R30 measurement bug,
R31-R32 hypothesis chain falsified, R33 41-page regression). The revised
premise keeps what survived empirical pressure and discards what didn't.

**What remains (empirically validated)**:
- Word's layout is **deterministic** — same input always produces the
  same output. This is the basis for empirical reverse engineering
- Hypotheses must be **falsifiable via COM measurement or pixel diff**.
  Speculation is not a basis for layout changes
- Word output is ground truth for the **fidelity goal** (matching Word's
  render). OOXML spec is ground truth for the **correctness goal**
  (parser, IR semantics). These can disagree (undocumented Word quirks);
  fidelity wins for rendering, correctness wins for parser/IR

**What was removed (empirically falsified)**:
- ~~"Every value is measurable via COM API"~~ — Information(3/5/6) returns
  active-end position, not start, for multi-page paragraphs (R30). Many
  internal Word decisions (font cascade thresholds, per-context wrap
  rules) are not directly observable
- ~~"Specifications are finite. Measurement results are permanent assets"~~
  — confirmed specs repeatedly require exception, forcing re-derivation
  from richer input space (PANOSE → szCs chain → per-context wrap rules).
  Spec space is open-ended
- ~~"Fixing one specification gap improves multiple documents simultaneously
  (convergent structure)"~~ — R21 plateau showed bottom-5 docs require
  multi-week refactor each. R33 showed a "minimal-case spec-correct" fix
  regressed 41 pages. Convergence is not free
- ~~"Not 'cannot do' but 'not yet done'"~~ — some gaps require more
  investment than they return. Phase 3 stop condition explicitly allows
  user judgment that "remaining gap is not worth the cost"

## License

MIT. All third-party crate licenses must be MIT-compatible.
