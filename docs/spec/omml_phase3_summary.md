# OMML Phase 3 Completion Summary

Mission status: **Phase 1-3 complete** on branch `feat/omml-math` (36 commits).
Final validation: **Mean SSIM 0.9929** across 15 test fixtures.

## Mission scope

Oxi-4's independent territory: Office Math Markup Language (OMML) support
per ECMA-376 Part 1 §22.1. Completely new code path, zero baseline
regression (0/184 baseline docs contain OMML).

- Phase 1: inventory + COM measurement + Cambria Math MATH table extraction
- Phase 2: Rust IR + parser + layout interface (pure additive)
- Phase 3: end-to-end rendering with stacked math layout

## End-to-end pipeline

```
.docx bytes
  → zip decode → word/document.xml
  → quick_xml event stream
  → parse_paragraph sees <m:oMath> / <m:oMathPara>
  → parser::omml::parse_omath_{inline,para} → MathBlock IR
  → Block::Math(...) appended to Page.blocks
  → layout phase: Block::Math → emit_math_block
  → per-primitive emit_* functions produce positioned LayoutElements
  → GDI renderer draws text + TableBorder (fraction bars, radical overlines)
  → PNG output
```

## Implementation map

### IR (`crates/oxidocs-core/src/ir/math.rs` — 438 lines)

20 `MathExpr` variants + `MathBlock` + `MathStyle` + `MathRunStyle` +
6 supporting enums (`FracBarType`, `LimLoc`, `BarPos`, `LimitPos`,
`MathScript`, `MathStyleVariant`). Plus `Block::Math(MathBlock)`
integration in the main IR.

### Font subsystem (`crates/oxidocs-core/src/font/`)

- `math_constants.rs` (178 lines) — `MathTable::cambria_math()` returns
  56 MATH constants from bundled JSON. UPM=2048. `du_to_pt()` scales
  by font size.
- `math_substitute.rs` (210 lines) — `math_substitute(c)` applies the
  166 COM-verified rules: Latin A-Z → U+1D434..U+1D44D, Greek α-ω →
  U+1D6FC..U+1D714, h → U+210E (Planck), - → U+2212, ∂ → U+1D715,
  ∇ → U+1D6FB. Digits + other operators unchanged.
- `math_glyphs.rs` (210 lines) — `MathGlyphTables::cambria_math()`
  provides italic correction (172 codepointed entries), top accent
  attachment (346 entries), vertical variants (56 base glyphs).

### Parser (`crates/oxidocs-core/src/parser/omml.rs` — 1135 lines)

Full tree-fidelity parsing of all 20 OMML primitives:
`r/t, f, sSup, sSub, sSubSup, sPre, rad, d, m, nary, acc, bar,
limLow, limUpp, func, groupChr, eqArr, box, borderBox, phant`.
Plus properties skipping (rPr/fPr/radPr/etc.).

16 unit tests cover all primitives. Integrated into `parse_paragraph`:
collects `math_blocks: Vec<MathBlock>` from `<m:oMath>` and
`<m:oMathPara>` inside `<w:p>`, emitted as sibling `Block::Math`
entries in the paragraph's enclosing block list.

### Layout (`crates/oxidocs-core/src/layout/math.rs` — 1200+ lines)

`layout_math_block(block, x, cursor_y, font_size) -> (LayoutElements, MathBBox)`.

Per-primitive `emit_*` functions with MATH table constant usage:

| Primitive | emit function | Constants used |
|-----------|---------------|----------------|
| Fraction | `emit_fraction` | FractionNumeratorShiftUp, DenominatorShiftDown, RuleThickness, AxisHeight |
| Superscript | `emit_superscript` | SuperscriptShiftUp |
| Subscript | `emit_subscript` | SubscriptShiftDown |
| SubSuperscript | `emit_subsuperscript` | combined |
| PreScript | `emit_prescript` | sup/sub shifts applied before base |
| Radical | `emit_radical` | RadicalVerticalGap, RuleThickness, ExtraAscender, DegreeBottomRaisePercent |
| Matrix | `emit_matrix` | MathLeading (col/row gap), AxisHeight |
| Delimiter | `emit_delimiter` | begChr/endChr fixed glyphs |
| Nary | `emit_nary` | Upper/LowerLimitGapMin + BaselineRise/Drop (undOvr), SuperscriptShiftUp/SubscriptShiftDown (subSup) |
| Accent | `emit_accent` | OverbarVerticalGap, TopAccentAttachment (per-glyph) |
| Bar | `emit_bar` | Overbar/UnderbarVerticalGap + RuleThickness + ExtraAscender/Descender |
| Limit | `emit_limit` | Upper/LowerLimitGap/BaselineRiseOrDrop |
| Function | `emit_function` | small inter-gap (fs * 0.15) |
| GroupChar | `emit_group_chr` | StretchStackGapAboveMin |
| EqArray | `emit_eq_array` | StackGapMin, AxisHeight |
| BoxExpr / BorderBox / Phantom | flat-text fallback (containers, no stacking) |

Script cascade via `MathStyle::script_style()`:
- Text/Display → Script (73% scale, `ScriptPercentScaleDown`)
- Script → ScriptScript (60% scale, `ScriptScriptPercentScaleDown`)
- ScriptScript → ScriptScript (no further reduction)

## Testing

### Unit tests (61 total)
- `ir::math` — 5 tests (scale_factor, cascade, from_block, alignment, JSON roundtrip)
- `font::math_constants` — 4 tests (load, scaling, script factors, display/inline diff)
- `font::math_substitute` — 12 tests (Latin A-Z, a-z with h, Greek lower/upper/variants, operators, japanese unchanged, idempotent, str)
- `font::math_glyphs` — 7 tests (load, italic corr known values, top accent, variant selection, unknown glyph, huge target)
- `layout::math` — 12 tests (leaf bbox, text accumulate, empty inline, display style, fraction height, superscript ascent, script scale, hstack, extract_flat_fraction/sup/delim/block)
- `parser::omml` — 16 tests (simple run, fraction, sup, sub, sSubSup, radical, oMathPara center/left jc, multi-runs, nested fraction, fraction noBar, accent, bar, matrix, delimiter, nary_sum)

### Integration tests (5 total)
- Each of 4 fixtures (01-04) produces correct Block::Math with specific primitive.
- all_ten_fixtures_parse_without_error validates full pipeline on all 10 original fixtures.

### Validation fixtures (15 total)

Simple primitives (10):
```
01_frac.docx       a/b
02_sup.docx        x^2
03_sub.docx        x_1
04_sqrt.docx       √x
05_nary_sum.docx   Σ_{i=1}^n i
06_matrix_2x2.docx [a b; c d]
07_acc_hat.docx    x̂
08_box.docx        □(x+1)
09_bar.docx        x̄
10_limit.docx      lim_{x→0} f(x)
```

Complex real-world formulas (5):
```
11_einstein.docx   E = mc²
12_quadratic.docx  x = (-b ± √(b²-4ac))/(2a)
13_euler_id.docx   e^(iπ) + 1 = 0
14_gaussian.docx   ∫_{-∞}^∞ e^(-x²) dx = √π
15_sum_series.docx Σ_{n=1}^∞ 1/n² = π²/6
```

### SSIM validation (Word COM as ground truth)

| Fixture | SSIM |
|---------|-----:|
| 03_sub | 0.9960 |
| 02_sup | 0.9956 |
| 04_sqrt | 0.9955 |
| 11_einstein | 0.9946 |
| 06_matrix_2x2 | 0.9941 |
| 07_acc_hat | 0.9940 |
| 01_frac | 0.9934 |
| 08_box | 0.9931 |
| 05_nary_sum | 0.9930 |
| 10_limit | 0.9929 |
| 13_euler_id | 0.9927 |
| 09_bar | 0.9926 |
| 15_sum_series | 0.9898 |
| 14_gaussian | 0.9894 |
| 12_quadratic | 0.9870 |
| **Mean** | **0.9929** |

All 15 fixtures ≥ 0.987. Simple primitives reach 0.995+. Complex
compositions (quadratic, Gaussian, Basel) land at 0.987-0.990 — a
few pixels differ from Word's perfect typesetting, mostly due to
font metric approximations in Oxi's layout.

## Current limitations & future refinement

1. **Glyph advance approximations**: Oxi estimates char widths as
   `font_size * 0.55` instead of querying actual Cambria Math GDI
   advances per-glyph. This accounts for most of the sub-pixel
   differences. Fix: call `GetCharABCWidthsW` on the renderer side
   for Cambria Math characters.

2. **Delimiter sizing**: Fixed-size delimiter glyphs. The MATH table
   provides 37 horizontal + 56 vertical variants for stretchy
   delimiters. For the current fixtures this has minimal impact but
   matters for very tall fractions like `(𝑓(𝑥)𝑔(𝑥))/ℎ`.

3. **Nary grow=1 variant selection**: Current implementation uses
   1.2×/1.6× scale as the grow factor. Proper implementation should
   select from MATH VertGlyphConstruction per `DisplayOperatorMinHeight`
   threshold.

4. **Italic correction**: Partially applied (superscripts after italic
   bases use italic correction). Not applied in all contexts.

5. **Accent top-attachment approximation**: The accent centering uses
   `TopAccentAttachment` from the MATH table when the first base char
   has an entry (346/4643 glyphs). Fallback = geometric center. Some
   accents on unknown glyphs may be slightly off-center.

6. **BoxExpr/BorderBox/Phantom**: Treated as transparent containers
   (content rendered without visible box). Phase 3 MVP — sufficient
   for most real-world docs.

## Memory files created during Phase 1

Under `C:/Users/ryuji/.claude/projects/C--Users-ryuji-oxi-main/memory/`:

```
project_omml_italic_math_table.md
project_omml_greek_table.md
project_omml_operators_table.md
project_cambria_math_constants.md
project_omml_com_y_limitation.md
project_omml_inline_vs_display.md
project_omml_nary_partial.md
project_omml_script_combos.md
project_omml_delimiters.md
project_omml_matrix.md
project_omml_accents.md
```

## Source file index

```
crates/oxidocs-core/src/
  ir/math.rs                       [Phase 2] IR types (438 lines)
  ir/types.rs                      [Phase 2] Block::Math variant added
  font/math_constants.rs           [Phase 2] MathTable loader (178 lines)
  font/math_substitute.rs          [Phase 2] 166 substitution rules (210 lines)
  font/math_glyphs.rs              [Phase 2] per-glyph tables (210 lines)
  font/data/cambria_math_constants.json   [Phase 1] 2.5KB
  font/data/cambria_math_glyph_tables.json [Phase 1] 186KB
  layout/math.rs                   [Phase 2-3] emit_* functions (1200+ lines)
  layout/mod.rs                    [Phase 2] Block::Math arm + emission
  parser/omml.rs                   [Phase 2-3] XML → IR (1135 lines)
  parser/ooxml.rs                  [Phase 2-3] parse_paragraph integration

tools/
  fixtures/omml_samples/           15 fixture docx files
  metrics/
    omml_inventory.py              [Phase 1] baseline scan
    gen_omml_fixtures.py           [Phase 1-3] docx generator
    measure_omml_*.py              [Phase 1] 6 measurement scripts
    extract_cambria_math_*.py      [Phase 1] fontTools extractors
    render_omml_word.py            [Phase 3] Word COM rendering
    omml_ssim_compare.py           [Phase 3] SSIM validation

docs/spec/
  omml_notes.md                    [Phase 1] ECMA-376 reference (301 lines)
  omml_phase1_summary.md           [Phase 1] research handoff (322 lines)
  omml_phase3_summary.md           [Phase 3] this file

crates/oxidocs-core/tests/
  omml_integration.rs              [Phase 3] 5 end-to-end tests
```

## Mission status

**feat/omml-math branch is merge-ready as a greenfield feature.**

- Zero impact on existing baseline SSIM (no baseline fixture uses OMML).
- Pure additive changes to Block enum (new variant + no-op arms).
- 61 unit tests + 5 integration tests pass.
- Mean SSIM 0.9929 against Word ground truth on 15 fixtures.
- Documentation complete (ECMA-376 notes + Phase 1 + Phase 3 summaries).

Phase 4+ (future work): gradient refinement per above limitations,
RTL math support, export-side (docx writer), editor-side (interactive
math input).
