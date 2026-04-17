# OMML Phase 1 Summary — Research Complete

Single-document reference for the Phase 1 measurement work on branch
`feat/omml-math` (2026-04-18). Phase 2 dedicated session should read this
first, then dive into specific memory files as needed.

## Mission context

Oxi-4's independent territory: **Office MathML (OMML)** support.
- Baseline: 0/184 docx files use OMML (pure greenfield).
- Structural no-regression: new feature, can only add capability.
- Phase 1 = /loop-scope inventory + Word COM measurement.
- Phase 2 = dedicated IR/parser/renderer design session.
- Phase 3 = dedicated implementation (fraction / sup / sub / sqrt first).

## Commits on feat/omml-math (15 total)

```
0f147b8 feat(omml): accent positioning (24 configs, 6 accents × 4 bases)
50b2849 feat(omml): matrix cell alignment + row spacing (5 configs)
b3b0bf7 feat(omml): delimiter growth behavior (8 configurations)
7a8228f feat(omml): script combos sSub/sSup/sSubSup/sPre/nested
4db63f2 feat(omml): nary grow operator (∫ 27pt, ∑ 24.5pt)
46fb6bd feat(omml): inline vs display style selector confirmed
6dd938b feat(omml): Cambria Math MATH table (56 constants + 1015 glyphs)
07473bc feat(omml): geometry measurement + COM Y limitation finding
9ed2205 feat(omml): math operators substitution rules (3/50 substituted)
72edf39 feat(omml): Greek letter substitution table (54 chars, linear)
64053bc feat(omml): Latin italic-math substitution (62 chars, h special)
d013385 feat(omml): fix 09_bar and 10_limit OMML + all-10 COM measured
4fbc3d1 docs(omml): ECMA-376 §22.1 notes + IR design draft
4b1ceba feat(omml): 10 minimal OMML fixtures + Word COM measurement
f2116a5 feat(omml): OMML inventory scan across baseline
```

## Key artifacts

### Fixtures
`tools/fixtures/omml_samples/` — 10 minimal OMML docx files:
```
01_frac.docx     — fraction a/b
02_sup.docx      — superscript x^2
03_sub.docx      — subscript x_1
04_sqrt.docx     — square root √x
05_nary_sum.docx — summation Σ
06_matrix_2x2.docx — 2×2 matrix
07_acc_hat.docx  — accent x̂
08_box.docx      — boxed x+1
09_bar.docx      — overbar x̄
10_limit.docx    — lim_{x→0} f(x)
```

### Measurement data (`tools/metrics/output/`)
```
omml_inventory.json              — baseline scan results
omml_fixtures_measurements.json  — Word COM heights for all 10
omml_italic_math_table.json      — Latin substitution (62 chars)
omml_greek_table.json            — Greek substitution (54 chars)
omml_operators_table.json        — operator substitution (50 chars)
omml_fraction_geometry.json      — fraction per-char positions
omml_inline_vs_display.json      — style selector verification
omml_nary_grow.json              — Σ/∫ grow operator heights
omml_script_combos.json          — sSub/sSup/sSubSup/sPre/nested
omml_delimiters.json             — 8 delimiter configurations
omml_matrix.json                 — 5 matrix configurations
omml_accents.json                — 24 accent+base combinations
cambria_math_constants.json      — full MATH table dump
```

### Measurement scripts (`tools/metrics/`)
```
omml_inventory.py
gen_omml_fixtures.py
measure_omml_fixtures.py
measure_omml_details.py          — italic-math Latin
measure_omml_greek.py
measure_omml_operators.py
measure_omml_geometry.py         — per-glyph (COM Y-limited)
measure_omml_inline_vs_display.py
measure_omml_nary_grow.py
measure_omml_script_combos.py
measure_omml_delimiters.py
measure_omml_matrix.py
measure_omml_accents.py
extract_cambria_math_table.py    — fontTools MATH extractor
```

## Key findings consolidated

### 1. Character substitution (166 chars tested)

Word auto-substitutes in OMML runs:
- **Latin A-Z (U+0041-005A)** → U+1D434-1D44D (Math Italic Capital)
- **Latin a-g, i-z** → U+1D44E-1D467 (Math Italic Small)
- **Latin h (U+0068)** → U+210E (Planck constant, U+1D455 unassigned)
- **Greek α-ω (U+03B1-03C9, + final ς)** → U+1D6FC-1D714 (cp + 0x1D34B)
- **Greek Α-Ω (U+0391-03A9)** → U+1D6E2-1D6FA (cp + 0x1D351)
- **Greek variants ϑϕϖϱϵ** → explicit U+1D716-1D71B
- **Hyphen-minus '-' (U+002D)** → U+2212 (minus sign)
- **Partial ∂ (U+2202)** → U+1D715 (italic partial)
- **Nabla ∇ (U+2207)** → U+1D6FB (italic nabla)
- **Digits 0-9, all other operators**: unchanged

Full rule in `project_omml_italic_math_table.md`,
`project_omml_greek_table.md`, `project_omml_operators_table.md`.

### 2. Cambria Math MATH table (`project_cambria_math_constants.md`)

Extracted via fontTools from `C:/Windows/Fonts/cambria.ttc` (subfont 1):
- UPM = 2048
- 56 MathConstants (sup/sub shifts, fraction geometry, radical, etc.)
- 312 italic correction entries
- 439 top accent attachment entries
- 227 extended shape glyphs
- 56 vertical + 37 horizontal grow variants
- MinConnectorOverlap = 200

Key constants (at 10.5pt scale):
```
SuperscriptShiftUp         750 → 3.85pt
SubscriptShiftDown         418 → 2.14pt
SubSuperscriptGapMin       300 → 1.54pt
FractionNumeratorShiftUp  1200 / display 1550
FractionDenominatorShiftDown 1030 / display 1370
FractionRuleThickness      133 → 0.68pt
AxisHeight                 585 → 3.00pt (fraction bar center)
ScriptPercentScaleDown      73% (depth 1)
ScriptScriptPercentScaleDown 60% (depth 2+)
DisplayOperatorMinHeight  2500 → 12.8pt (forces grow)
AccentBaseHeight           976 → 5.00pt
TopAccentAttachment        439-entry table (per-glyph)
```

### 3. Style selector (`project_omml_inline_vs_display.md`)

- `<m:oMathPara>` wrapper → display style (uses DisplayStyle* constants)
- `<m:oMath>` directly in `<w:p>` → inline style (uses base constants)

Inline fraction fits in body line (20.5pt).
Display fraction grows paragraph (23.5pt, +3pt).

Script cascade:
- depth 0: 100% (10.5pt base)
- depth 1 (sub/sup): 73% (7.66pt)
- depth 2+ (nested): 60% (6.3pt)

### 4. Structure behavior

| Primitive | Key measurement | Memory file |
|-----------|-----------------|-------------|
| Fraction | display 23.5pt vs inline 21.5pt | `project_omml_inline_vs_display.md` |
| Superscript | +6pt x offset for 2 after x | `project_omml_script_combos.md` |
| Subscript | +5pt x offset for 1 after x | same |
| SubSuperscript | 12.5pt line h (+0.5 for gap) | same |
| Pre-script (¹⁴₆C) | stacked left of base | same |
| Nested ((x^a)^b) | +2pt per nesting level | same |
| N-ary ∫ grow | 27pt at grow=1 | `project_omml_nary_partial.md` |
| N-ary ∑ grow | 24.5pt at grow=1 | same |
| Delimiter (x) | 12pt (no grow) | `project_omml_delimiters.md` |
| Delimiter (a/b) | 21.5pt (content tight-fit) | same |
| Nested ((a/b)) | 28pt (outer larger) | same |
| Matrix 2×2 | 21pt, col width ~17pt | `project_omml_matrix.md` |
| Matrix 3×3 | 33pt (11pt/row + gap) | same |
| Accent on narrow base | 12pt, base x stable | `project_omml_accents.md` |
| Accent on wide M | up to 14pt (stretched) | same |

### 5. COM measurement limitations (`project_omml_com_y_limitation.md`)

- Per-glyph **X** accessible via `Selection.Information(5)` — works.
- Per-glyph **Y** always returns paragraph Y in OMML context — not useful.
- For Y offsets (sup shift up, sub shift down, fraction num/den),
  use Cambria Math MATH constants directly rather than COM.
- Render-to-image + pixel analysis is an alternative for fine-grained
  geometry but not needed — MATH table has the answer.

## Phase 2 design draft

### IR types (Rust sketch, from `docs/spec/omml_notes.md`)

```rust
enum MathExpr {
    Text(String),                              // <m:t>
    Run { text: String, style: RunStyle },     // <m:r> with rPr
    Fraction { num: Box<MathExpr>, den: Box<MathExpr>, bar_type: FracBarType },
    Superscript { base: Box<MathExpr>, sup: Box<MathExpr> },
    Subscript { base: Box<MathExpr>, sub: Box<MathExpr> },
    SubSuperscript { base: Box<MathExpr>, sub: Box<MathExpr>, sup: Box<MathExpr> },
    PreScript { base: Box<MathExpr>, sub: Box<MathExpr>, sup: Box<MathExpr> },
    Radical { degree: Option<Box<MathExpr>>, radicand: Box<MathExpr> },
    Nary { op: char, sub: Option<Box<MathExpr>>, sup: Option<Box<MathExpr>>,
           operand: Box<MathExpr>, lim_loc: LimLoc, grow: bool },
    Matrix { rows: Vec<Vec<MathExpr>>, cols: usize, col_align: MathAlign },
    Delimiter { beg: char, end: char, content: Box<MathExpr> },
    Function { name: Box<MathExpr>, arg: Box<MathExpr> },
    Accent { accent: char, base: Box<MathExpr> },
    Bar { pos: BarPos, base: Box<MathExpr> },
    Limit { base: Box<MathExpr>, lim: Box<MathExpr>, pos: LimPos },
    GroupChar { chr: char, pos: BarPos, base: Box<MathExpr> },
    EqArray(Vec<MathExpr>),
    Box(Box<MathExpr>),
    Seq(Vec<MathExpr>),  // <m:e>-level sequence
}

enum MathBlock {
    Inline(Vec<MathExpr>),                          // <m:oMath>
    Display { content: Vec<MathExpr>, jc: Alignment }, // <m:oMathPara>
}

enum MathStyle { Display, Text, Script, ScriptScript }
impl MathStyle {
    fn scale_factor(&self) -> f32 { /* 1.0, 1.0, 0.73, 0.60 */ }
    fn script_style(&self) -> MathStyle { /* descend */ }
}

struct MathConstants { /* 56 fields from Cambria Math MATH table */ }
```

### Parser integration point

`crates/oxidocs-core/src/parser/ooxml.rs` currently parses `<w:p>` body
content. Add branch:
```rust
match tag {
    ... existing ...
    "oMath" | "oMathPara" => Block::Math(parse_omml(reader)?),
}
```

Parse functions:
```rust
fn parse_omml(r: &mut Reader) -> Result<MathBlock>
fn parse_math_expr(r: &mut Reader) -> Result<MathExpr>
fn parse_fraction(r: &mut Reader) -> Result<MathExpr>
// ... one per primitive
```

### Layout integration

New function `layout_math_block(block: &MathBlock, ctx: &mut LayoutCtx)`:
- Recursively compute bbox for each MathExpr
- Apply MATH constants scaled by font_size / upm
- Select glyph variants (vert/horiz) based on content heights
- Emit LayoutElement::Glyph with substituted-char glyph ids

### Renderer integration

GDI renderer needs Cambria Math font loaded:
- `CreateFont` with face name "Cambria Math"
- Use TextOut or ExtTextOut with Unicode codepoints
- For glyph variants, use ExtTextOutW with glyph indices (requires
  accessing MATH variants at render time)

## Implementation priority (Phase 3)

Order by common usage in academic docs + simpler primitives first:

1. **Fraction** `<m:f>` — most common, straightforward layout
2. **Superscript/Subscript** `<m:sSup>/<m:sSub>` — second most common
3. **Radical** `<m:rad>` — sqrt + nth root
4. **SubSuperscript** `<m:sSubSup>` — combined (builds on 2)
5. **Delimiter** `<m:d>` — parentheses, brackets
6. **N-ary** `<m:nary>` — sum, integral (grow=1 support needed)
7. **Function** `<m:func>` — sin, cos, log, lim
8. **Matrix** `<m:m>` — tables of math
9. **Accent** `<m:acc>` — hat, vector, etc.
10. **Bar** `<m:bar>` — overline/underline
11. **PreScript** `<m:sPre>` — isotope notation
12. **Limit** `<m:limLow>/<m:limUpp>` — limits
13. **GroupChar** `<m:groupChr>` — underbrace, overbrace
14. **EqArray** `<m:eqArr>` — stacked equations
15. **Box** `<m:box>` + **BorderBox** `<m:borderBox>` — boxed expressions
16. Edge cases: `<m:phant>`, stretched delimiters with assembly, etc.

Each primitive's layout logic is described in its memory file. Start
with primitives 1-4 in Phase 3 initial commit for MVP OMML rendering.

## Font distribution note

Cambria Math is bundled with Windows/Office. Oxi should:
- Load from system font directory at runtime when available
- Fallback: ship precomputed metrics table (like existing fonts)
- Alt fonts: **STIX Two Math** (SIL OFL), **Latin Modern Math** (GFL)
  have OpenType MATH table and can serve as cross-platform fallbacks

## Open Phase 1 residuals (minor)

- Italic correction per-glyph exact values (have count 312, need values)
- Matrix column alignment fine detail (mcJc=center nearly identical
  to left for single-char cells — needs wider cell test)
- Assembly-from-parts for extreme-size delimiters
- Multi-operator testing (∏ ∐ ∬ ∭ ∮ beyond ∑ ∫)
- Equation numbering via `<w:p>` after `<m:oMathPara>`
- `<m:borderBox>` specific rendering (box with border style)

None of these block Phase 3 MVP. Defer until implementation reveals need.

## Memory index (Phase 1)

```
project_omml_italic_math_table.md      — Latin substitution rule
project_omml_greek_table.md            — Greek substitution rule
project_omml_operators_table.md        — Operators (3/50 substituted)
project_cambria_math_constants.md      — MATH table full data
project_omml_com_y_limitation.md       — COM Y unavailable, use MATH
project_omml_inline_vs_display.md      — Style selector
project_omml_nary_partial.md           — ∫ 27pt, ∑ 24.5pt grow
project_omml_script_combos.md          — 5 script primitives
project_omml_delimiters.md             — Bracket grow rule
project_omml_matrix.md                 — Matrix layout
project_omml_accents.md                — Accent positioning
```

## Status

Phase 1: **COMPLETE** (as research ground-work).
Phase 2: Not started — dedicated session required.
Phase 3: Not started — depends on Phase 2 IR + parser.

Merge candidate: `tools/oxi4-omml-research` could cherry-pick the 15
tool/data commits to main as Phase C groundwork without any fix impact
(purely additive, zero regression risk per structural no-regression
principle).
