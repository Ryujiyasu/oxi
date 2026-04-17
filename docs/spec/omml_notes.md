# OMML (Office Math Markup Language) Implementation Notes

ECMA-376 Part 1 §22.1 — Math Markup Language. Oxi's OMML parser + renderer reference.

## Namespace

```
xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
```

## Top-level elements

- `<m:oMath>` — inline math (flows with surrounding body text)
- `<m:oMathPara>` — display math paragraph (separate visual block, optional jc centering)

Both appear inside `<w:p>` body paragraph content.

## Core structures

### Fraction `<m:f>`

```xml
<m:f>
  <m:fPr>...</m:fPr>          <!-- optional properties -->
  <m:num>{elements}</m:num>   <!-- numerator -->
  <m:den>{elements}</m:den>   <!-- denominator -->
</m:f>
```

Bar types (in `<m:fPr><m:type m:val="..."/></m:fPr>`):
- `bar` (default, horizontal line)
- `noBar` (no line, for binomials)
- `lin` (linear inline: 1/2)
- `skw` (skewed: diagonal line)

### Script families (subscript / superscript)

- `<m:sSup>` = superscript only: base + sup
- `<m:sSub>` = subscript only: base + sub
- `<m:sSubSup>` = both: base + sub + sup (sub before sup in XML)
- `<m:sPre>` = pre-sub/sup: sub + sup + base (written to left)

Inner elements:
- `<m:e>` = base expression
- `<m:sub>` = subscript content
- `<m:sup>` = superscript content

### Radical `<m:rad>`

```xml
<m:rad>
  <m:radPr><m:degHide m:val="1"/></m:radPr>  <!-- hide degree if 1 -->
  <m:deg/>                                    <!-- degree (empty = sqrt2) -->
  <m:e>{expression}</m:e>                     <!-- radicand -->
</m:rad>
```

### N-ary operator `<m:nary>`

```xml
<m:nary>
  <m:naryPr>
    <m:chr m:val="∑"/>              <!-- operator char: ∑ ∫ ∏ ⋂ ⋃ ⨁ ⨂ -->
    <m:limLoc m:val="undOvr"/>       <!-- "undOvr" = over/under, "subSup" = sub/sup -->
    <m:grow m:val="1"/>              <!-- grow operator with content -->
  </m:naryPr>
  <m:sub>{lower limit}</m:sub>
  <m:sup>{upper limit}</m:sup>
  <m:e>{operand}</m:e>
</m:nary>
```

### Matrix `<m:m>`

```xml
<m:m>
  <m:mPr>
    <m:mcs>
      <m:mc>
        <m:mcPr>
          <m:count m:val="N"/>             <!-- N columns -->
          <m:mcJc m:val="center"/>         <!-- column alignment -->
        </m:mcPr>
      </m:mc>
    </m:mcs>
  </m:mPr>
  <m:mr>                                   <!-- matrix row -->
    <m:e>{cell}</m:e>
    <m:e>{cell}</m:e>
    ...
  </m:mr>
  ...
</m:m>
```

Often wrapped in `<m:d>` for brackets:
```xml
<m:d>
  <m:dPr>
    <m:begChr m:val="["/>
    <m:endChr m:val="]"/>
  </m:dPr>
  <m:e>{m:m matrix}</m:e>
</m:d>
```

### Accent `<m:acc>`

```xml
<m:acc>
  <m:accPr><m:chr m:val="̂"/></m:accPr>    <!-- combining char, e.g., U+0302 hat -->
  <m:e>{expression}</m:e>
</m:acc>
```

Common accents: ̂ (hat) ̃ (tilde) ̄ (macron) ̇ (dot) ̈ (dieresis) ⃗ (vector)

### Bar `<m:bar>`

Overline / underline on expression:

```xml
<m:bar>
  <m:barPr><m:pos m:val="top"/></m:barPr>  <!-- "top" = overline, "bot" = underline -->
  <m:e>{expression}</m:e>
</m:bar>
```

**Note**: minimal test fixture `09_bar.docx` triggered Word COM RPC error — the specific XML form may be finicky. May need `<m:pos m:val="bot"/>` variant or to wrap `<m:e>` content differently.

### Limits `<m:limLow>` / `<m:limUpp>`

```xml
<m:limLow>
  <m:e>{base, e.g., m:func for lim(...)}</m:e>
  <m:lim>{subscript expression}</m:lim>
</m:limLow>
```

**Note**: minimal test fixture `10_limit.docx` triggered COM error. `<m:e>` should typically contain `<m:func>` with function name:
```xml
<m:limLow>
  <m:e>
    <m:func>
      <m:fName><m:r><m:t>lim</m:t></m:r></m:fName>
      <m:e/>
    </m:func>
  </m:e>
  <m:lim><m:r><m:t>x→0</m:t></m:r></m:lim>
</m:limLow>
```

### Delimiters `<m:d>`

```xml
<m:d>
  <m:dPr>
    <m:begChr m:val="("/>
    <m:endChr m:val=")"/>
    <m:sepChr m:val="|"/>    <!-- for multiple cells -->
  </m:dPr>
  <m:e>{content}</m:e>
</m:d>
```

### Function `<m:func>`

```xml
<m:func>
  <m:fName>{function name, e.g., sin, cos, log}</m:fName>
  <m:e>{argument}</m:e>
</m:func>
```

### Group character `<m:groupChr>`

Underbrace/overbrace style:

```xml
<m:groupChr>
  <m:groupChrPr>
    <m:chr m:val="⏟"/>           <!-- bottom brace -->
    <m:pos m:val="bot"/>
  </m:groupChrPr>
  <m:e>{expression}</m:e>
</m:groupChr>
```

### Equation array `<m:eqArr>`

Stack equations vertically:
```xml
<m:eqArr>
  <m:e>{eq 1}</m:e>
  <m:e>{eq 2}</m:e>
  ...
</m:eqArr>
```

## Leaf elements

- `<m:r>` — math run (like `w:r` for body)
  - `<m:rPr>` — math run properties (bold, italic, scriptStyle)
  - `<m:t>` — math text (like `w:t`)
- `<m:ctrlPr>` — control properties (contains `<w:rPr>` for font formatting)

## Word's rendering behavior (COM-measured 2026-04-18)

From `tools/metrics/output/omml_fixtures_measurements.json`:

| Structure | Math height (pt) | Notes |
|-----------|------------------|-------|
| sup/sub/acc/box | 12 | single-line, minimal vertical stack |
| sqrt | 13 | radical bar adds 1pt |
| fraction / 2×2 matrix | 21 | 2-level stack |
| nary with under/over limits | 34 | 3-level stack (sub + base + sup) |

Font: **Cambria Math 10.5pt** auto-selected for all `<m:r>` inside OMML, regardless of surrounding body font.

## Default oMathParaPr

```xml
<m:oMathParaPr>
  <m:jc m:val="center"/>    <!-- center display math -->
</m:oMathParaPr>
```

Other values: `left`, `right`, `centerGroup`.

## Implementation priority (by frequency)

Phase 3 impl order (highest frequency in academic docs first):
1. `<m:f>` fraction — most common
2. `<m:sSup>` / `<m:sSub>` — second most common
3. `<m:rad>` — sqrt / nth root
4. `<m:nary>` — sum / integral / product
5. `<m:d>` delimiters — brackets
6. `<m:func>` — functions (sin, cos, log, lim)
7. `<m:m>` matrix + `<m:eqArr>`
8. `<m:acc>` / `<m:bar>` / `<m:limLow>` / `<m:limUpp>` / `<m:groupChr>`
9. Edge cases: `<m:box>`, `<m:borderBox>`, `<m:phant>`

## Cambria Math font requirements

Unlike body fonts, Cambria Math contains:
- **MATH table** (OpenType): glyph variants, italic correction, kern, script sizes
- **Larger glyph set**: ∑ ∫ ∏ (as grow operators), script+subsup variants
- **Italic mathematical alphanumeric** (e.g., U+1D44E "𝐞") — Word substitutes ASCII letters to these

Oxi must:
1. Include Cambria Math font metrics (like other fonts)
2. Parse the MATH table for glyph variants + positioning
3. Substitute italic-math variants for Latin letters in math runs
4. Use italic correction for sub/sup positioning

## IR design sketch (Phase 2 draft)

```rust
enum MathExpr {
    Text(String),                                    // m:t
    Run { text: String, style: RunStyle },           // m:r + m:rPr
    Fraction { num: Box<MathExpr>, den: Box<MathExpr>, bar_type: FracBarType },
    Subscript { base: Box<MathExpr>, sub: Box<MathExpr> },
    Superscript { base: Box<MathExpr>, sup: Box<MathExpr> },
    SubSuperscript { base: Box<MathExpr>, sub: Box<MathExpr>, sup: Box<MathExpr> },
    Radical { degree: Option<Box<MathExpr>>, radicand: Box<MathExpr> },
    Nary { op: char, sub: Option<Box<MathExpr>>, sup: Option<Box<MathExpr>>, operand: Box<MathExpr>, lim_loc: LimLoc },
    Matrix { rows: Vec<Vec<MathExpr>>, col_count: usize, col_align: MathAlign },
    Delimiter { beg: char, end: char, content: Box<MathExpr> },
    Function { name: Box<MathExpr>, arg: Box<MathExpr> },
    Accent { accent: char, base: Box<MathExpr> },
    Bar { pos: BarPos, base: Box<MathExpr> },
    Limit { base: Box<MathExpr>, lim: Box<MathExpr>, pos: LimPos },  // top or bottom
    GroupChar { chr: char, pos: BarPos, base: Box<MathExpr> },
    EqArray(Vec<MathExpr>),
    Seq(Vec<MathExpr>),     // m:e-level sequence
}

enum MathBlock {
    Inline(Vec<MathExpr>),     // m:oMath
    Display { content: Vec<MathExpr>, jc: Alignment },  // m:oMathPara
}
```

## References

- ECMA-376 Part 1, §22.1 "Math Markup Language"
- ECMA-376 Part 1, §17.20 "Mathematical Formulas" (interaction with paragraph)
- OpenType MATH table spec (Microsoft typography)
- Cambria Math font internal structure (for glyph positioning)

## Status

- **Phase 1 (inventory + measurement)**: IN PROGRESS
  - ✅ Inventory: 0/184 baseline docs have OMML (greenfield)
  - ✅ 10 fixtures generated (`tools/fixtures/omml_samples/`)
  - ✅ Word COM measurement 8/10 fixtures OK; 09_bar + 10_limit OMML malformed, fix needed
  - ⬜ Per-glyph fraction bar thickness / position measurement
  - ⬜ Italic-math Latin substitution behavior
- **Phase 2 (design)**: NOT STARTED
- **Phase 3 (implementation)**: NOT STARTED
