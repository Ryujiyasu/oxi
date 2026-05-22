# Chapter Title Line Height — S188 minimal repro

**Session 188, 2026-05-22** — Phase B continuation. No layout change.
Baseline preserved. **Key result: the S187 hypothesis was falsified
by the minimal repro.**

## What was tested

Per S187 recommendation, built 6-variant minimal repro to isolate
the cause of 3a4f's "14pt bold MS Mincho TOC line over-allocation"
suspected per S187.

Each variant: 5 body paragraphs (11pt MS Mincho) + (optional empty
heading-3) + 1 chapter-title paragraph + 5 more body paragraphs.

| variant | sz | bold | font | h3 before |
|---------|---:|:----:|------|:---------:|
| A_14bold_MS         | 14pt | ✓ | MS 明朝 | no  |
| B_11_MS (control)   | 11pt |   | MS 明朝 | no  |
| C_14_MS             | 14pt |   | MS 明朝 | no  |
| D_14bold_Arial      | 14pt | ✓ | Arial   | no  |
| E_14bold_MS_h3      | 14pt | ✓ | MS 明朝 | YES |
| F_11_MS_h3 (control)| 11pt |   | MS 明朝 | YES |

## Result

| variant | Word body→chapter | Word chapter→body | Oxi body→chapter | Oxi chapter→body | Δ cumulative |
|---------|------------------:|------------------:|-----------------:|-----------------:|-------------:|
| A 14bold MS         | +25.50pt | +28.50pt | +18.00pt | +36.00pt | **0** |
| B 11pt MS           | +18.00   | +18.00   | +18.00   | +18.00   | **0** |
| C 14 MS no-bold     | +25.50   | +28.50   | +18.00   | +36.00   | **0** |
| D 14bold Arial      | +25.50   | +28.50   | +18.00   | +36.00   | **0** |
| E 14bold MS + h3    | +43.50   | +28.50   | +36.00   | +36.00   | **0** |
| F 11pt MS + h3      | +36.00   | +18.00   | +36.00   | +18.00   | **0** |

**Cumulative advance from "body before chapter" through "body after
chapter" is IDENTICAL between Word and Oxi for every variant.**

For 14pt lines:
- Word centers ~7.5pt above the chapter, leaving 10.5pt below
- Oxi puts 0pt above, all 18pt below
- Total chapter line allocation = 36pt in both cases

So the per-chapter Y POSITION differs by 7.5pt, but the cumulative
per-page advance does NOT drift.

## Implication: S187 hypothesis falsified

S187 traced 3a4f's k=126 +1 page drift to "14pt bold MS Mincho TOC
line over-allocation" of ~7pt per line × 5 chapters = 35pt cumulative.
The minimal repro falsifies this: 14pt lines do NOT cause cumulative
drift. Only position distribution differs.

So 3a4f's +16pt cumulative drift comes from something the minimal
repro doesn't reproduce.

## What might it be (unmodeled axes)

3a4f's pStyle="3" (heading 3) chain:
```xml
<w:style w:styleId="3">
  <w:basedOn w:val="a"/>      <!-- inherits from Normal -->
  <w:next w:val="a"/>
  <w:link w:val="30"/>          <!-- linked character style -->
  <w:pPr>
    <w:numPr><w:ilvl w:val="2"/><w:numId w:val="50"/></w:numPr>
    <w:outlineLvl w:val="2"/>
  </w:pPr>
  <w:rPr>...</w:rPr>
</w:style>
```

Notable: `numPr ilvl=2 numId=50` — the heading-3 has a numbering
definition. The actual heading-3 paragraphs in 3a4f are empty (just
fullwidth space) so no number appears, but the LAYOUT might allocate
space for the number prefix.

If Oxi's numbering-prefix allocation differs from Word for empty
heading-3 paragraphs, that could be the missing 7-16pt.

## Recommended S189+ approach

### Extend repro with numPr-styled heading-3

Build CT_G variant matching 3a4f's exact heading-3 style:
- `<w:pStyle w:val="3"/>` referencing a style that has
  `<w:numPr><w:ilvl w:val="2"/><w:numId w:val="50"/></w:numPr>`
- numbering.xml definition for numId=50 ilvl=2

If CT_G reproduces 3a4f's +7-16pt drift, the bug is in numbering
allocation for empty heading paragraphs.

If CT_G doesn't reproduce, the bug is in some other 3a4f-specific
factor (page-level interaction, accumulation across many transitions,
or actual factor difference).

### Alternative: pivot to a different drift event

3a4f has 23 drift events (S186 analysis). k=126 might not be the
easiest. Could pivot to:
- k=174 メール送信 (+2 persistent — different paragraph context)
- k=949 基本給 (+4 — salary table, very different bug class)

If 3a4f's drift events have heterogeneous causes, picking the
easiest might require more reconnaissance.

## What S188 ships

- `tools/metrics/gen_chapter_title_repro.py` — 6 variant generator
- `tools/metrics/measure_chapter_title.py` — Word + Oxi measurer
- `tools/golden-test/repros/chapter_title/CT_A-F.docx` — 6 repros
- `pipeline_data/chapter_title_results.json` (gitignored)
- `docs/spec/chapter_title_repro_s188.md` (this writeup)

No code change. Baseline preserved.

## Cumulative status

- S178: shipped +0.0053
- S179-188: no-ship-layout (10 consecutive)
- Diagnostic infra: positional matcher + RBM matrix + taxonomy
  + gap analysis + 3a4f Phase A/B + chapter-title repro
- Baseline: mean IoU 0.9400, Phase 1 53/55 since fe1fabc

S187's hypothesis was tested in S188 minimal repro and falsified.
This is the value of pre-validation per S179-184 lessons: we
discovered the wrong fix candidate BEFORE writing layout code.
S189 should build the numPr-style repro to test the next hypothesis.
