# Chapter Title Repro extended — S189 numPr h3 findings

**Session 189, 2026-05-22** — Phase B repro continuation.
No layout change. Baseline preserved.

## What was tested

Per S188 recommendation, extended CT repro with 2 new variants:

| variant | sz | bold | font | empty h3 | numPr on h3 |
|---------|---:|:----:|------|:--------:|:-----------:|
| G_14bold_MS_h3_numPr | 14pt | ✓ | MS 明朝 | YES | YES |
| H_11_MS_h3_numPr     | 11pt |   | MS 明朝 | YES | YES |

Plus the numbering.xml definition mirroring 3a4f's
`<w:num numId=50><w:abstractNumId=33></w:num>` →
`<w:abstractNum id=33 lvl=2 pStyle=3 numFmt=decimalFullWidth lvlText="【第%3条"/>`.

## Result — NEW BUG FOUND (but different from 3a4f's)

### Word/Oxi step comparison (advance to/from chapter)

| variant | Word body→chap | Word chap→body | Oxi body→chap | Oxi chap→body | Δ at chapter |
|---------|------:|------:|------:|------:|------:|
| E (h3, no numPr) | +43.5 | +28.5 | +36 | +36 | -7.5 (Oxi above) |
| **G (h3 + numPr)** | +43.5 | +28.5 | **+18** | **+36** | **-25.5** |
| F (11pt + h3 no numPr) | +36 | +18 | +36 | +18 | 0 |
| **H (11pt + h3 + numPr)** | +36 | +18 | **+18** | **+18** | **-18** |

**Key finding**: with numPr-styled empty heading-3, Oxi treats the
empty heading-3 paragraph as **ZERO HEIGHT** (advances 0pt for it),
while Word allocates the normal 18pt for it.

## Why this isn't 3a4f's bug

CT_G/H drift direction: Oxi chapter -18 to -25pt BELOW Word.
3a4f drift direction: Oxi paragraphs +16pt ABOVE Word at end of pg.

**Different directions** → different bug class. CT_G found A bug
(real, attributable), but it's not the 3a4f cause.

## Possible reasons 3a4f's bug isn't reproduced

1. 3a4f's heading-3 might NOT use this numbering after all — could
   be overridden inline. Need to check actual paragraph properties.
2. 3a4f's drift may come from accumulated effect across MULTIPLE
   different paragraph types (mixed body + table cells + 章 titles)
   that the minimal repro doesn't combine.
3. The drift might be in nested table render, which the chapter-title
   repro doesn't include.

## What S189 ships

- Extended generator + numbering.xml + 2 new repros (CT_G/H)
- This findings doc
- No code change.

## Strategic question for S190+

We're 4 sessions into 3a4f deep-dive (S186 → 187 → 188 → 189):
- S186: characterized 23 drift events
- S187: hypothesized 14pt line over-allocation
- S188: minimal repro FALSIFIED S187 hypothesis
- S189: extended repro found NEW BUG (numPr h3 zero height) — but
  not the 3a4f bug

3a4f's actual bug remains unidentified after 4 sessions.

### Options

A. **Continue 3a4f**: try different angles — analyze nested tables,
   different drift events (k=174 / k=949), or accumulated effect
   across mixed paragraph types.

B. **Pivot to different doc**: ed025 (14% debt, also LOW_CONF),
   e3c545 (10% debt, BODY_NEG_DRIFT), matcher improvements (unblock
   19% debt).

C. **Ship the CT_G discovery as a separate fix** (independent of
   3a4f): the empty numPr-h3 zero-height bug is real, has minimal
   repro, and might affect baseline docs that use this pattern.
   Need taxonomy check to see if any real docs have empty heading-3
   with numPr → if ≥3, attempt fix.

D. **Accept current state**: 11 sessions since S178 ship. Diagnostic
   infra mature but spec-space of remaining bugs is genuinely hard.
   Document and conclude this investigation arc.

## Pointers

- `tools/metrics/gen_chapter_title_repro.py` (extended with G/H)
- `tools/golden-test/repros/chapter_title/CT_G/H.docx`
- Related: [[session188-chapter-title-repro-falsified]] (the prior
  falsification), [[session186-3a4f-phase-a-findings]] (the doc
  characterization)
