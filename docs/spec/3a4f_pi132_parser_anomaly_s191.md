# 3a4f pi=132 — parser anomaly (S191)

**Session 191, 2026-05-22** — instrumentation Phase A.
No layout change. Baseline preserved.

## Probe results

Added env-gated `OXI_PARA_PROBE` to `layout_paragraph` printing
style/numPr/font_size context for body_para_index 130-135 (the
neighborhood of 3a4f's pi=132 drift origin).

### Probe output for 3a4f pg 8 (relevant region)

```
[PARA_PROBE] bpi=130 cursor_y=549.50 style_id=None ppr_rpr_fs=None text="第55条..."
[PARA_PROBE] bpi=131 cursor_y=567.50 style_id=None ppr_rpr_fs=None text="第56条..."
[PARA_PROBE] bpi=132 cursor_y=585.50 style_id=None num_id=None list_marker=None ppr_rpr_fs=Some(14.0) text=""  ← THE PARAGRAPH
[PARA_PROBE] bpi=133 cursor_y=621.50 style_id=None ppr_rpr_fs=Some(14.0) text="第9章..."
[PARA_PROBE] bpi=134 cursor_y=657.50 style_id=None ppr_rpr_fs=None text="第57条..."
[PARA_PROBE] bpi=135 cursor_y=675.50 style_id=None ppr_rpr_fs=None text=""
```

### Probe output elsewhere in 3a4f (other heading-3 paragraph)

```
[PARA_PROBE] bpi=132 cursor_y=588.00 style_id=Some("3") num_id=Some("50") num_ilvl=2 list_marker=Some("【第１５条") ppr_rpr_fs=None text="その他あらゆるハラスメントの禁】"
```

## Critical observation

3a4f has MULTIPLE paragraphs with `<w:pStyle w:val="3"/>`. Some
are correctly detected (style_id="3" with full numPr + list_marker),
**but pi=132 (the drift origin) is NOT detected** — Oxi sees
`style_id=None, num_id=None, list_marker=None`.

The OOXML for wi=173 is:
```xml
<w:p w14:paraId="3F412A3D" ...>
  <w:pPr><w:pStyle w:val="3"/></w:pPr>
  <w:bookmarkStart w:id="92" w:name="_Toc490569347"/>
  <w:bookmarkStart w:id="93" w:name="_Toc490569635"/>
  <w:bookmarkStart w:id="94" w:name="_Toc490570086"/>
  ...
```

pStyle="3" IS present in the OOXML. But Oxi's parser doesn't
attach it to the IR for this specific paragraph.

## Mystery: where does ppr_rpr_fs=14.0 come from?

The OOXML for wi=173 has no explicit `<w:sz>` in pPr/rPr. Yet
Oxi reports `ppr_rpr_fs=Some(14.0)`. Possible sources:
- Heading-3 style cascade (but probe says style_id=None — would
  not inherit through it)
- Linked character style `<w:link w:val="30"/>` on heading-3
  (style "30" might have sz=28)
- Some other style inheritance

## Why h=36 instead of h=18

Without style_id and numPr, Oxi falls into a different code path
than "normal empty paragraph" — likely treats fs=14 (somehow
inherited) with line_spacing that yields 36pt rather than the
expected ~18-20pt.

Need further instrumentation to identify the exact line_height
calc path producing 36pt for fs=14 empty paragraph.

## What S192 should do

### Step 1: identify the trigger for selective pStyle detection
Why does pi=132 lose its pStyle="3" but other heading-3 paras
keep it? Hypotheses:
- bookmarkStart elements interfere with pPr parsing
- pPr position in paragraph (before/after bookmarks)
- Specific paraId/rsid attributes

Test: add probe at parser layer to log when pStyle is detected
vs missed for heading-3 paragraphs.

### Step 2: identify where 14pt comes from
If style_id=None, the 14pt must come from elsewhere. Possible:
- linked character style "30" 
- runs that exist but somehow contribute font_size to ppr_rpr

### Step 3: identify line_height calc producing 36pt
Add probe at all line_height entry points (line_height,
line_height_inner, line_height_for_line_inner, layout_paragraph's
line accumulation) to find which one yields 36pt for this para.

### Step 4: fix per identified path

This is now a multi-session investigation. S179-191 pattern
continues: locate bug → minimal repro → falsify → next angle.

## What S191 ships

- This findings doc
- No code change. Baseline preserved.

## Pointers

- Related: [[session190-3a4f-pi132-drift-attribution]] (where pi=132 was first attributed),
  [[session189-ct-g-h-numpr-zero-height]],
  [[session188-chapter-title-repro-falsified]],
  [[session187-3a4f-drift-traced-to-14pt-bold]]

## Cumulative status

- S178 ship +0.0053
- S179-191 no-ship-layout (13 consecutive)
- 3a4f investigation: 6 sessions, pi=132 attribution + new finding
  (pStyle detection failure)
- Baseline: mean IoU 0.9400, Phase 1 53/55 since fe1fabc
