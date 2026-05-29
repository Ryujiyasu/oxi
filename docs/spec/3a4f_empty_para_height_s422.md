# 3a4f — empty-paragraph height model divergence (S422, 2026-05-29)

Continuation of the 3a4f arc (S186-S192). After the ed025 chain resolved
(S408/S419/S421, Phase 1 → 54/55), 3a4f is the LONE remaining Phase 1 fail
(0.9757) AND the largest Phase 2 IoU debt (0.7919, 1602 matched paras).

## Root cause (advances S190's single-para localization)

S190 localized the drift to pi=132 (one empty body paragraph, Oxi h=36 vs
Word 26.5, +9.5pt OVER). S422 shows the problem is SYSTEMIC, not a single
paragraph, and the sign has flipped in places after intervening fixes.

Phase 2 IoU debt breakdown (element_iou_diff/3a4f9fbe1a83.json):
- 1602 matched paras, mean iou_pos = 0.7919.
- **182 paras at iou_pos = 0** (|dy| > h, no Y overlap) — dominate the debt.
- 267 paras < 0.5 IoU; only 483 ≥ 0.99.
- **303 paras with |word_h − oxi_h| > 3pt — ALL on empty paragraphs.**
  149 Oxi-UNDER, 154 Oxi-OVER (not a uniform bias → model divergence).

Oxi empty-para height clusters at **72pt (= 4 × 18pt line)** while Word's
varies widely. Top mismatch signatures (word_h, oxi_h, count):
```
wh=90  oh=72  ×19   (Word 5 lines, Oxi capped 4)
wh=108 oh=72  ×11   (Word 6, Oxi 4)
wh=144.5 oh=72 ×6   (Word 8, Oxi 4)
wh=14  oh=72  ×10   (Word <1 line, Oxi 4 — OVER)
wh=43  oh=36  ×11
wh=29  oh=36  ×14   (OVER)
wh=18  oh=9   ×18   (table empty)
wh=47  oh=54  ×9    (OVER)
```

Interpretation: Oxi's empty-paragraph height computation does NOT match
Word's. Oxi appears to gravitate to 72pt (4 lines) for many multi-line
empty paras, whereas Word allocates the true empty-line count (5/6/8 lines
→ 90/108/144) in some cases and far less (14pt) in others. The cumulative
effect: on pages 11-12 Oxi runs ~53pt higher than Word (dy −17.5 → −53),
pushing content a page earlier (the 39 Phase 1 −1-delta paras), and the
non-uniform per-page residual tanks iou_pos (median_dy is only 0.5, so the
gate's median-offset correction barely helps — the drift is localized, not
global).

## Why no single fix

Both OVER (154) and UNDER (149) mismatches exist across 12+ distinct
(word_h, oxi_h) signatures. There is no toggle: Word's empty-para height
depends on factors Oxi models differently (explicit spacing before/after,
line rules, contextual line count, possibly bookmark/field-only paras).
A fix requires COM-measuring Word's empty-para height determinants across
the signature classes and rebuilding Oxi's empty-para height path to match.

## Matcher-artifact caveat (Phase 1)

The first Phase 1 −1 (word_i=243, page 12→11) is likely a matcher artifact
(ed025 S399 pattern): 243 "採用、異動については…" sits between d0 neighbors
241/245 on the same Word page 12, but matched an Oxi page-11 para with
similar "採用、異動" text (the diff shows word_i=243 oxi_y=740 dy=+584 — a
cross-page mis-pair). The REAL drift is the contiguous run at word_i
1130-1152 (pages 35-36 → 34-35), driven by the accumulated empty-para
under-allocation.

## Next (S423+, focused multi-session)

1. Map diff word_i → body paragraph (account for interspersed tables) so
   the mismatched empty paras can be inspected in the XML.
2. COM-measure Word's height for representative empty paras in each
   signature class (90/72, 108/72, 144/72, 14/72) — what pPr/spacing/line
   settings drive Word's value?
3. Rebuild Oxi's empty-para height computation to match; verify the
   page-11/12 and 35/36 drift closes (Phase 1 → 55/55) and Phase 2 IoU
   rises (3a4f is ~50% of total IoU debt per S185).

No layout change in S422. Baseline preserved: Phase 1 54/55 0.9996,
Phase 2 0.9651, oxidocs-core lib 142/0/6.

---

# S423 addendum — per-para height is uniform 18pt; divergence is SPAN LENGTH

COM-measured every empty paragraph in 3a4f (temp-copy workaround: the
original file fails Documents.Open — protected-view/lock; copying to %TEMP%
opens fine, 2515 paras). Tool: `tools/metrics/_s423_empty_para_height.py`.

## Word empty-para height is UNIFORM ~18pt

Rendered height (Information(6) gap to next para, same page) for single
empty paras: 18.0 (×393), 17.2 (×76), 18.8 (×50) — all ≈ one 10.5pt line.
Properties are constant: space_before=0, space_after=0, line_spacing=12,
rule=single, font=10.5pt. So Word's per-empty-para height is NOT the
variable — it is 18pt/line, same as Oxi's.

## The divergence is the NUMBER of empty lines in a consecutive span

The IoU's wh=90/108/126/144 are CONSECUTIVE-EMPTY-PARAGRAPH spans
(5/6/7/8 × 18pt), not tall single paras. Matched-empty height histograms
(Word wh vs Oxi oh):
```
 h    Oxi  Word
 18   752  752   (match — single empties)
 36   252  232
 54   138  129
 72   130   63   ← Oxi OVER (caps here)
 90    17   46   ← Word longer spans
108     3   25
126     3   18
144     1    8
```
Oxi's spans top out around 72pt (4 lines); Word's grow to 90-144 (5-8).
65 spans where Word wh≥90 and Oxi is ≥9pt shorter. **They are spread
across ALL pages (2-94), NOT clustered near the TOC** — so this is a
systemic empty-paragraph handling difference, not a TOC-field artifact.

## Mechanism: Oxi emits ~one fewer empty paragraph in long runs

Per-para height matches (18pt), so the only way Oxi's span is shorter is
that Oxi renders FEWER empty paragraphs in the run than Word. This is the
body-paragraph analogue of the ed025 empty-cell-paragraph count issue
(S403/S404). Either the parser drops an empty `<w:p>` (e.g. bookmark/
field-only, or a trailing empty) or the layout collapses/caps a long
empty run.

## S424 (next): pin parser vs layout on ONE span

Pick one Word wh≥90 span (e.g. word_page 58-59, 3 each), map it to the
docx XML (count `<w:p>` with no text in that run) and to the Oxi IR / dump
(count empty paras Oxi emits there). If XML count == Word lines but Oxi IR
count is lower → parser drops empties; if IR count == XML but layout emits
fewer lines → layout collapse. Then fix the count so the spans match
(closes the cumulative drift → Phase 1 55/55, lifts 3a4f Phase 2 IoU).

No layout change in S423. Baseline preserved (Phase 1 54/55, Phase 2
0.9651, lib 142/0/6).

---

# S423 DECISIVE — the real root is FIELD/TOC expansion, not empty-para height

Counting paragraphs:
- Word renders **2515 paragraphs** (COM), **820 empty**.
- The docx XML has **2407 `<w:p>`**, **654 empty**.
- Word has **108 MORE paragraphs** than the literal XML, **166 more empty**.

The excess is **field-generated content** — chiefly the TOC field (S193
`3a4f_toc_field_discovery`), which Word expands into rendered entry/empty
paragraphs at layout time. Oxi parses only the literal 2407 `<w:p>` and
does NOT expand the field result, so it is missing ~108 rendered
paragraphs (many empty/short lines).

This reframes the whole 3a4f arc: the IoU debt (~50% of corpus total) and
the cumulative drift are NOT an empty-paragraph height bug — Word's and
Oxi's per-empty-para height both equal 18pt. They are a **field/TOC
result-rendering feature gap**: Word lays out the expanded field result;
Oxi does not. The "Oxi span is 4 lines, Word is 5-8" pattern is Word's
field expansion adding lines Oxi never emits.

## S424+ — field/TOC expansion (major feature, multi-session)

The fix is to render field results (TOC entries + their layout) in Oxi's
layout, matching Word's expansion. This is a substantial feature, not a
height tweak — consistent with 3a4f resisting the S186-S192 7-session arc
and remaining the lone Phase 1 fail + largest Phase 2 debt. Scope:
1. Identify which fields 3a4f contains (TOC, PAGEREF, etc.) and how many
   paragraphs each expands to in Word.
2. Decide Oxi's field-result model (parse cached field result `<w:fldSimple>`/
   `w:instrText` + `w:fldChar` result runs, or compute TOC from headings).
3. Lay out the expanded result so paragraph counts/positions match Word.

Until then, 3a4f's IoU/pagination gap is expected and not a regression.

---

# S424 CORRECTION — RETRACT the S423 field/TOC conclusion

Before implementing field expansion, an instrText inventory of 3a4f's XML
falsified the premise:

- **3a4f has NO TOC field.** instrText kinds: `eq` (×2), `REF` (×1),
  `\*` formatting, 2 index/custom (mojibake) — no "TOC". fldChar
  begin/separate/end = 3/1/3; fldSimple = 0.
- The 2515 (Word `doc.Paragraphs.Count`) vs 2407 (XML `<w:p>`) gap is NOT
  field expansion. It is confounded by **128 txbxContent + 182
  AlternateContent** and COM Paragraphs.Count semantics: w:p excluding
  mc:Fallback = 2375, still ≠ Word 2515 (Word +140). The COM count and the
  XML count are not directly comparable; the count is NOT a reliable signal.

So S423's "field/TOC result-rendering feature gap" root is **RETRACTED**.
No field/TOC implementation was done (correctly — it would have been
implementing from a falsified premise; cf. CLAUDE.md "never implement from
speculation"). The instrText inventory caught it.

## What still stands (directly measured)

The element_iou MATCHED-paragraph signal is real: on matched empty paras,
Word's consecutive-empty spans run longer (wh 90-144 = 5-8 lines) than
Oxi's (oh caps ~72 = 4 lines); 65 large-span unders across pages 2-94.
Per-empty-para height is 18pt for both. The ROOT of why Oxi's spans are
shorter is **RE-OPENED** — it is NOT TOC. Candidates now:
- textbox/shape (AlternateContent, VML) anchored content adding body
  height in Word that Oxi places differently;
- a genuine consecutive-empty-paragraph count/spacing difference in
  non-field content;
- space_before/after on specific empty paras that Oxi zeroes.

## S425 (next) — inspect a SPECIFIC span, not counts

Take one matched Word wh≥90 empty span (e.g. its word_i range from
element_iou_diff), map it to the literal XML region, and read exactly what
is there: how many `<w:p>`, their pPr spacing, any drawing/textbox anchors,
any `<w:br>`. Compare to Oxi's dump for the same region. Only then decide
the fix. Do NOT infer from `doc.Paragraphs.Count`.

---

# S425 — the diagnosis blocker is word_i↔XML↔IR MAPPING, not a single mechanism

Direct inspection of one Word wh≈90 span (COM pi=400→401, page 19):
- pi=400 (empty) y=102.8 → pi=401 (empty) y=192.8 = a 90pt gap for ONE
  empty paragraph. Properties: spBef=0, spAft=0, lineRule=single, ln=12,
  fs=10.5, InlineShapes=0. A normal empty para should be 18pt.
- The XML region around the following content para ("個人情報保護", byte
  79763) shows NO `<w:br>`, NO `<w:drawing>`, NO txbxContent, NO `<w:tbl>`,
  NO AlternateContent — just plain paragraphs.
- Corpus-wide, only 6 empty paras have any `<w:br>` (648 have none), so
  line-breaks are NOT the span source.

So the 90pt single-empty-para height has no visible cause in the apparent
XML region — which means the **COM `doc.Paragraphs(pi)` index does not map
cleanly to the literal XML `<w:p>` order** (tables, textbox stories,
AlternateContent, and floating anchors all perturb the order). Every
S422-S425 probe ultimately hit this mapping ambiguity:
- S422 height-model framing (metric-level, no mapping) — incomplete.
- S423 field/TOC (count-inferred) — RETRACTED (S424, no TOC).
- S425 span inspection — blocked: can't locate pi=400 in the XML.

## Conclusion / recommendation

3a4f cannot be diagnosed further by piecemeal COM probing. The prerequisite
is **alignment tooling** that maps, for every paragraph: COM index (pi) ↔
XML `<w:p>` (document order, table/textbox-aware) ↔ Oxi IR/dump index. With
that, a Word wh≥90 span can be pinned to exact XML and exact Oxi output to
see why Oxi's height differs. Without it, each probe mis-locates.

Options:
1. Build the pi↔XML↔IR alignment tool (a real prerequisite; reusable for
   any per-doc drift hunt), THEN resume 3a4f.
2. Treat 3a4f as a known-hard outlier and redirect: Phase 1 is already
   54/55 (3a4f is the lone fail; the gate is Phase 2), and 3a4f is one of
   several low-IoU docs — smaller docs (29dc6e, 31420af) may yield more
   per-session.

No layout change. Baseline preserved (Phase 1 54/55, Phase 2 0.9651,
lib 142/0/6).

---

# S426 — alignment tool built; 3a4f is genuinely multi-cause (hypotheses falsified)

Built `tools/metrics/para_align.py` (the alignment infrastructure): aligns
Word (pagination_word cache) ↔ XML main-story (body order, recurse tbl/sdt,
skip txbxContent/Fallback) by non-empty-paragraph text, brackets the empty
paras between anchors, and flags each gap's XML structure. This is reusable
for any per-doc drift hunt.

Findings with the tool + COM (StoryType / inTable / x):
- **169 gaps where Word enumerates +1 paragraph vs the XML main story**,
  dominantly w_gap=2 / x_gap=1, with NO br/drawing/pict/anchor/table flags
  in the gap.
- The "90pt empty span" (pi=400) is a TABLE boundary: pi=397-400 are
  inTable=True; pi=399 x=102.8 (left cell), pi=400 x=510.8 (right cell,
  y=102.8 = cell top). The y-backward (156→102.8) is Word enumerating
  doc.Paragraphs cell-row-major, not a real body gap.
- ALL 2515 paras are StoryType=1 (main text) — NOT textbox stories.
- `<w:framePr>` count = 0 — NOT text frames.
- Floating shapes: 89 behindDoc + wrapNone (no flow effect), 14 inline.

Hypotheses FALSIFIED across S422-S426:
- S422 empty-para height model — per-empty height is 18pt for both.
- S423 field/TOC expansion — RETRACTED (no TOC; S424).
- S426 textbox-story / framePr / table-cell-artifact-as-dominant — table
  paras actually align BETTER (mean iou_pos 0.80) than body paras (0.77);
  the debt is split across both, body slightly worse.

## Conclusion

3a4f is a genuinely MULTI-CAUSE hard document: the IoU debt (~50% of corpus)
is distributed across body AND table paragraphs, with a systematic
+1-paragraph-per-gap enumeration difference (169 gaps) that does not reduce
to a single fixable mechanism (not height, field, textbox, frame, or a
pure table artifact). This is consistent with the S186-S192 7-session arc
and S422-S426 both failing to find a single root.

The alignment tool now exists for future precise work (map word_i ↔ XML ↔
Oxi IR per paragraph). Recommend treating 3a4f as a known-hard outlier:
Phase 1 is 54/55 (3a4f the lone fail; the gate is Phase 2), and per-session
yield is higher on smaller low-IoU docs (29dc6e, 31420af) than on 3a4f's
distributed multi-cause debt.

No layout change S422-S426. Baseline preserved throughout (Phase 1 54/55
0.9996, Phase 2 0.9651, lib 142/0/6).
