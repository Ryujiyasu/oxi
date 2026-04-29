# Word COM measurement snapshot — Tick 2-3 pixel/UIA pass

Generated 2026-04-25 against Word 16.0. Companion to `README.md` (object-model pass) and `comments_tracked_changes_pixels.json` (raw data).

## Purpose

The object-model pass (`comments_tracked_changes_com.json`) confirms that Word *parses* our 10 fixtures correctly. It says nothing about how Word *renders* them. R-* renderer rows depend on geometry and color the object model doesn't expose: author RGB, balloon rectangle, balloon background tint, strike-through Y, etc.

This pass renders each fixture via `Document.ExportAsFixedFormat(Item=wdExportDocumentWithMarkup)` to PDF, rasterizes page 1 at 150 DPI via PyMuPDF, and pixel-samples the rendered output.

## Key findings (Word 16.0 default theme, English UI, fresh user profile)

### Author ink RGB (R-01 / R-02 / R-03)

Sampled by finding the most-saturated dark pixel within a 12pt × 14pt window starting at each `Revision.Range.Information(WD_HORIZONTAL/VERTICAL_POSITION_RELATIVE_TO_PAGE)`:

| Author          | Hex     | RGB           | Confirmed in fixtures               |
|-----------------|---------|---------------|-------------------------------------|
| Alice Reviewer  | #D03337 | (208, 51, 55) | fixture_05, 06, 07, 10, 11, 12      |
| Bob Reviewer    | #5B2C90 | (91, 44, 144) | fixture_10, 12                      |
| Carol Reviewer  | #478103 | (71, 129, 3)  | fixture_12 (R65 2026-04-29)         |

These are **author-rotation palette slots 0, 1, and 2** — not author-specific colors. Word picks them by the order authors appear, not by name. The third author (Carol) lands on slot 2 (olive green); the first two slots remain confirmed as Alice's red and Bob's purple. Slots 3..7 still need a 6+ author fixture or per-slot probe.

**Move-revision quirk**: `<w:moveFrom>` and `<w:moveTo>` always render in **green (#2B6033, RGB (43, 96, 51))** regardless of author. Confirmed in fixture_08. The move green is **distinct from palette slot 2** (#478103, olive) — earlier `REVISION_AUTHOR_PALETTE` placeholders conflated the two; R65 (2026-04-29) split them. R-11 hard-codes the move green; author rotation does NOT apply to moves.

**rPrChange (fixture_09)**: the underlying text is **not author-tinted** — it renders as the new property (bold black in fixture_09). The author signal is in a separate right-margin "Formatting" balloon. R-12 matches this: the property-change author tint applies only to the balloon, not the inline text.

### Balloon geometry (R-05 / R-09)

`Document.Window(1).View.RevisionsBalloonWidth` reports **266.4pt** but actual rendered widths differ:

| Fixture | State                   | Width (pt) | Left (pt) | Right (pt) | Top (pt) | Height (pt) |
|---------|-------------------------|-----------:|----------:|-----------:|---------:|------------:|
| 01      | unresolved single       |      293.8 |     297.6 |      591.4 |    157.4 |        13.4 |
| 02      | unresolved + reply      |      293.8 |     297.6 |      591.4 |    157.4 |        27.4 |
| 03      | resolved (`done="1"`)   |      190.1 |     401.3 |      591.4 |    157.4 |        13.4 |
| 04      | unresolved multi-para   |      293.8 |     297.6 |      591.4 |    191.5 |        13.4 |

Observations:

- **Right edge ≈ page width − 4pt** for all balloons (591.4 ≈ 595.3 − 3.9). Word treats the page edge as the balloon's right extent.
- **Resolved balloons are narrower** (190.1pt vs 293.8pt unresolved). Word draws resolved ones as a compact box → R-09 must use the smaller width when `done=true`.
- **Reply balloon (fixture_02) is taller** (27.4pt vs 13.4pt for a single comment) — the parent + reply pair share one balloon stacked vertically.
- **Multi-para range (fixture_04)** balloon top is at y=191.5pt vs y=157.4pt for single-line scope — Word shifts the balloon down to align with the *visible centroid* of the spanned range, not the first line.
- **Body width is reduced** when balloons are present. Fixture_01 body text at y=340 spans x=117–423px (~147pt wide), well under the original ~451pt body width without comments. Renderers must reflow text to the narrower body width.

### R68 (2026-04-29) — Word vs Oxi balloon geometry diff

Comparing the table above against `cargo run --example layout_json` output for the same four fixtures:

| Field            | Word (measured) | Oxi (emitted) | Diff      | Status                                                  |
|------------------|----------------:|--------------:|----------:|---------------------------------------------------------|
| `balloon_width`  |   293.76 / 190.1|  293.8 / 190.1|  ≤ 0.04pt | OK — rounding only.                                     |
| `balloon_left`   |   297.6 / 401.3 |  297.5 / 401.3|  ≤ 0.1pt  | OK — 0.04pt = page_w precision difference.              |
| `balloon_top` (fx01) | 157.4pt     | 74.0pt        | **−83.4pt** | **Body-Y reflow not implemented**: Word pushes the body line ~83pt down when markup is on; Oxi anchors the balloon at the un-reflowed body Y. Fixture_05 (no comments) renders body at y=75.4pt as expected; fixture_01 renders Word's body at y=157.5pt (= +82pt). The 82pt is white space in the PDF — Word reserves it for the comments-pane chrome the rasterized output omits. Open question: does Word's interactive UI render the body at y=75pt and only PDF-export shifts it? Confirm before changing layout. |
| `balloon_height` (fx01)| 13.4pt    | 52.0pt        | **+38.6pt** | **Bounding-box over-estimate**: Oxi's `balloon_height = outer_pad + chip_h + section_pad + body_h + outer_pad` ≈ 52pt; Word's measured height is the body-content height alone (~13pt). Affects `stack_balloon_ys` — adjacent balloons stack farther apart than Word would. Renderer-side actual draw size may differ from the bounding box, so the visual mismatch may be limited to stacking gaps. |

**Methodology lesson (R68 reinforces R65/R66)**: width / left geometry was COM-confirmed already (R65 path) and matches at the rounding floor. The two remaining diffs (top-Y, height) belong to the *visual* axis the COM API doesn't expose — same class of "stored-vs-rendered" gap as R66's double-styling. Pixel pass surfaces them; whether to fix them depends on whether Word's interactive UI matches the PDF rasterized output (open per R68).

### Balloon background tint (R-09)

The leftmost non-white pixel inside each balloon (the balloon's connecting-line / fill at the left edge):

| Fixture | Background RGB (sampled) | Hex      | Note                                         |
|---------|--------------------------|----------|----------------------------------------------|
| 01      | (250, 230, 231)          | #FAE6E7  | Alice unresolved — light tint of #D03337     |
| 02      | (244, 207, 209)          | #F4CFD1  | Reply pair — slightly darker (line stack)    |
| 03      | (241, 237, 236)          | #F1EDEC  | **Resolved — desaturated to grey**           |
| 04      | (248, 224, 224)          | #F8E0E0  | Multi-para range — more saturated            |

R-09 ("resolved desaturation") is real: comparing fixture_01 (#FAE6E7) with fixture_03 (#F1EDEC) shows Word strips the red component for resolved comments — chroma drops from ~20 to ~5 while lightness stays the same.

### Inline ink Y offset (R-01 underline / R-03 strikethrough placement)

`ink_dy` is the distance from the COM-reported line top to the darkest sampled ink pixel (= the per-glyph visual top, ~ascender):

| Revision         | ink_dy (pt) |
|------------------|------------:|
| Insert           |       3.84  |
| Insert (07 ins1) |       3.84  |
| Insert (07 ins2) |       5.76  |
| Delete           |   4.80–5.76 |
| Move (08)        |       5.76  |
| Insert (Bob)     |       4.80  |
| Delete (Bob)     |       6.72  |

This is *not* the underline/strikethrough Y — it's the glyph ink offset. Strikethrough Y (~midline of x-height, typically `glyph_top + 0.4 × x-height`) and underline Y (~`glyph_baseline + 1pt`) need a dedicated horizontal-line probe. Defer to a follow-up tick: scan a thin horizontal strip at predicted Y values for a continuous pixel run > glyph width.

## Known limitations

- **fixture_09 ink_rgb = null.** rPrChange's body content rendered at y=335px in the PNG (= 161pt) but `Range.Information(WD_VERTICAL_POSITION_RELATIVE_TO_PAGE)` returned 72pt. Discrepancy traced to Word reserving extra Y for the right-margin "Formatting changed" balloon — the line top is logically at 72pt but visually pushed to 161pt. Not a real issue for R-12 (rPrChange does not author-tint inline text); leave as a known-acceptable null.
- **Strikethrough / underline Y not yet measured.** R-01 and R-03 need horizontal-line probes; this pass captures glyph ink position but not the marker line. Add to a follow-up tick when starting R-01.
- **Connector line (R-07) not measured.** Default Word setting is `RevisionsBalloonShowConnectingLines = True` but my pixel scan didn't sample the dotted connector — it sits between the body's right edge and the balloon's left edge in a thin strip we currently skip.
- **Author palette slots 2..7 unmeasured.** Need a 3-author + fixture to expose slot 2 (typically green); 4 authors for slot 3 (orange); etc. Two-author coverage is sufficient for R-02 v1.

## Outputs

| Path                                                                                  | Purpose                                            |
|---------------------------------------------------------------------------------------|----------------------------------------------------|
| `tools/metrics/output/comments_tracked_changes_pixels.json`                          | Raw per-fixture measurements                       |
| `tools/metrics/output/comments_tracked_changes_pdf/*.pdf`                            | Word's `Item=wdExportDocumentWithMarkup` PDFs      |
| `tools/metrics/output/comments_tracked_changes_png/*_p1.png`                         | 150 DPI rasterized first pages                     |
| `docs/spec/comments_tracked_changes/com_measurements/comments_tracked_changes_pixels.json` | Promoted snapshot for spec readers           |
| `docs/spec/comments_tracked_changes/com_measurements/PIXEL_PASS_README.md`           | This file                                          |

## Regeneration

```bash
python tools/metrics/measure_comments_tracked_changes_pixels.py
cp tools/metrics/output/comments_tracked_changes_pixels.json \
   docs/spec/comments_tracked_changes/com_measurements/comments_tracked_changes_pixels.json
```
