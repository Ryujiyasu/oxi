# Changelog

## How versions are numbered

Since 0.9.0 the version number is the **mean SSIM against Microsoft Word on the current
frozen blind sets**, over the pages Oxi and Word both draw — fifty English and fifty Japanese
documents that nothing has been tuned against, scored on Word's own 150 DPI render of the same
file: `0.9.0` means the two-language mean is 0.90 (0.924 / 0.892, two-decimal truncation of
0.908). The penalized mean, which scores every page Oxi adds or drops as zero, is reported
beside it in every release (0.911 / 0.866 for 0.9.0). A blind set is spent the moment its
number is written down, so the next release is measured on a new one frozen beforehand.
`1.0` is the project's stop condition, not a maturity label — it means no blind document is
distinguishable from Word's output.

0.8.2 to 0.8.9 used the penalized mean as the number (blind-J's, 0.889, would have read
0.8.8), and 0.8.0 the floor of the tuned development corpus (no document under 0.80). The
changes are recorded here so the numbers are not read as one series.

---

## 0.9.4 — 2026-12-07

A month and about 1,200 commits after 0.9.0 — 177 of them layout fixes, each derived from a
Word measurement — plus the browser VBA host, spreadsheet and PowerPoint work. Engine
`f7dc3fb8`.

### Rendering fidelity — head-to-head final, frozen before measurement

Eleven open-source engines were run on a spent blind set; the five best met Oxi on two sets
frozen before any engine opened them: **blind-N**, 49 English documents from docx-corpus by
the SHA-order rule (`pipeline_data/FROZEN_BLIND_N.md`; one of 50 dropped because Word failed
to export it), and **blind-M**, 100 Japanese documents from Common Crawl
(`FROZEN_BLIND_M.md`). Every engine converted every document to PDF from its own command
line; ground truth is Microsoft Word's 150 DPI render (Microsoft 365 16.0.20625.20174).
Mean SSIM on common pages / penalized (missing pages score 0) / page counts equal to Word's.

| Engine | English (49) | Japanese (100) |
|---|---|---|
| **Oxidocs 0.9.4** | **0.928 / 0.908 / 44** | **0.955 / 0.929 / 93** |
| F-Office 0.4.2 | 0.988 / 0.981 / 47 | 0.955 / 0.905 / 86 |
| ChristopherVR/ooxml 2.12.0 | 0.939 / 0.923 / 45 | 0.838 / 0.752 / 76 |
| WordCraft 0.20.1 | 0.934 / 0.933 / 48 | 0.831 / 0.739 / 73 |
| docxide-pdf 0.23.0 | 0.919 / 0.904 / 43 | 0.899 / 0.834 / 82 |
| wordinweb 854d57b8 | 0.822 / 0.789 / 38 | 0.819 / 0.713 / 67 |

Common-page two-language mean 0.9415 → **0.9.4** (penalized 0.918). In English F-Office is
clearly first and closer to Word than Oxi on 46 of 49 documents; Oxi is fourth. In Japanese
Oxi and F-Office are level on common pages (0.9554 / 0.9547) and Oxi is ahead penalized,
matching Word's page count on 93 of 100. The worst Oxi documents in both languages are
one-page documents drawn on two pages. blind-M is a different population from the
docx-corpus sets, so its number starts a new series rather than continuing blind-J's.

### What changed since 0.9.0

- **Layout**: ideographic-space, kana and symbol spacing under balanced widths and grid
  charSpace; table-cell punctuation squeeze and hanging; split-row continuation (widows,
  trailing empty paragraphs, closing rules); vertical text (sideways Latin and half-width
  forms, column-end hanging, ruby); floating-table placement and lanes; Han fallback to
  PMingLiU as current Word does; design-width advances summed as cumulative twips;
  automatic hyphenation
- **PDF / CLI**: tracked changes in Word's final view; comment balloons hidden; synthetic
  italic and bold for East Asian faces as Word draws them; CMYK JPEGs colour-managed; metafile
  pictures rotated and their East Asian faces embedded; Symbol private-use characters mapped
- **PowerPoint**: default-style, colour, table-style and autofit indirections resolved in the
  parser; colour-modifier arithmetic matched to PowerPoint
- **Spreadsheets and VBA**: formula engine and browser VBA host extended against Excel COM

---

## 0.9.0 — 2026-11-04

Nine days and 126 commits after 0.8.9, most of them layout fixes each derived from a Word
measurement (a probe document varying one property at a time, read back from Word's own PDF).
Engine `58eb49d1`.

### Rendering fidelity — blind-J, frozen 2026-11-03 before measurement

Fifty English and fifty Japanese documents that nothing had touched, drawn by the declared
SHA-order rule (`pipeline_data/FROZEN_BLIND_J.md`), scored against Microsoft Word's own
150 DPI render (Microsoft 365 16.0.20527.20088, one fresh Word process per document). Every
engine was updated to its latest public release on the measurement day. Mean SSIM on common
pages / penalized (missing pages score 0) / page counts equal to Word's.

| Engine | English (50) | Japanese (50) |
|---|---|---|
| **Oxi 0.9.0** | **0.924 / 0.911 / 46** | **0.892 / 0.866 / 45** |
| ONLYOFFICE 10.0.0 | 0.921 / 0.901 / 43 | 0.770 / 0.747 / 42 |
| LibreOffice 26.8.2.2 | 0.889 / 0.868 / 44 | 0.807 / 0.789 / 42 |
| WordCraft 0.15.0 | 0.886 / 0.854 / 40 | 0.789 / 0.753 / 39 |
| SILURUS @silurus/ooxml 0.89.7 | 0.863 / 0.830 / 40 | 0.805 / 0.734 / 34 |
| GenOffice e1f50e90 | 0.847 / 0.818 / 41 | 0.801 / 0.717 / 32 (49 scored) |
| Polaris Office 11.115.233 | 0.823 / 0.771 / 34 | 0.812 / 0.732 / 33 |
| ibisOffice 0.8.5 | 0.801 / 0.766 / 36 | 0.825 / 0.789 / 43 |
| BetterOffice @betteroffice/docx 0.5.1 | 0.774 / 0.654 / 30 | 0.756 / 0.679 / 35 |
| eigenpal @eigenpal/docx-editor-react 1.9.0 | 0.759 / 0.698 / 34 | 0.744 / 0.701 / 37 |
| OfficeCLI 1.0.160 (`--render html`) | 0.753 / 0.483 / 23 | 0.745 / 0.544 / 28 |

Common-page two-language mean 0.9078 → **0.9.0** (see "How versions are numbered": the
penalized mean, 0.8887, is the 0.8.x definition). Oxi is first in both languages. In English
the lead over ONLYOFFICE (0.003) is inside the ±0.02 one sample carries, and document by
document ONLYOFFICE is closer to Word on 30 of 50; in Japanese Oxi leads ibisOffice by 0.067
and is closer to Word than every other engine on at least 39 of 50 documents. Page breaks are
the weak point in both: the worst documents in each language are one-page documents Oxi
spreads onto two.

### What changed since 0.8.9

- **Text boxes and shapes**: Office cloud fonts drawn; shape shadows, compound and dashed
  outlines; boxes aligned by their effect extent and centred on their laid-out content;
  overflow clipped where Word clips it; upright and quarter-turned insets; tate-chu-yoko in
  vertical boxes; VML chart groups, freeform paths, default-filled frames and absolute VML
  text boxes; tables inside text boxes; SmartArt and charts drawn from the data Word saves
- **Line height and baselines**: a line mixing faces takes the union of their boxes (single
  spacing, compatible-spacing text boxes, atLeast lines); an empty `atLeast 0` line on a line
  grid is sized by its ASCII face; whitespace runs do not move a grid line's centring or
  baseline; run shading and borders sized to the run's own line; a style's character scale
  (`w:w`) inherited
- **Tables**: fixed-layout and positioned tables no longer clamped to the text column;
  percentage-width fixed tables sized to their share; auto tables with no widths sized by
  content; split rows moved whole when a cell would keep nothing; cell lines without
  whitespace-only runs; compound cell borders
- **Line breaking and Japanese typography**: middle dots and paired punctuation at line start
  and before brackets; line-final ？／！ pulled in; spaces shrunk on justified Latin lines in
  CJK documents; CJK lines wrapped beside anchored floats
- **Headers, footers and pages**: floating footer pictures; drawings inside header/footer
  content controls; page borders; mirror margins; header frames by page parity
- **Tools**: `oxi serve` keeps fonts and metrics loaded across conversions; docx → DoclingDocument
  export with page and bbox provenance; benchmarks run blind to Word's saved page breaks

---

## 0.8.9 — 2026-10-26

Twenty-three days and 219 commits after 0.8.2, 145 of them layout fixes each derived from a
Word measurement (a probe document varying one property at a time, read back from Word's own
PDF). Engine `77605bde`.

### Rendering fidelity — blind-I, frozen 2026-10-25 before measurement

Fifty English and fifty Japanese documents that nothing had touched, drawn by the declared
SHA-order rule (`pipeline_data/FROZEN_BLIND_I.md`), scored against Microsoft Word's own
150 DPI render (Microsoft 365 16.0.20430.20182, one fresh Word process per document). Every
engine was updated to its latest public release on the measurement day, and two engines that
appeared since 0.8.2 were added: WordCraft and ibisOffice. Mean SSIM on common pages /
penalized (missing pages score 0) / page counts equal to Word's.

| Engine | English (50) | Japanese (50) |
|---|---|---|
| ONLYOFFICE 10.0.0 | **0.909 / 0.888** / 42 (49 scored) | 0.790 / 0.734 / 38 |
| **Oxi 0.8.9** | 0.903 / 0.883 / **47** | **0.905 / 0.899 / 47** |
| WordCraft 0.10.0 | 0.885 / 0.857 / 41 | 0.827 / 0.749 / 37 |
| LibreOffice 26.8.1.1 | 0.864 / 0.828 / 39 | 0.831 / 0.789 / 41 |
| SILURUS @silurus/ooxml 0.89.4 | 0.842 / 0.806 / 41 | 0.821 / 0.719 / 31 (48 scored) |
| Polaris Office 11.115 | 0.830 / 0.813 / 35 (44 scored) | 0.848 / 0.826 / 46 |
| GenOffice 28cee5ca | 0.815 / 0.747 / 35 (49 scored) | 0.825 / 0.737 / 34 |
| ibisOffice 0.8.4 | 0.783 / 0.706 / 33 | 0.819 / 0.776 / 41 |
| OfficeCLI 1.0.158 (`--render html`) | 0.770 / 0.443 / 14 | 0.810 / 0.629 / 32 |
| BetterOffice @betteroffice/docx 0.4.3 | 0.767 / 0.636 / 26 | 0.785 / 0.675 / 34 |
| eigenpal @eigenpal/docx-editor-react 1.9.0 | 0.756 / 0.704 / 33 | 0.768 / 0.694 / 36 |

Penalized two-language mean 0.8907 → **0.8.9**. Document by document, Oxi is closer to Word
than LibreOffice on 30 of 50 English and 43 of 50 Japanese documents; in English, ONLYOFFICE
(37 of 50) and WordCraft (34 of 50) win more documents than Oxi does, so Oxi's English mean
rests on having fewer bad documents rather than on winning the typical one. In Japanese,
Polaris Office is second (0.848) and within one document of Oxi on page breaks; Oxi is closer
to Word on 40 of 50. Polaris Office has no command line and is driven through its window; the
driver was fixed before any Polaris number was read (the save dialog had moved, and a leftover
window took the next document's keystrokes), and six English documents it would not export
are counted as not rendered. GenOffice's first run opened every file as a blank page (its newest
build takes the file as a one-shot URL, the harness passed bytes); that run was discarded
before scoring and redone.

### What changed since 0.8.2

- **Line census to zero**: on the hundred blind-G documents, no first-page line is more than
  2pt from Word's (246 such lines when the census started on 2026-10-02)
- **Line breaking**: Word's full standard kinsoku set; kinsoku off for `w:kinsoku=0` and for
  East Asian text in a non-Japanese/Chinese/Korean language; half-width ､｡ hang; the
  autoSpaceDE gap beside half-width katakana; justified-line squeeze of a Latin word's own gap
- **Tables**: exact-height rows keep their height for vertical alignment and when they close a
  vertical merge; a floating table's bottom border takes room below it; tblpYSpec placement;
  ＭＳ-face cell lines estimated at the exact line they render with; table-style basedOn chains
- **Text boxes and shapes**: text inset by half the outline width, grouped boxes included;
  text-shadow line growth for small runs and empty paragraphs
- **Paragraphs**: snapToGrid=0 empty paragraphs on a typed grid; numbering markers in a
  declared-charset Arial Unicode MS; middle dot breaking under an East Asian hint
- **Measurement**: the Word truth for every gate and blind set is now taken on the new
  measurement PC with one Word process per document (Word caches missing-face substitutes
  per process, which had leaked between documents)

---

## 0.8.2 — 2026-10-02

Forty days and 1,360 commits after 0.8.0, almost all of them layout: the Word engine now
derives its rules from measured Word behaviour on every blind rotation since (E, F, G) and
from a page-1 line census over a hundred wild documents. Engine `17d1d0a4`.

### Rendering fidelity — blind-H, frozen 2026-10-02 before measurement

Fifty English and fifty Japanese documents that no gate, probe, census or agent had
touched, drawn by the declared SHA-order rule (`pipeline_data/FROZEN_BLIND_H.md`), every
engine rendering the same files, scored against Microsoft Word's own 150 DPI render
(Microsoft 365 16.0.20430.20092). Mean SSIM on common pages / penalized (missing pages
score 0) / page counts equal to Word's.

| Engine | English (50) | Japanese (50) |
|---|---|---|
| ONLYOFFICE 9.3.1.8 | **0.918 / 0.912 / 48** | 0.787 / 0.746 / 39 |
| **Oxi 0.8.2** | 0.874 / 0.845 / 43 | **0.857 / 0.809 / 41** |
| LibreOffice 26.8.0.3 | 0.858 / 0.838 / 42 | 0.807 / 0.714 / 32 |
| Polaris Office 11.115 | 0.827 / 0.792 / 41 (49 scored) | 0.828 / 0.768 / 37 (48 scored) |
| GenOffice 6a241c4 | 0.772 / 0.737 / 39 | 0.800 / 0.696 / 29 (48 scored) |
| SILURUS @silurus/ooxml 0.86.1 | 0.762 / 0.726 / 35 (48 scored) | 0.819 / 0.741 / 34 (47 scored) |
| eigenpal @eigenpal/docx-editor-react 1.9.0 | 0.739 / 0.672 / 30 | 0.761 / 0.654 / 29 (49 scored) |

Head-to-head against LibreOffice, Oxi is closer to Word on 32 of 50 English and 41 of 50
Japanese documents. The worst Oxi document scores 0.579 (English) and 0.551 (Japanese; every
engine is in the 0.50s on that one). BetterOffice and OfficeCLI, the two
remaining engines of the 0.8.0 comparison, were not completed on this rotation (the host ran
out of memory during their browser renders); a blind set is reported once, so their columns
stay empty.

### What changed since 0.8.0

- **Floating objects**: text flows beside page/margin-anchored pictures and into lanes as
  narrow as Word allows; tblpY without vertAnchor is measured from the top margin; floating
  tables break between rows and keep footnotes with their lines
- **Headers and footers**: an ink-less header reserves its line only when its paragraph is
  "touched" (direct formatting or a second paragraph) — the same law the footer already had
- **Ruby**: distributeLetter / distributeSpace placement, wide-ruby base distribution, body
  ruby line height and raise, mixed-size baselines on the character grid
- **Line placement**: atLeast Latin lines seat on their descent; CJK lines seat by their
  largest East Asian run; firstLineChars draws the cached twips; justify shrink allowance
  derived from 7,599 measured Word lines (space 25% / last word 0.35)
- **Tables**: per-cell row splitting, tblPrEx row borders, compat-15 autofit, keepNext
  before a table, CJK row page-bottom rules, grid cells with inline images
- **Symbols and fonts**: w16se symEx runs, Segoe UI Symbol / Emoji advance widths,
  fontTable altName substitution
- **Build**: the four giant layout methods got their own codegen units (crate build halved);
  pre-commit checks are memory-staged (`tools/metrics/precommit.sh`)

### Gates in this release

- Pagination oracle (per-paragraph page match against Word): development corpus **96/96**;
  the declared 1,115-document strict set (every rotated blind set included) **1,115/1,115**;
  blind-G at its measurement 94/100, now 100/100 as a development pool
- Page-1 line census (Blind-G, 98 documents, glyph-dump baselines vs Word PDF): 65 documents
  with no line more than 2pt off, 246 lines off across the other 33 — the next work queue
- SSIM sentinel 369 documents / 1,113 pages; adversarial probes; PPTX render gate; spreadsheet
  oracles; `cargo test` (572) and `cargo clippy` in CI

### Known limits

- The version number is now the blind-set penalized mean, not a floor: the worst blind-H documents
  score 0.579 (English) and 0.551 (Japanese), and the tuned development sentinel (275 real
  documents, mean 0.947) has a real-document floor of 0.658
- ONLYOFFICE remains ahead on English within-page pixels (0.918 vs 0.874)
- Thirty-three Blind-G documents still have page-1 lines more than 2pt from Word's
- The .xlsx and .pptx engines are younger than the .docx one and gated on narrower corpora

### Install

`cargo install oxidocs-cli`, `npm install @oxidocs/wasm`, the `oxidocs-*` crates on crates.io,
and desktop installers from GitHub Releases (the desktop app keeps its own version line, `desktop-v0.8.x`, because its auto-updater only moves forward).

---

## 0.8.0 — 2026-08-24

First tagged release. The floor reached 0.80 on 2026-07-14 and has held since: over the
235 development documents currently scored against stored Word renders, the lowest-scoring
one is at **0.8018** and the mean is 0.9591 per document.

### Rendering fidelity

Measured against Microsoft Office's own renders at 150 DPI, on **blind sets frozen before
measurement and never fixed against** (details in [README](README.md#layout-accuracy-vs-microsoft-word)):

| Blind set | Oxi | best other engine measured |
|---|---|---|
| English, 50 documents | **0.875** mean SSIM, **48/50** page counts match Word | ONLYOFFICE 0.902 / 41 of 50 |
| Japanese, 50 documents | **0.842** mean SSIM, 43/50 page counts match Word | LibreOffice 0.816 / 41 of 50 |
| PowerPoint, 48 decks | **0.953** mean SSIM, 48/48 slide counts match | LibreOffice 0.913 |

Oxi places page breaks better than any engine measured on both Word corpora, leads outright
on Japanese and on PowerPoint, is a statistical tie with LibreOffice on English within-page
pixels, and trails ONLYOFFICE there by 0.027.

### What is in the box

- **.docx** — parser, layout engine and renderer built against Word as ground truth,
  including Japanese typography as a first-class target: JIS X 4051 kinsoku, character
  grid (docGrid), vertical writing with tate-chu-yoko, ruby, warichu, emphasis marks
- **.pptx** — parser, IR and renderer: slide-master placeholder inheritance, group
  transforms, embedded fonts, preset geometry, tables, charts
- **.xlsx** — parser, IR, renderer, and a dependency-graph formula engine (61 functions)
  whose recalculation is diffed against Excel's own cached results across 285 real workbooks
- **Browser VBA host** — workbook macros run client-side: 95 members across 11 host
  objects, each derived from and A/B-verified against real Excel COM behaviour
- **PDF** — parsing, text extraction and generation; hanko (Japanese digital stamps) with
  PAdES signatures
- **Round-trip editing** — .docx / .xlsx / .pptx edits patch only the changed XML text
  nodes inside the original ZIP; a no-edit save is byte-identical, and that is a test
- **Distribution** — WebAssembly bindings and a Canvas editor, a CLI (`oxidocs`) and a
  Tauri desktop app. All processing is client-side; nothing leaves the device

### Gates in this release

- Pagination oracle: per-paragraph page match against Word on the 96-document development
  corpus — **96/96**
- SSIM regression sentinel: 238 documents pixel-compared against stored Word renders
- Adversarial probe harness: 95 synthetic documents gated against real Word output
- PPTX render gate: 40 development decks (886 slides) against PowerPoint's own render
  (mean SSIM 0.957), plus 156 probe decks byte-compared and a determinism check
- Spreadsheet oracles: 285 workbooks recalculated against Excel's cached results; row
  heights agree with Excel on 281 of them
- Golden parse suite: 504 real-world files, 100% parse success
- `cargo test`, `cargo clippy` and the WebAssembly build now run in CI on every push

### Known limits

- The development-corpus floor is 0.8018 — the lowest-scoring document families are
  Latin justified wrap, form-heavy tables, and vector shape groups
- ONLYOFFICE remains ahead on English within-page pixels (0.902 vs 0.875)
- The .xlsx and .pptx layout engines are younger than the .docx one and are gated on
  narrower corpora
- No IME support in the browser editor yet; .odt rendering is not implemented
- Nothing is published to crates.io / npm / PyPI yet — build from source, or use the
  desktop app and the web demo
