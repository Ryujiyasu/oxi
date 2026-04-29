# Phase 2 closeout — feat/comments-tracked-changes

Snapshot of the comments + tracked-changes implementation as of 2026-04-25 (end of session). Read together with `INDEX.md`, `attack_matrix.md`, `r05_balloon_design.md`, and the `com_measurements/` folder.

## What landed

### Phase 1 (pre-session) — assets

- 184-document baseline scanned: 0 docs with comments.xml, 5 docs with single `<w:del>`. See `inventory/README.md`.
- 10 minimal-repro fixtures hand-authored. See `tools/fixtures/comments_samples/`.
- ECMA-376 §17.13.1 (comments) + §17.13.5 (revisions) spec notes — `comments_notes.md`, `revisions_notes.md`.
- 33-row attack matrix prioritising 12 parser + 4 IR + 13 renderer + 4 settings rows.

### Phase 2.1 (pre-session) — parser + IR

Already merged at session start (commit 022855a):

| Row | Status | What it ships |
|----|--------|---------------|
| P-01 | LANDED | `word/comments.xml` → `Document.comments: Vec<Comment>` with id/author/initials/date |
| P-02 | LANDED | `commentRangeStart/End` + `commentReference` markers on `Run` |
| P-03 | LANDED | `<w:ins>` → `Run.tracked_change.change_type = "insert"` |
| P-04 | LANDED | `<w:del>` → `Run.tracked_change.change_type = "delete"` (text preserved from `<w:delText>`) |
| P-05 | LANDED | `<w:moveFrom>` / `<w:moveTo>` wrappers → `change_type = "moveFrom" / "moveTo"`, `pair_id` joins |
| P-06 | LANDED | `<w:rPrChange>` → `Run.rpr_change: Option<PropertyChange>` |
| P-07 | LANDED | `<w:pPrChange>` → `Paragraph.ppr_change: Option<PropertyChange>` |
| P-08 | LANDED | `tblPrChange / trPrChange / tcPrChange / sectPrChange / tblGridChange / numberingChange` silent-drained |
| P-09 | LANDED | `<w:pPr>/<w:rPr>/<w:ins\|del>` → `Paragraph.paragraph_mark_revision` |
| P-10 | LANDED | `commentsExtended.xml` → `resolved` + `parent_para_id` on `Comment` |
| P-11 | LANDED | `commentsIds.xml` → `Comment.durable_id` |
| P-12 | LANDED | `people.xml` → `Document.people: Vec<Person>` |
| I-01 | LANDED | `Comment` struct on Document |
| I-02 | DEFERRED | `Run::revisions: SmallVec<[RevisionKind; 1]>` — current single-pointer shape sufficient |
| I-03 | LANDED | `Document.authors: Vec<Author>` palette in deterministic first-seen order |
| I-04 | LANDED | `ir::ShowRevisions::{All, Simple, Original, Final}` |

### This session — Phase 2.2 (renderer) + Phase 2.3 (settings)

| Row | Status | Mechanism |
|----|--------|-----------|
| R-01 | LANDED | `apply_revision_styling` pre-pass mutates `Run.style` to add underline + author-palette color on insert runs |
| R-02 | PARTIAL | 8-slot `REVISION_AUTHOR_PALETTE`; slots 0/1 (#D03337 Alice, #5B2C90 Bob) COM-confirmed via pixel pass |
| R-03 | LANDED | Same pre-pass adds strikethrough + author color on delete runs |
| R-04 | LANDED | `apply_comment_range_highlighting` pre-pass walks runs maintaining open-comment-id set; stamps `style.highlight` on runs strictly between `commentRangeStart` / `End`. Parser fix: anchor-run fallback for start-of-paragraph markers |
| R-05 | LANDED | Body width compresses by 293.8 + 24pt when `doc.comments` non-empty; per-page post-pass emits `LayoutContent::Balloon` anchored to the rendered Y of each `commentRangeStart`; stacking helper prevents overlap |
| R-06 | LANDED | Pure `stack_balloon_ys(positions, gap)` helper in R-05's emission path |
| R-07 | LANDED | `LayoutContent::BalloonConnector` emitted alongside each balloon; GDI renderer draws via `PS_DOT` pen at 1pt grey |
| R-08 | LANDED | Replies fold into parent `Balloon.replies: Vec<BalloonReply>` via `parent_para_id` join (not as standalone balloons) |
| R-09 | LANDED | Both halves: in-line range tint switches to `COMMENT_HIGHLIGHT_RESOLVED_PALETTE` (slot 0 #F1EDEC) when `Comment.resolved=true`; balloon side uses `comment_balloon_fill(idx, resolved)` for the same palette and the narrower 190.1pt resolved width |
| R-10 | LANDED | Per-line margin change bar (`BoxRect`, 1.5pt × line height, fill `#424242`) emitted in `layout_paragraph` when ANY of the 4 IR revision pointers is set on the line: `Run.tracked_change`, `Run.rpr_change`, `Paragraph.ppr_change`, `Paragraph.paragraph_mark_revision` |
| R-11 | LANDED | Move runs render in fixed green (#2B6033) regardless of author. v2 (R66, 2026-04-29) ships **double** strikethrough on moveFrom and **double** underline on moveTo. Pixel-confirmed against fixture_08: two full-width green lines at y=164/167 (strike) and y=220/222 (underline), 1pt apart. |
| R-12 | LANDED | `<w:rPrChange>` runs render with the new properties (P-06 stores prior_run_style without merging). v2 (R67, 2026-04-29) extends `emit_balloons_for_layout_page` to walk runs for `rpr_change` and emit a narrow (resolved-width) margin balloon anchored at the paragraph's first-rendered Y, with body `"Formatted: <diff>"`. The diff is built by `describe_rpr_diff` comparing prior_run_style against the run's current style — covers bold, italic, underline, strikethrough, color, font_size, and font_family (R71 extension via fixture_14). R-12 v3 (R69, 2026-04-29) extends to paragraph-level: walks `ppr_change` and emits the same balloon shape with `describe_ppr_diff` for indent_left/right/first_line, line_spacing, space_before/after. R-12 v3.5 (R72, 2026-04-29) adds the alignment axis via a new `prior_alignment` field on PropertyChange (Paragraph.alignment lives outside ParagraphStyle). Synthetic cid prefix `pprchange:` distinguishes paragraph balloons from `rprchange:` run balloons. R-12 is gated on `ShowRevisions::All` (suppressed in Simple/Original/Final views). Pixel-confirmed against fixture_09 PNG: balloon column at x≈401pt, top y≈158pt. |
| R-13 | DEFERRED | Other PrChange visualizations — per attack-matrix |
| S-01 | LANDED | `LayoutEngine::with_show_comments(bool)` builder |
| S-02 | LANDED | `LayoutEngine::with_show_revisions(ShowRevisions)` — all 4 modes wired |
| S-03 | LANDED | `oxidocs_core::revisions::{accept_all, reject_all, accept_revision, reject_revision}` |
| S-04 | OUT-OF-SCOPE | Editor balloon UI — explicitly deferred to a future sprint |

## Test coverage

- 32 layout integration tests in `crates/oxidocs-core/tests/comments_fixtures.rs`.
- 3 pure-function unit tests in `crates/oxidocs-core/src/layout/mod.rs::tests` (the `stack_balloon_ys` helper).
- All 32 + 3 pass cleanly. Pre-existing `kinsoku::test_line_start_prohibited` lib failure is unrelated and predates this branch.

## Visual confirmation

GDI renderer rebuild + render of all 10 fixtures: `tools/metrics/output/oxi_render_check/*.png`. Quick visual inventory:

| Fixture | What it shows |
|--------|----------------|
| 01 | "brown fox" pink range tint, 2-line wrapped body, pink balloon with full Alice "Is 'brown' needed here?", grey dotted connector |
| 02 | "color matters" pink range tint, balloon with parent "Why?" + indented "Following up." reply |
| 03 | "has been reviewed" GREY (resolved) range tint, narrower GREY balloon "Looks good." |
| 04 | All 3 paragraphs pink-tinted, balloon "Applies to all three paragraphs." next to paragraph 1 |
| 05 | "INSERTED TEXT" red+underline, dark grey margin change bar |
| 06 | "DELETED TEXT" red+strikethrough, change bar |
| 07 | ins1/ins2 red+underline, del1 red+strikethrough, change bar |
| 08 | moveFrom + moveTo both green (move-quirk), strike/underline respectively |
| 09 | "Now bold (was plain)." bold black, change bar |
| 10 | Alice "ALICE ADD" red+underline (slot 0), Bob "BOB REMOVE" purple+strikethrough (slot 1) |

## COM-confirmed measurements

See `com_measurements/PIXEL_PASS_README.md`. Highlights:

- Author RGB: Alice = `#D03337`, Bob = `#5B2C90`. Move = `#2B6033` (regardless of author).
- Balloon width: 293.8pt unresolved / 190.1pt resolved.
- Balloon right edge: `page_width − 4pt`.
- Balloon top: aligned with `Comment.Scope.Start` (NOT `Comment.Reference`).
- Resolved tint: Alice unresolved BG `#FAE6E7` → resolved `#F1EDEC` (chroma drops ~20→5, lightness preserved).
- Body width is reduced when balloons are present (Word reflows the body, not the headers/footers/footnotes).

## Architecture overview

The full pipeline for a commented + revised document, top to bottom:

```
parse_docx
  ├─> ir::Document {pages, comments, people, authors, ...}
  └─> Run.tracked_change / rpr_change / comment_range_start / etc. populated

LayoutEngine::for_document(&doc).layout(&doc)
  ├─> doc_resolved = doc.clone()                                 (Phase 1: clone)
  ├─> resolve_fit_text_page(...)                                  (existing)
  ├─> apply_revision_styling(&mut doc_resolved)                   (R-01/R-03/R-11) [if All]
  │       └─> filter_runs_for_show_revisions / strip_parser_revision_styling
  │           if ShowRevisions::Original/Final/Simple              (S-02)
  ├─> apply_comment_range_highlighting(&mut doc_resolved)          (R-04/R-09 in-line) [if show_comments]
  ├─> for each IR page: layout_page(...)                            (with body-width compression if comments)
  │       └─> emits LayoutContent::Text + per-line BoxRect change bar (R-10)
  ├─> emit_balloons_for_layout_page(...)                           (R-05/R-06/R-07/R-08/R-09 balloon) [if show_comments]
  └─> Post-layout: PAGE/NUMPAGES field substitution                (existing)
```

S-01 (`with_show_comments`) gates the comment-related passes.
S-02 (`with_show_revisions`) gates the revision-display branch.
S-03 (`revisions::accept_all` etc.) is a separate IR-mutation API; bypasses LayoutEngine.

## Known limitations

1. **Bottom-N SSIM impact**: zero on local 51-doc and oxi-main 184-doc baselines (verified twice — neither baseline contains comments and the 5 `<w:del>` docs are not in the local set). Real-world commented documents may shift SSIM noticeably; Path A merge gate cannot evaluate without a comment-bearing baseline.
2. **Balloon body height estimate**: char-count × avg-glyph-width, not GDI-measured wrap. Long comment bodies in narrow (resolved 190pt) balloons may still under-allocate; pixel-tune per case.
3. **Connector start point**: uses `commentRangeStart` line top, not glyph baseline — visually a few pt above the actual text. Acceptable for v1.
4. **Connector color**: uniform grey #808080 in renderer (overrides the layout-supplied per-author hex). Word's actual behavior unconfirmed; pixel-tune later.
5. ~~**R-11 move visualization**~~ — LANDED 2026-04-29 (R66). moveFrom now sets `double_strikethrough=true`, moveTo sets `underline_style="double"`. The GDI renderer extends its existing single-line strikethrough emission to draw two parallel lines when `double_strikethrough` is set, matching Word's pixel pattern (1pt gap, line above + line below the single-strike Y).
6. ~~**R-12 margin balloon**~~ — LANDED 2026-04-29 (R67). `emit_balloons_for_layout_page` now also walks `rpr_change` runs and emits a narrow `LayoutContent::Balloon` whose body is built from `describe_rpr_diff(prior_run_style, current_style)`. Renderer changes: none — re-uses the existing balloon variant via a synthetic `cid` prefix `"rprchange:p<paragraph_index>:<change_id>"`. Gated on `ShowRevisions::All` and `show_comments=true`.
7. **R-13 other PrChange**: deferred per attack-matrix.
8. **S-04 UI affordances**: out of scope per attack-matrix; future Canvas editor sprint.
9. **Pixel-pass ground truth slots 2-7**: COM-confirmed for slots 0 (Alice / Bob), 1 (Bob), **2 (Carol — measured 2026-04-29 via fixture_12 R65 = `#478103`, replacing the placeholder `#2B6033`)**. Slots 3-7 still placeholders pending a 6+ author fixture or per-slot probe. The earlier conflation of slot 2 with the move-revision green (`#2B6033`) has been corrected: those are distinct colors in Word.
10. **Headers/footers/footnotes/textbox balloon emission**: pre-passes (apply_revision_styling, apply_comment_range_highlighting, etc.) walk those locations now via `for_each_block_tree`, but the balloon emit-loop (`emit_balloons_for_layout_page`) is body-only. Comments anchored in those regions don't yet get balloons.

## Files changed in this session

20 tracked + 5 new untracked.

| Bucket | Files |
|--------|-------|
| Layout & rendering | `crates/oxidocs-core/src/layout/mod.rs`, `tools/oxi-gdi-renderer/src/main.rs`, `crates/oxi-cli/src/main.rs`, `crates/oxi-wasm/src/lib.rs`, `crates/oxidocs-core/examples/{dump_docx,layout_json}.rs` |
| Parser | `crates/oxidocs-core/src/parser/ooxml.rs` (commentRange anchor-run fallback) |
| New module | `crates/oxidocs-core/src/revisions.rs` (S-03) + `lib.rs` re-export |
| Tests | `crates/oxidocs-core/tests/comments_fixtures.rs` (10 → 32 tests) |
| Fixtures | `tools/fixtures/comments_samples/build_comments_samples.py` (content-type fix) + 3 regenerated `.docx` |
| Measurement | `tools/metrics/measure_comments_tracked_changes_com.py`, new `..._pixels.py` |
| Spec docs | INDEX.md, attack_matrix.md, com_measurements/README.md, new PIXEL_PASS_README.md, new r05_balloon_design.md, new this file |
| Coordination | RESEARCH_LOG.md, AGENTS_STATE.json |

## Next dedicated session candidates

In rough priority order, none blocking:

1. **Header/footer/footnote balloon emission** — extend `emit_balloons_for_layout_page` to walk those regions. Requires per-region body-width tracking.
2. ~~**Word-rendered ground truth comparison**~~ — LANDED 2026-04-29 (R65 + R68). R65 ran the revisions side and surfaced the slot-2 correction (`#2B6033` → `#478103`). R68 ran the comments-balloon side on fixture_01-04: width / left match Word within ≤ 0.1pt, and two diffs are documented in `com_measurements/PIXEL_PASS_README.md` for follow-up — `balloon_top` Y differs by ~83pt (Word reflows body downward in the PDF rasterization; unclear whether interactive UI does the same), and `balloon_height` over-estimates by ~38pt (Oxi's bounding box includes chip + outer pad while Word's measurement is body-content-height only). Both diffs are *measurement findings*, not blocking ship targets — the renderer's visual output may match Word even when the bounding box doesn't.
3. ~~**CJK-body revision fixture**~~ — LANDED 2026-04-29 (R63). `fixture_11_cjk_revisions.docx` covers MS Mincho 24pt with one ins + one del. Two integration tests pin the parser-side text + tracked-change roundtrip and the layout-side R-01/R-03 styling on per-glyph CJK fragments. Strikethrough Y at the actual GDI render layer is not asserted in cargo (renderer pixel-Y belongs to a future round); the fixture instead pins the prerequisite that the IR + layout pre-pass treat CJK identically to Latin.
4. **3+ author fixture** — Oxi-side LANDED 2026-04-29 (R64). `fixture_12_three_reviewers.docx` has Alice ins / Bob del / Carol ins, with people.xml seeding all three. Two integration tests pin the palette assignment (Alice→0, Bob→1, Carol→2) and the layout coloring (Alice `#D03337`, Bob `#5B2C90`, Carol `#2B6033`). The Word-side ground-truth pixel sample for slot 2 (`#2B6033`) is the remaining half — the fixture exists now to be sampled in a future Word render pass.
5. **R-12 margin balloon** — extend balloon infrastructure to anchor on rPrChange runs (not just `Comment.scope`).
6. ~~**R-11 double-styling**~~ — LANDED 2026-04-29 (R66). See ship row above; covered by `LayoutContent::Text.double_strikethrough` plumbed through layout, GDI renderer's existing `underline_style == "double"` branch + new strikethrough double branch.
7. **Parser-side legacy cleanup** — remove the redundant `style.underline=true` + `FF0000` pre-applied on ins/del runs at parse time. Now duplicated by R-01 pre-pass; helpers in `filter_runs_for_show_revisions` and `strip_parser_revision_styling` exist purely to clean up after this legacy shape.

Phase 2 functional work is complete. Future sessions should treat this branch as ready for review / merge.
