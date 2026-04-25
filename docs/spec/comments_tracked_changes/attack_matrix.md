# Attack matrix — Comments + Tracked Changes implementation

Phase 2 priority matrix for the `feat/comments-tracked-changes` mission. Each row is one discrete implementation task; columns capture why it sits where it does in the order.

Read together with:
- `comments_notes.md` / `revisions_notes.md` for element-level reference
- `inventory/README.md` for baseline usage (0 comments, 5 lone `w:del`s)
- `../../../tools/fixtures/comments_samples/` for minimal repros 01–10

## Legend

| Col                 | Values                                                | Meaning                                                              |
|---------------------|-------------------------------------------------------|----------------------------------------------------------------------|
| **Effort**          | XS / S / M / L                                        | ≈1h / ≈half-day / ≈1 day / ≈2+ days (parser-only tasks lean small)   |
| **Blast**           | isolated / parser / IR / renderer / cross-cutting     | Where a bug here would ripple                                         |
| **Fixture**         | 01–10 list                                            | Minimal repros that directly exercise this task                      |
| **COM-needed?**     | Y / N                                                 | Whether Word COM measurement is required before implementing         |
| **Baseline risk**   | none / low / med / high                               | Chance of degrading the existing SSIM baseline                       |

Baseline risk is **none** for virtually every row below — the 184-doc baseline exercises **0** comments and only 5 `<w:del>`s. This mission is Path B (`[confidence-merge]`) territory by construction.

## Parser rows (Phase 2.1)

| #    | Task                                                              | Effort | Blast     | Fixture    | COM? | Baseline risk | Notes                                                                     |
|------|-------------------------------------------------------------------|--------|-----------|------------|------|---------------|---------------------------------------------------------------------------|
| P-01 | Detect + parse `word/comments.xml` (bodies → `Comment{ id, author, date, initials, runs }`) | S     | parser    | 01,02,03,04 | N    | none          | **LANDED** 2026-04-25 — `initials` added to `ir::Comment`; surfaced on `Document.comments`. Unit + integration tests. |
| P-02 | Parse `commentRangeStart/End` + `commentReference` markers in `document.xml` and join to P-01 by `w:id` | S     | parser    | 01,02,03,04 | N    | none          | **LANDED** 2026-04-25 — `comment_references: Vec<String>` on `Run`; parse_run captures `<w:commentReference w:id="N"/>`. RangeStart/End were pre-existing. |
| P-03 | Parse `<w:ins>` wrapper — flatten children into runs with `RevisionKind::Inserted` attached | S     | parser    | 05,07,10    | N    | none          | **LANDED** 2026-04-25 — `Run::tracked_change.change_type="insert"`, author/date/pair_id preserved. Integration tests on 05/07. |
| P-04 | Parse `<w:del>` wrapper + convert inner `<w:delText>` → `Run::text` with `RevisionKind::Deleted` | S     | parser    | 06,07,10    | N    | none          | **LANDED** 2026-04-25 — `change_type="delete"`, delText preserved as Run.text. Integration tests on 06/07. |
| P-05 | Parse `<w:moveFrom>` / `<w:moveTo>` + `moveFromRangeStart/End` / `moveToRangeStart/End` pairing | M     | parser    | 08          | N    | none          | **LANDED** 2026-04-25 (wrapper content). `change_type="moveFrom"/"moveTo"`, wrapper `w:id` → `pair_id`. Range markers (empty elements w/ `w:name`) not yet parsed — R-11 walks them from raw XML if needed. |
| P-06 | Parse `<w:rPrChange>` — store `PriorProperty::Rpr(prior_rpr)` on the owning run | XS     | parser    | 09          | N    | none          | **LANDED** 2026-04-25 — `Run.rpr_change: Option<PropertyChange>`; carries id/author/date + `prior_run_style` (boxed). Fixes silent bug where prior rPr merged into current style. |
| P-07 | Parse `<w:pPrChange>` — store prior `<w:pPr>` on the paragraph    | XS     | parser    | —          | N    | none          | **LANDED** 2026-04-25 — `Paragraph.ppr_change: Option<PropertyChange>` with boxed `prior_paragraph_style`. Silent-bug fix mirrors P-06 (inner jc/ind/spacing would else overwrite current style). Unit-tested with inline XML (no fixture in 10-doc set). |
| P-08 | Parse remaining `*PrChange` elements (`tblPrChange`, `trPrChange`, `tcPrChange`, `sectPrChange`, `tblGridChange`, `numberingChange`) | S     | parser    | —          | N    | none          | **LANDED** 2026-04-25 — silent-drain via shared `drain_element` helper. All 6 *PrChange variants intercepted in their respective property parsers. Documented silent-bug class confirmed in 6 places; IR-emission deferred (no renderer consumer). |
| P-09 | Parse paragraph-mark ins/del via `pPr/rPr/ins` or `pPr/rPr/del` and flag paragraph as block-ins / block-del | S     | parser    | —          | N    | none          | **LANDED** 2026-04-25 — `Paragraph.paragraph_mark_revision: Option<TrackedChange>`. Detection inside pPr/rPr sub-loop; captures change_type/author/date/pair_id. 2 unit tests. |
| P-10 | Parse `word/commentsExtended.xml` → attach `resolved: bool` + parent pointer to Comments by `paraId` | S     | parser    | 02,03       | N    | none          | **LANDED** 2026-04-25 — `parse_comments_extended_xml` merges `resolved` + `parent_para_id` + `para_id` onto `Comment`. Accepts both `paraIdParent` and legacy `parentParaId`. |
| P-11 | Parse `word/commentsIds.xml` (`w16cid:commentId`) — store durable IDs on Comments for round-trip | XS     | parser    | —          | N    | none          | **LANDED** 2026-04-25 — `Comment.durable_id: Option<String>`; parse_comments_ids_xml joins by paraId. Accepts both `durableId` and legacy `id` attributes. Unit-tested (no fixture has this part). |
| P-12 | Parse `word/people.xml` → `authors: Map<name, Person{providerId, userId, presence}>` | XS     | parser    | 10          | N    | none          | **LANDED** 2026-04-25 — `ir::Person{author, provider_id, user_id}`; surfaced on `Document.people` in document order (palette-friendly). |

## IR / model rows (Phase 2.1 late)

| #    | Task                                                              | Effort | Blast     | Fixture    | COM? | Baseline risk | Notes                                                                     |
|------|-------------------------------------------------------------------|--------|-----------|------------|------|---------------|---------------------------------------------------------------------------|
| I-01 | Add `Comment` struct to `oxidocs-core` IR with fields per `comments_notes.md` §3                                                | XS     | IR        | —          | N    | none          | **DONE** — covered by P-01/P-10/P-11. `ir::Comment{id, author, date, initials, para_id, parent_para_id, resolved, durable_id, blocks}`. |
| I-02 | Add `RevisionKind` enum + `Run::revisions: SmallVec<[RevisionKind; 1]>` (see `revisions_notes.md` §8 sketch)                   | S      | IR        | —          | N    | none          | **DEFERRED** — current shape `Run.tracked_change: Option<TrackedChange>` + `Run.rpr_change: Option<PropertyChange>` covers every case the renderer needs today; multiple-revisions-per-run is rare and unused in baseline. SmallVec refactor revisited only if a renderer requires it. |
| I-03 | Add author table at document level: `authors: Vec<Author { display, color_index }>` + stable color-index assignment            | S      | IR        | 10         | N    | none          | **LANDED** 2026-04-25 — `Document.authors: Vec<Author>` derived from people.xml + comment authors + run revision authors in deterministic first-seen order. Color index = position. |
| I-04 | Reveal mode toggle in render config: `ShowRevisions::{All, Simple, Original, Final}`                                           | S      | IR        | —          | N    | none          | **LANDED** 2026-04-25 — `ir::ShowRevisions` enum (default `All`); serde snake_case. Not yet wired into a render config struct (no renderer consumer). |

## Renderer rows (Phase 2.2)

| #    | Task                                                              | Effort | Blast     | Fixture    | COM? | Baseline risk | Notes                                                                     |
|------|-------------------------------------------------------------------|--------|-----------|------------|------|---------------|---------------------------------------------------------------------------|
| R-01 | Draw `<w:ins>` runs with single underline in author color                                                                       | S      | renderer  | 05,07,10   | Y    | none          | **LANDED** 2026-04-25 — `apply_revision_styling` pre-pass on `LayoutEngine::layout` mutates `Run.style` to set `underline=true` + author-palette color. Underline thickness/Y use Word's existing single-underline primitive — exact pixel position deferred until R-07 horizontal-line probe. |
| R-02 | Implement author-color palette (Word default rotation: red/blue/green/purple/…)                                                 | S      | renderer  | 10         | Y    | none          | **PARTIALLY LANDED** 2026-04-25 — `REVISION_AUTHOR_PALETTE` constant in `crates/oxidocs-core/src/layout/mod.rs` ships 8 slots; slots 0/1 COM-confirmed (#D03337 Alice, #5B2C90 Bob), slots 2-7 use Word's documented rotation pending COM confirmation with a 3+ author fixture. |
| R-03 | Draw `<w:del>` runs with strikethrough in author color                                                                          | S      | renderer  | 06,07,10   | Y    | none          | **LANDED** 2026-04-25 — same `apply_revision_styling` pre-pass sets `strikethrough=true` + author-palette color for `change_type="delete"` runs. CJK strikethrough Y still pending a horizontal-line probe (separate tick); Latin coverage validated by fixture_06/fixture_10 layout tests. |
| R-04 | Draw range highlight between `commentRangeStart/End` (background fill in author tint)                                           | M      | renderer  | 01,04      | Y    | none          | **LANDED** 2026-04-25 — `apply_comment_range_highlighting` pre-pass walks runs in doc order, maintains an open-comment-id set, stamps `style.highlight` on runs between start/end. `COMMENT_HIGHLIGHT_TINT_PALETTE` ships 8 slots (slot 0 = #FAE6E7 COM-confirmed Alice). Parser fixed to create an anchor run when `<w:commentRangeStart>` appears before any real run (fixture_04's start-of-paragraph case). Spans paragraph and table-cell boundaries. |
| R-05 | Draw comment balloon in right margin, anchored to `commentReference` Y                                                          | L      | renderer  | 01,02,03,04 | Y    | none          | **LANDED** 2026-04-25 — sub-iterations all complete: R-05a enum variants, R-05b body-width compression (293.8 + 24pt), R-05c single-balloon emit, R-05d stacking helper, R-05e dotted connector, R-05f reply fold-in via `Comment.parent_para_id`, R-05g GDI rendering (rounded rect + author header + body + indented replies), R-05h resolved desat (#FAE6E7 → #F1EDEC, 293.8 → 190.1pt width). All 4 comment fixtures render visibly. Design: `r05_balloon_design.md`. |
| R-06 | Balloon stacking algorithm (overlap prevention)                                                                                 | M      | renderer  | 01+04 (multi-comment layout) | Y | none          | **LANDED** 2026-04-25 — sub-iteration of R-05 (R-05d). Pure helper `stack_balloon_ys` sorts by anchor_y and pushes overlapping balloons down by `BALLOON_STACK_GAP=6pt`. Unit-tested with 3 dedicated tests. |
| R-07 | Connector line between `commentReference` and balloon                                                                           | S      | renderer  | 01         | Y    | none          | **LANDED** 2026-04-25 — sub-iteration R-05e. `LayoutContent::BalloonConnector` emitted from each balloon's anchor to the balloon's left edge. GDI renderer draws via `PS_DOT` pen at 1pt grey (#808080). v1 uses uniform grey rather than per-author tint. |
| R-08 | Reply thread stacking inside a single balloon (nested indent)                                                                   | S      | renderer  | 02         | Y    | none          | **LANDED** 2026-04-25 — sub-iteration R-05f. Replies (Comment.parent_para_id matches a parent.para_id) fold into parent Balloon's `replies: Vec<BalloonReply>` rather than emit standalone Balloons. GDI renderer indents each reply ~10pt with its own author chip. |
| R-09 | Resolved (w15:done=1) desaturation                                                                                              | XS     | renderer  | 03         | Y    | none          | **LANDED** 2026-04-25 — both halves now in place. In-line range tint uses `COMMENT_HIGHLIGHT_RESOLVED_PALETTE` (slot 0 #F1EDEC COM-confirmed); balloon side uses the same palette via `comment_balloon_fill(idx, resolved=true)` and the narrower 190.1pt resolved width. fixture_03 visually confirmed: grey balloon + grey range tint vs fixture_01's pink. |
| R-10 | Margin change bar on lines containing any revision                                                                              | M      | renderer  | 05,06,07,09,10 | Y | none          | **LANDED** 2026-04-25 — emitted in `layout_paragraph` per line: when any fragment's source run carries `tracked_change`, push a thin (1.5pt × line_height) `BoxRect` at `start_x − 12pt` filled `#424242`. Single bar per line regardless of fragment count. Independent of author color so multi-author lines still get one unambiguous bar. |
| R-11 | `<w:moveFrom>` / `<w:moveTo>` visual (double-strike / double-underline OR arrow notation)                                       | M      | renderer  | 08         | Y    | none          | **PARTIALLY LANDED** 2026-04-25 — `apply_revision_styling` emits SINGLE strikethrough/underline in fixed green (#2B6033, COM-confirmed). Word's default uses *double* lines; v1 ships single-line + green ink to be visually distinguishable from a normal author-color del/ins. Upgrade to double-styling when an `underline_style="double"` primitive is added to the renderer. |
| R-12 | `<w:rPrChange>` rendered by applying current `rPr` + emitting a margin balloon "formatting changed" annotation                   | M      | renderer  | 09         | Y    | none          | **MINIMAL DONE** 2026-04-25 — inline rendering of the run uses the new (current) rPr unchanged: P-06 stored `prior_run_style` on `Run.rpr_change` without merging it into the current style, so fixture_09's "Now bold (was plain)." renders as bold black (matches Word's default markup view). Margin balloon annotation depends on R-05 balloon infrastructure; deferred. |
| R-13 | Other `*PrChange` visualisations                                                                                                | M      | renderer  | —          | Y    | low           | Defer until post-v1                                                        |

## Settings + UX rows (Phase 2.3)

| #    | Task                                                              | Effort | Blast     | Fixture    | COM? | Baseline risk | Notes                                                                     |
|------|-------------------------------------------------------------------|--------|-----------|------------|------|---------------|---------------------------------------------------------------------------|
| S-01 | `show_comments: bool` render toggle (global + per-render-call)                                                                  | XS     | renderer  | 01–04      | N    | none          | **LANDED** 2026-04-25 — `LayoutEngine::with_show_comments(bool)` builder method. When false: skips `apply_comment_range_highlighting` pre-pass, sets balloon_column_width to 0 (no body compression), skips balloon emission post-pass. Tracked-change rendering (R-01 etc.) untouched — that's S-02's domain. |
| S-02 | `show_revisions: ShowRevisions` render toggle (uses I-04)                                                                       | S      | renderer  | 05–10      | N    | none          | **LANDED** 2026-04-25 — `LayoutEngine::with_show_revisions(ShowRevisions)`. All 4 modes wired: `All` (default, full markup), `Simple` (margin change bar only — strips parser's pre-applied underline/strike+red, keeps tracked_change so R-10 fires), `Original` (drops ins/moveTo, keeps del/moveFrom as plain text), `Final` (drops del/moveFrom, keeps ins/moveTo as plain text). 3 layout tests cover Final/Original/Simple. |
| S-03 | Accept/reject commands on IR (`accept_all()` / `reject_all()` / `accept_revision(id)` / `reject_revision(id)`)                   | M      | cross-cut | 05–10      | N    | low           | **LANDED** 2026-04-25 — new `oxidocs_core::revisions` module exposes 4 free functions that mutate `&mut Document`. Accept removes del/moveFrom and clears tracked_change on ins/moveTo; Reject inverse. Per-id variants filter on `tracked_change.pair_id`. Recurses through `Block::Table` cells. 3 unit tests on fixture_07. |
| S-04 | UI affordances (Canvas editor popover, right-margin pane, etc.)                                                                 | L      | renderer  | —          | N    | low           | Out of scope for Phase 2; dedicated sprint                                 |

## Recommended execution order

1. **P-01 → P-12** in listed order. Parser rows are independent per file; each can land as its own commit with its own Path B confidence note.
2. **I-01 → I-04** once parser shape is stable.
3. **R-01 / R-03 / R-04** first (cheapest renderer wins for bottom-5 baseline — still none, but these exercise the most fixtures).
4. **R-02** (author palette) before R-10 (change bar) because R-10 needs author → color lookup for tint.
5. **R-05 / R-06 / R-07** together — balloon rendering is cohesive.
6. **R-08 / R-09 / R-11 / R-12** are independent and can parallelise.
7. **S-01 / S-02** at any point after R-01.
8. **S-03 / S-04** end of Phase 2 or deferred.

## Tick 2-3 deferred COM checklist

Before any R-* row starts, run the Tick 2-3 COM measurement (deferred pending a live Word session) on these fixtures:

| Measurement target                     | Fixture | Captures                                                                              |
|----------------------------------------|---------|---------------------------------------------------------------------------------------|
| Balloon x-offset + width               | 01      | Right-margin inset, balloon width, border width                                       |
| Connector line style                   | 01      | Dotted pattern, colour, endpoint offsets                                              |
| Range highlight colour + opacity       | 01, 04  | Exact fill RGBA, behaviour when range spans line breaks                                |
| Reply stacking                         | 02      | Indent offset for child balloon, vertical gap                                          |
| Resolved rendering                     | 03      | Desaturation factor, border/fill changes                                               |
| Multi-paragraph range edge handling    | 04      | Highlight on empty paragraph rows? Gutter behaviour?                                   |
| Ins underline style + colour           | 05      | Thickness, baseline offset, colour = author colour                                     |
| Del strikethrough style + colour       | 06      | Thickness, Y position (CJK vs Latin), colour = author colour                           |
| Ins + del interleaving order           | 07      | Left-to-right rendering order inside paragraph                                         |
| Move visual (default vs arrow)         | 08      | Default style chosen by Word on this OS; arrow geometry                                |
| rPrChange visualisation                | 09      | Is there a margin indicator? What shows in the run itself?                             |
| Author palette (Alice vs Bob)          | 10      | Exact colours used for two distinct authors; assignment order                          |

Emit measurements to `tools/metrics/output/comments_tracked_changes_com.json` and document in a new RESEARCH_LOG entry tagged `com-measured`.
