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
| R-01 | Draw `<w:ins>` runs with single underline in author color                                                                       | S      | renderer  | 05,07,10   | Y    | none          | Need COM sample of Word's underline thickness / position first             |
| R-02 | Implement author-color palette (Word default rotation: red/blue/green/purple/…)                                                 | S      | renderer  | 10         | Y    | none          | Capture Word's actual palette in Tick 2 COM measurement before implementing |
| R-03 | Draw `<w:del>` runs with strikethrough in author color                                                                          | S      | renderer  | 06,07,10   | Y    | none          | Strikethrough position in CJK text may differ from Latin; COM-verify       |
| R-04 | Draw range highlight between `commentRangeStart/End` (background fill in author tint)                                           | M      | renderer  | 01,04      | Y    | none          | Must compute after line wrapping; spans rows correctly                     |
| R-05 | Draw comment balloon in right margin, anchored to `commentReference` Y                                                          | L      | renderer  | 01,02,03,04 | Y    | none          | New rendering surface; widest new code                                    |
| R-06 | Balloon stacking algorithm (overlap prevention)                                                                                 | M      | renderer  | 01+04 (multi-comment layout) | Y | none          | Needs live COM comparison; not in spec                                    |
| R-07 | Connector line between `commentReference` and balloon                                                                           | S      | renderer  | 01         | Y    | none          | Dotted line in balloon color                                               |
| R-08 | Reply thread stacking inside a single balloon (nested indent)                                                                   | S      | renderer  | 02         | Y    | none          | Uses P-10 parent-pointer output                                            |
| R-09 | Resolved (w15:done=1) desaturation                                                                                              | XS     | renderer  | 03         | Y    | none          | 50% opacity + grey tint per Word observed                                  |
| R-10 | Margin change bar on lines containing any revision                                                                              | M      | renderer  | 05,06,07,09,10 | Y | none          | Left margin by default; configurable                                      |
| R-11 | `<w:moveFrom>` / `<w:moveTo>` visual (double-strike / double-underline OR arrow notation)                                       | M      | renderer  | 08         | Y    | none          | Word's default is double-styling; arrow notation is an option              |
| R-12 | `<w:rPrChange>` rendered by applying current `rPr` + emitting a margin balloon "formatting changed" annotation                   | M      | renderer  | 09         | Y    | none          | Full balloon is optional for v1; minimal = just render new props          |
| R-13 | Other `*PrChange` visualisations                                                                                                | M      | renderer  | —          | Y    | low           | Defer until post-v1                                                        |

## Settings + UX rows (Phase 2.3)

| #    | Task                                                              | Effort | Blast     | Fixture    | COM? | Baseline risk | Notes                                                                     |
|------|-------------------------------------------------------------------|--------|-----------|------------|------|---------------|---------------------------------------------------------------------------|
| S-01 | `show_comments: bool` render toggle (global + per-render-call)                                                                  | XS     | renderer  | 01–04      | N    | none          | Hide balloons + highlights when off                                        |
| S-02 | `show_revisions: ShowRevisions` render toggle (uses I-04)                                                                       | S      | renderer  | 05–10      | N    | none          | `Final` strips ins-wrappers, keeps ins-children; `Original` mirror           |
| S-03 | Accept/reject commands on IR (`accept_all()` / `reject_all()` / `accept_revision(id)` / `reject_revision(id)`)                   | M      | cross-cut | 05–10      | N    | low           | Editor-side only; no render impact                                         |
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
