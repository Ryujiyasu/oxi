# R-05 / R-06 / R-07 / R-08 / R-09 (balloon-side) — Comment balloon rendering design

Phase 2.2 last major piece: the right-margin balloon panel that anchors comment bodies, replies, and resolved indicators.

This document is the implementation plan, not a finished spec. It identifies the data, the new layout primitives, the per-page algorithm, and the concrete edits needed across `oxidocs-core`. Subsequent /loop iterations execute against it.

## Ground truth (from pixel pass, 2026-04-25)

Captured for Word 16.0, default theme, English UI — see `com_measurements/PIXEL_PASS_README.md` and `comments_tracked_changes_pixels.json`.

| Quantity                                    | Value                                              | Source                          |
|---------------------------------------------|----------------------------------------------------|---------------------------------|
| Balloon width — unresolved                  | **293.8 pt**                                       | fixture_01, 02, 04              |
| Balloon width — resolved                    | **190.1 pt**                                       | fixture_03                      |
| Balloon right edge                          | `page_width − 4 pt` (591.4 / 595.3 A4)             | all 4 comment fixtures          |
| Balloon top Y                               | aligned with `Comment.Scope.Start` line, not `Comment.Reference` | all 4 comment fixtures |
| Balloon top dy from scope_y (single-line)   | ≈ +85.4 pt                                         | fixture_01                      |
| Balloon top dy from scope_y (multi-para)    | ≈ +119.5 pt                                        | fixture_04                      |
| Balloon background (Alice unresolved)       | `#FAE6E7` (slot 0)                                 | fixture_01 / 02 / 04            |
| Balloon background (Alice resolved)         | `#F1EDEC` (slot 0 desat)                           | fixture_03                      |
| Body width with balloons                    | reduced from ~451 pt to ~147 pt (fixture_01)       | rendered PNG                    |
| Connector style                             | dotted line, balloon-tint color, anchor-to-balloon | not yet pixel-sampled (R-07)    |
| Reply nesting (R-08)                        | child rendered indented inside same balloon group  | fixture_02 COM Comment.Ancestor |

The 8-slot tint palette (`COMMENT_HIGHLIGHT_TINT_PALETTE` / `..._RESOLVED_PALETTE` in `crates/oxidocs-core/src/layout/mod.rs`) already covers per-author background + resolved variant.

## Architecture: where balloons live in the layout

R-05 is **NOT** a pre-pass like R-01/R-04. It's a per-page emission step that runs *after* body layout, because:

1. The balloon's Y depends on the *rendered* line position of the comment's scope start — which only exists after `layout_paragraph` has run.
2. Body width is reduced when balloons render — but only on pages whose comments have visible scope. This requires a two-pass-per-page approach.

### Two-pass per-page layout (proposed)

```
for each IR Page:
    if doc.comments is empty:
        layout normally — single pass, no body compression.
    else:
        # First pass: lay out body with reduced width to make room
        # for the balloon column. Body content gets `balloon_column_width`
        # subtracted from the available width.
        layout_body(reduced_width = page.size.width
                                  - page.margin.left
                                  - page.margin.right
                                  - balloon_column_width
                                  - balloon_column_gap)

        # Second pass: walk the body LayoutElements to find each
        # comment's scope_start_y, then place balloons in the right
        # column anchored to those Ys, stacking when they overlap.
        emit_balloons_for_page(page, body_elements, doc.comments)
```

`balloon_column_width` is **293.8 pt** for unresolved-only pages; pages with mixed resolved + unresolved use 293.8 (the larger). (Confirmed value from pixel pass.)
`balloon_column_gap` is the empty buffer between the body's right edge and the balloon's left edge — measured as `page_width − body_right_edge − balloon_width − 4pt_right_inset`. For fixture_01: `595.3 − (147 + 117) − 293.8 − 4 ≈ 33.5 pt`. Need to triangulate; defer to first implementation iteration with the pixel-pass renderer's actual outputs as ground truth.

### Why two passes (and not one)

A single-pass approach would require knowing balloon positions before laying out body text. But balloon position depends on body text Y, which depends on body width, which depends on whether balloons are present. The cycle resolves naturally with the two-pass shape: body is laid out first (with width reduced *unconditionally* when comments are present); balloons attach to the resulting line Ys.

A one-pass approach is possible if we *assume* a fixed balloon column width whenever any comment exists in the document. Then body layout knows its width up-front. This is what the proposal does.

## New IR / layout primitives

### `LayoutContent::Balloon` (new variant)

Primary new layout primitive: a single balloon, including its background fill, border, and text payload.

```rust
LayoutContent::Balloon {
    /// Comment id (references Document.comments[*].id).
    comment_id: String,
    /// Author display string for the optional header line.
    author: String,
    /// Author's color slot (0..7); selects fill via the existing tint palette.
    author_color_index: usize,
    /// Whether the comment is resolved — uses the desaturated palette.
    resolved: bool,
    /// Plain comment body. Renderer wraps to balloon width.
    body: String,
    /// Reply list (R-08). Each reply is a (author, body) pair rendered
    /// indented inside the same balloon. Empty when no replies.
    replies: Vec<BalloonReply>,
    /// Y on the page where the body's scope-start line lives — used by R-07
    /// to draw the connector from the inline anchor to this balloon.
    anchor_y: f32,
    /// X where the inline anchor (commentReference / scope_start) sits.
    anchor_x: f32,
}

struct BalloonReply {
    author: String,
    author_color_index: usize,
    body: String,
}
```

### `LayoutContent::BalloonConnector` (new variant — R-07)

```rust
LayoutContent::BalloonConnector {
    from_x: f32,
    from_y: f32,
    to_x: f32,
    to_y: f32,
    /// Author's tint color, drawn dotted.
    color_hex: String,
}
```

Both variants extend the existing `LayoutContent` enum. Renderers that don't support them yet (`oxi-gdi-renderer`, others) match `_` and silently skip — back-compat preserved.

### Existing primitives reused

- `LayoutContent::BoxRect` for any auxiliary outline / border (Word draws thin balloon borders).
- `LayoutContent::Text` is *not* used for the balloon body — `Balloon` carries the text directly so a renderer can do its own wrapping inside the balloon's bounding box.

## Algorithm: per-page balloon emission

After body layout runs and a `LayoutPage` exists with elements + paragraph_index, run `emit_balloons_for_page(layout_page, doc, page_idx)`:

1. **Build comment → scope_start_y map.** Walk `layout_page.elements`, for each `Text` element check `comment_range_start` on the source run (`doc.pages[page_idx].blocks[paragraph_index].runs[run_index].comment_range_start`). Record `(comment_id, element.y)`.

2. **Filter to comments referenced on this page.** Some comments live on a previous page if scope spans page break — those balloons render on the page where their scope BEGINS.

3. **Compute balloon column geometry.**
   - `balloon_x_left = page.size.width − 4pt − 293.8pt`
   - `balloon_width = 293.8pt`
   - `gap = balloon_x_left − body_right_edge` (sanity: must be positive)

4. **Compute initial Y for each balloon.** `balloon_y_initial = scope_start_y + dy_offset` where `dy_offset` is a small constant (~5pt for single-line scope, larger if scope spans paragraphs — the COM measurement showed 85pt offset for fixture_01 which is mostly the body's own line height; the balloon's *natural* anchor offset is closer to baseline + a few pt). To be triangulated.

5. **Stack to prevent overlap (R-06).** Sort balloons by `balloon_y_initial`. Walk in order; for each balloon `i`, if `balloon_y[i] < balloon_y[i-1] + balloon_height[i-1] + 6pt_gap`, push `balloon_y[i] = balloon_y[i-1] + balloon_height[i-1] + 6pt_gap`.

6. **Compute balloon height.** Word measures balloon body, replies, and a small footer bar; height ≈ `font_size * (1 + reply_count) * line_factor + chrome`. The exact value needs measurement; for v1 use a fixed `text_lines * 11.5pt + 8pt_padding`, where `text_lines` is computed from the wrapped comment body at balloon width.

7. **Emit balloon LayoutElements.** For each balloon:
   ```
   layout_page.elements.push(LayoutElement::new(
       balloon_x_left, balloon_y, balloon_width, balloon_height,
       LayoutContent::Balloon { … }
   ));
   ```

8. **Emit connectors (R-07).** For each balloon, push a `BalloonConnector` from `(anchor_x, anchor_y)` (the commentReference run's X/Y on the body) to `(balloon_x_left, balloon_y + 5pt)`.

9. **Reply threading (R-08).** Replies share the parent's balloon — populated via `BalloonReply` entries on the parent. Indent each reply by ~10pt inside the balloon, render author chip + body. No separate balloon per reply.

10. **Resolved desaturation (R-09 balloon-side).** When `comment.resolved`, the renderer reads the resolved tint slot from `COMMENT_HIGHLIGHT_RESOLVED_PALETTE` rather than `..._TINT_PALETTE`. Already implemented in the in-line case; balloon use mirrors it.

## GDI renderer additions

`tools/oxi-gdi-renderer/src/main.rs` needs handlers for the new variants:

- **Balloon**: GDI `Rectangle` for the background (filled with palette tint, no border or 0.5pt grey border), then `TextOutW` for an optional author header line, then `TextOutW` (with manual wrapping) for the body, then per-reply blocks (indented).
- **BalloonConnector**: GDI `MoveToEx` + `LineTo` along a dotted pen.

Both can land as `_ => {}` no-op stubs initially so the layout pipeline doesn't panic on unhandled variants while the renderer is being filled in.

## Implementation order (per /loop iteration)

Each iteration is self-contained and ships one Path B confidence merge.

| Iteration | Scope                                                                                                  | Tests                                       |
|-----------|--------------------------------------------------------------------------------------------------------|---------------------------------------------|
| **R-05a** | `LayoutContent::Balloon` + `BalloonConnector` enum variants + match-arm fallthroughs in renderer.       | crate compiles; existing 18 tests still pass.|
| **R-05b** | Body width compression: when `doc.comments` non-empty, reduce `total_content_width` by 293.8 + gap.    | fixture_01 body wraps narrower; visual comparison.|
| **R-05c** | Single-balloon emission per page (no stacking, no replies). fixture_01 produces one Balloon LayoutElement. | new test: count balloon elements on fixture_01 == 1. |
| **R-05d** | Stacking algorithm (R-06). fixture_02 produces 2 balloons stacked vertically.                          | layout test for fixture_02 balloon Ys.       |
| **R-05e** | Connector line (R-07). One BalloonConnector per balloon.                                                | layout test for connector x/y.               |
| **R-05f** | Reply rendering inside balloon (R-08). fixture_02 child appears in parent's `replies` Vec.              | layout test reads replies from balloon.      |
| **R-05g** | GDI rendering of `LayoutContent::Balloon` — actual pixel output.                                       | visual confirmation across fixtures 01-04.   |
| **R-05h** | Resolved-balloon desaturation (R-09 balloon-side). fixture_03 balloon uses `#F1EDEC`.                  | layout test reads resolved = true → fill = #F1EDEC. |

R-05a-f are pure layout/IR work — fast to land. R-05g is the visual finish. Stop early at any iteration that introduces regression risk.

## Risks + mitigations

- **Body re-layout cost.** Reducing body width when comments exist forces re-layout for every commented document. Cost is acceptable since baseline-eligible docs have 0 comments (verified twice this session).
- **Balloon overlap with footnotes / floating images.** Balloons live in the right margin; footnotes live below the body. Floating images can overlap if positioned in the right margin. Mitigation: balloons render *after* footnotes and floating elements, so they sit on top — visually consistent with Word.
- **Multi-page comment scope.** A comment whose `commentRangeStart` is on page N and `commentRangeEnd` is on page N+M: the balloon renders on page N (where the scope begins). Confirmed by Word's behavior in fixture_04 (single-page) — multi-page case needs a fixture if/when it arises.
- **Empty `Comment.Reference` (commentReference outside the doc body)**: defensive — fall back to using `commentRangeStart` element's Y when reference Y is unavailable.

## Out of scope (explicitly deferred)

- **Editor balloon UI** (S-04 — clicking a balloon to edit / resolve / reply). Not part of Phase 2.2 renderer work.
- **Dynamic markup-mode toggle.** Phase 2.2 ships "All markup" only. Toggle to "Final" / "Original" / "Simple" is S-02.
- **Balloon left-side anchor.** Some Word configs put balloons on the LEFT margin; defer until a fixture stresses it.

## What this iteration produced

This file (`r05_balloon_design.md`) and an `INDEX.md` cross-reference. No code changes. R-05a (the cheapest layout-only enum addition) is the next /loop iteration's target.
