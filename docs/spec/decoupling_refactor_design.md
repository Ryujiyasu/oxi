# Decoupling Refactor Design (Session 99+)

**Status**: DESIGN ONLY — multi-session implementation plan.

**Author**: 2026-05-18, S99 design after S80-S98 14-session bottom-band + 4-session fuzz arcs.

## Motivation

Multiple Phase 1-safe quirk fixes have been identified (atLeast row snap,
line=auto formula, before/after suppression) but each implementation
attempt triggers Phase 1 cascade (PASS → FAIL on baseline docs). The
core issue:

> Oxi's `cursor_y` value drives BOTH page-break decisions AND visual
> element positions. Word's actual layout has these as DIFFERENT
> values for many quirks (atLeast snap visual = trH + 0.5pt rounded
> to 0.75pt, but page-break maybe uses unsnapped trH).

Without architectural decoupling, every visual fix MUST shift cursor_y,
which propagates to page-break logic and causes cascade.

## Current cursor_y dependency map (S99 Explore)

### Mutations (11 sites in `crates/oxidocs-core/src/layout/mod.rs`)

| Site | Context |
|------|---------|
| 2268 | body para spacing (before/after) |
| 2427, 2447, 3258 | image emit |
| 3392 | body paragraph effective_spacing |
| 4499, 4507, 4517 | per-line emit + ruby expansion |
| 4551 | 0.5pt grid snap |
| 6083 | table top border overhead |
| 7649 | table row emit (`*cursor_y += row_height`) ★ |

### Page-break GATES (3 critical sites)

| Site | Logic | Effect |
|------|-------|--------|
| **6255** | `cursor_y + row_height > page_bottom` | Table row fit check |
| **6276** | `consumed_row > 0.85 * content_height` (LRPB threshold) | Soft break |
| 3388 | `cursor_y - page_top ~ 0` && page_2+ | space_before suppression |

These MUST remain stable. Any refactor preserves them.

### Visual EMIT sites (cursor_y → LayoutElement.y)

| Site | Element type |
|------|--------------|
| 4209 | Text line (body para) ★ |
| 6420 | Cell shading |
| 7059 | Cell text dy = cursor_y + pad_t + v_offset |
| 7097-7160 | TableBorder y1/y2 |
| 2423, 3254 | Images |
| 3546 | Paragraph markers |

### Existing decoupling precedents

| Pattern | Session | Description |
|---------|---------|-------------|
| `text_y_off` | S72 Phase A | `LayoutElement.y = LINE BOX TOP`; renderer adds offset at draw |
| `visual_row_h` | S79c | Parallel calc for vAlign offset; row_height (page-break) preserved |
| `cell_content_h_visual` | S79c | Mirrors cell_content_h with emit-equivalent estimates |

## Proposed Architecture

### Two-track cursor model

Introduce `visual_cursor_y` alongside `cursor_y`:

```rust
struct LayoutState {
    cursor_y: f32,         // page-break gate value (STABLE)
    visual_cursor_y: f32,  // emit position (can diverge per-quirk)
    visual_delta: f32,     // running difference (visual_cursor_y - cursor_y)
}
```

**Invariants**:
- `cursor_y` advances ONLY by page-break-relevant heights (= what current code computes for `row_height`)
- `visual_cursor_y` advances by visually-correct heights (may be larger or smaller than `cursor_y` per quirk)
- At page boundaries, BOTH reset to `page_top`. visual_delta resets to 0.
- Visual element emit y = `visual_cursor_y + intra_row_offset + text_y_off`
- Page-break gates use `cursor_y` only

### Phase A: Add infrastructure (NO BEHAVIOR CHANGE)

Goal: Introduce `visual_cursor_y` as a SHADOW of `cursor_y`. Initially
visual = cursor. All Phase 1/2/SSIM tests pass identically.

Steps:
1. **A1** Add `visual_cursor_y: f32` field everywhere `cursor_y: &mut f32` is passed.
2. **A2** Initialize `visual_cursor_y = cursor_y` at function entry.
3. **A3** Mirror every `cursor_y` mutation to `visual_cursor_y`.
4. **A4** At each visual emit site (4209, 7097-7160, 6420, etc.), change
   `cursor_y` reads to `visual_cursor_y` reads. Page-break gates stay
   on `cursor_y`.
5. **A5** Verify Phase 1 53/55 unchanged + Phase 2 unchanged + SSIM 0 regressed.

Phase A is "make it work, same as before". 2-3 sessions.

### Phase B: Enable selective divergence (1-2 quirks at a time)

Goal: For each known quirk, adjust ONLY visual_cursor_y advance,
leaving cursor_y untouched.

Steps:
1. **B1** atLeast row snap quirk: at row emit, if rule=atLeast and trH present:
   ```rust
   let row_h_visual = ((row_height + bw) / 0.75).ceil() * 0.75;
   *cursor_y += row_height;          // unchanged for page-break
   *visual_cursor_y += row_h_visual;  // grows for visual
   ```
   Verify: vAlign sweep matches Word + Phase 1 unchanged.
2. **B2** line=auto formula quirk: similar selective adjustment in
   line_height_inner.
3. **B3** Additional quirks identified by fuzz discovery.

Each Bn is 1-2 sessions: identify + adjust + verify + ship.

### Phase C: Verify diverged invariants

Goal: Confirm cursor_y vs visual_cursor_y can diverge without breaking
SSIM (visual accuracy) on baseline.

Watch for:
- Border position drift accumulating across many rows
- Page boundary recovery (visual_delta must reset)
- Inter-row visual overlap (visual_row_h > cursor advance can cause
  next row's TOP to appear within current row's visual area → handled
  by allowing visual overlap or by re-resetting visual at row boundary)

## Risks and Mitigations

### Risk 1: visual overlap between rows

If `visual_row_h > cursor advance`, next row's content visually
overlaps previous row's content.

Mitigation: For inter-row cases, sync `visual_cursor_y = cursor_y`
at row boundary. Divergence is INTRA-row only.

### Risk 2: Border drift accumulates

If borders draw at visual_cursor_y but next row starts at cursor_y,
the inter-row border line is ambiguous.

Mitigation: Bottom border of row N at `visual_cursor_y_end`. Top
border of row N+1 at `cursor_y_start` (= prev cursor_y + row_h). 
Use whichever is larger.

### Risk 3: Phase 2 IoU still mixed

Per S93 lesson, even Phase 1-safe decoupling can give Phase 2 net 0
when vAlign offset interactions are complex.

Mitigation: Test each Phase B fix on subset (1-3 affected docs)
BEFORE committing. Use OXI_DUMP_TABLE to trace per-row visual vs
page-break values.

### Risk 4: Code complexity

Adding `visual_cursor_y` to every `cursor_y` user is invasive (50+
sites).

Mitigation: Wrap in `LayoutCursor { cursor_y, visual_cursor_y }`
struct. Pass by reference. Methods `advance_both(h)` and
`advance_page_only(h)` / `advance_visual_only(h)`.

## Multi-session Roadmap

| Phase | Sessions | Goal |
|-------|----------|------|
| Phase A | S99-S102 (~4 sessions) | Introduce visual_cursor_y; behavior unchanged |
| Phase B1 | S103-S104 | atLeast row snap fix |
| Phase B2 | S105-S107 | line=auto formula fix (needs cross-font COM survey) |
| Phase B3+ | S108+ | Future quirks discovered by fuzz |
| Phase C | S110+ | Stress test + edge cases |

**Total estimate**: 12-15 sessions (1-2 months part-time).

**Expected Phase 2 lift**: +0.02 to +0.05 across baseline. SSIM mean
0.8930 → 0.91-0.93 target.

## Stop conditions

- Phase A blocked by structural issue → revert; defer indefinitely
- Phase B fixes give Phase 2 NET zero or negative → revert; document
- Phase B fixes give Phase 1 regression despite decoupling → root
  cause; design 2nd-level fix
- Sessions exceed 20 with no net win → accept current state

## Why this is worth it (vs. accepting current state)

Without refactor: stuck at SSIM ~0.8930. Cannot ship S98 atLeast snap,
S97 line=auto, S94 multi-cell paragraph collapse, etc. All real Word
behaviors blocked by Phase 1 cascade trap.

With refactor: each Phase B fix becomes 1-2 session ship cycle.
30+ remaining quirks become tractable. Path to SSIM 0.95+ opens.

## References

- `crates/oxidocs-core/src/layout/mod.rs` — main implementation
- `crates/oxidocs-core/src/ir/types.rs` — LayoutElement field defs
- [Session 79c memo](../../memory/session79c_cell_valign_visual_row_h_shipped.md) — visual_row_h precedent
- [Session 80 design](../../memory/session80_tokumei_bottom_band_design.md) — bottom-band context
- [Session 95-96](../../memory/session95_96_de_dn_split_fuzz_alpha.md) — fuzz infrastructure
- [Session 97](../../memory/session97_fuzz_phase_beta.md) — Phase β tools
