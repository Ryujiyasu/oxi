# Cascade Unification Plan

Multi-session investigation and refactor plan for Oxi's content_h
compression cascade — the architectural blocker preventing single-session
SSIM ship after Session 45 (rounds 9–27, 0 ship across 18 single-rule
attempts).

**Status**: scoping & roadmap (no implementation yet).
**Author**: Session 45 round 28 (2026-04-28).
**Audience**: future Claude Code session that picks this up cold.

---

## 1. Background — Why this plan exists

### 1.1 Current SSIM state

- Mean SSIM: **0.8657** (177 docs / 352 pages) — plateau since Session 45 R8
- Bottom-3 floor sum: **1.9352**
- Bottom-5 floor sum: **3.2645**
- Bottom-5 floor docs (lowest min(SSIM) page each):
  - d77a58 outline_08 p.7: 0.6268 — fn cascade
  - b837808 guideline_02 p.6: 0.6449 — fn cascade
  - 29dc6e order_01 p.5: 0.6636 — table cell complexity
  - 2ea81a 0025006-192 p.2: 0.6643 — form/page-break cascade
  - e3c545 LOD_Handbook p.11: 0.6649 — multi-page complex cascade

All five share a common architectural issue: **per-element content_h
underestimation in Oxi causes content to pack tighter per page than Word**,
which shifts page break positions, which leaves later pages mis-aligned
with Word's expected content boundaries.

### 1.2 Single-session ship attempts that failed (Session 45 R18–R26)

| Round | Attempt | Result |
|---|---|---|
| R18 | LM0 lookup universal removal | 2 pages regressed in `test_line_heights`, reverted |
| R20 | LM0 lookup CJK-only skip | Noise level (+0.000018 floor), reverted |
| R22 | Held branch `fix/middle-dot-width` cherry-pick | Identical to R20 (no-op vs baseline), reverted |
| R25 | Vertical writing layout (Phase C #4) | +0.0135 / +0.0063 / **−0.0277** mixed; bottom-5 floor regressed |
| R26 | Vertical writing column-wrap clamp | Identical to R25 (column overflow not the issue) |

Common pattern: every single-rule fix that COULD ship cleanly produced
either zero SSIM movement or a critical-floor regression. The reason is
**all bottom-5 docs are page-shifted relative to Word; any fix that improves
character-level rendering ALSO sharpens the pixel diff at the wrong page Y**.

### 1.3 Cascade source — visually confirmed (R27)

2ea81a p.1 visual comparison:
- **Word p.1**: 1 form (国税の予納申出書) + sub-tables fits with header at top
- **Oxi p.1**: SAME content + ADDITIONAL「国税の予納申出書」title leaked from
  what should be Word's p.2 = **2 forms packed where Word fits 1**

Implication: Oxi's per-row/per-paragraph height estimation is
**systematically smaller** than Word's by amounts that accumulate to
1+ form/page over a single page's content. Each subsequent page inherits
the cumulative shift.

---

## 2. Goal & success criteria

### 2.1 Primary goal

Move the **bottom-5 floor sum from 3.2645 toward 3.50–4.00** by fixing
per-element content_h compression. This corresponds to ~0.05–0.15 average
SSIM gain on each of the 5 floor pages.

### 2.2 Secondary goals

- Document each compression source with COM evidence (Word actual vs Oxi
  estimate) before any fix attempt
- Maintain greenfield Phase C work (vertical writing R25 layout code is in
  commit history `ee3c625` and recoverable for re-application after
  cascade fix)
- Avoid Round-18-style "one fix breaks compensating bug elsewhere" by
  measuring BEFORE fixing

### 2.3 Success criteria (per phase)

- Phase 1 (measurement): per-paragraph Y diff table for 5 floor docs ×
  N pages, machine-readable JSON
- Phase 2 (source identification): each of 3+ identified compression
  sources mapped to specific Oxi spec rule and quantified contribution
- Phase 3 (targeted fixes): each fix passes individual measurement test
  before pipeline.verify
- Phase 4 (verify): bottom-5 floor strictly increases AND no new
  regressions > 0.001 above threshold

---

## 3. Phased approach

### Phase 1 — Measurement: build the per-element Y diff harness (2–3 sessions)

**Objective**: produce a machine-readable JSON file
`pipeline_data/cascade_y_diff.json` containing for each bottom-5 doc page,
for each visible paragraph: `{para_index, word_y, oxi_y, delta, content_text}`.

**Concrete tasks**:
1. Build `tools/metrics/measure_cascade_y_diff.py` — opens each bottom-5
   doc via COM, iterates paragraphs, captures Word's `Range.Information(6)`
   per paragraph + page number + first 30 chars of text.
2. Build `tools/metrics/extract_oxi_layout_y.py` — runs oxi-gdi-renderer
   with a `--dump-layout` flag (already exists per audit) to get Oxi's
   per-paragraph Y positions. Match by content text.
3. Cross-join to produce delta table.
4. Sort deltas by absolute magnitude — the largest deltas point to the
   spec rule causing the most compression.

**Deliverable**: `pipeline_data/cascade_y_diff.json` + summary report
identifying top 5 compression sources by cumulative delta.

**Decision point**: if any single source contributes > 5pt cumulative delta,
go directly to Phase 3 for that source. Otherwise broaden to Phase 2.

### Phase 2 — Source identification: map deltas to Oxi spec rules (1–2 sessions)

**Objective**: for each top compression source (top 5 from Phase 1),
identify the specific Oxi function in `crates/oxidocs-core/src/layout/mod.rs`
and the specific spec rule in `docs/spec/word_layout_spec_ra.md` that
governs the calculation.

**Concrete tasks**:
1. For each top delta, find the paragraph type (body / table cell / nested
   table cell / textbox / footer / etc.) and identify which `estimate_*_height`
   or `line_height_*` function computes its height.
2. COM-measure Word's actual rendering of the SAME paragraph in isolation
   (e.g., extract the paragraph + its style into a minimal repro doc and
   measure with `Range.Information(6)` for first vs last char Y).
3. Compare to Oxi's `estimate_para_height` output for the same input.
4. Document the gap in `docs/spec/word_layout_spec_ra.md` under a new
   `## 19. Content height compression sources` section.

**Deliverable**: ≥ 3 documented sources with code location + spec rule +
measured gap quantification.

### Phase 3 — Targeted fixes: one source at a time (1–2 sessions per source)

**Objective**: for each documented source, apply a targeted Oxi fix that
brings Oxi's estimate within ±1pt of Word's actual.

**Process per source** (mandatory order):
1. Build a minimal repro fixture isolating ONLY that source
2. Verify Oxi misbehaves on the fixture (Word actual vs Oxi estimate)
3. Apply fix
4. Verify fixture now matches (within ±1pt)
5. Run `pipeline.verify` on full baseline
6. Check Path A bottom-N floor (CLAUDE.md Phase 2: bottom-5 strict increase)
7. Check zero-regression rule
8. If both gates pass: commit + update baseline
9. If either fails: revert + document why + re-investigate

**Important**: do NOT attempt to fix multiple sources in parallel. The
LM0 (R18/20) and vertical writing (R25/26) attempts all failed because
fixing X exposed compensating bug Y elsewhere. Sources must be unblocked
sequentially with pipeline.verify between each.

**Deliverable per source**: 1 fix commit OR 1 documented "exposes deeper
issue" revert with a follow-up plan.

### Phase 4 — Verify cumulative: ship readiness (1 session)

**Objective**: After 3+ targeted fixes have been individually verified,
run a comprehensive verify against baseline. Confirm bottom-5 floor moved
toward target (3.5+).

**Concrete tasks**:
1. Re-run `pipeline.verify` on full 184-doc baseline
2. Compute new bottom-5 floor sum
3. Identify any cascade-revealed regressions on previously-OK pages
   (some pages may regress because OTHER compensating bugs are now exposed)
4. If bottom-5 floor improved to 3.5+ AND total regressions ≤ improvements,
   declare Phase 4 complete and update CLAUDE.md domain status.

**Decision point**:
- Bottom-5 ≥ 3.5: success — continue to Phase 5
- Bottom-5 plateau at < 3.5: document remaining sources, return to Phase 1

### Phase 5 — Re-apply Phase C features (1–2 sessions)

**Objective**: with cascade fixed, re-apply vertical writing R25 layout
code from `ee3c625` commit message + memory entries. Verify this time
the +0.0135 / +0.0063 improvements ship cleanly without the floor
regression that R25 hit.

Same for any other held branches (middle-dot, yakumono-jc-conditional,
gdi-preset-shapes) — re-test each on the post-cascade baseline.

**Deliverable**: vertical writing Phase C ship + held-branch survey final.

---

## 4. Risk register

| Risk | Probability | Impact | Mitigation |
|---|---|---|---|
| Phase 1 measurement reveals NO single-source compression > 1pt (deltas spread across many small sources) | Medium | High — no clean fix candidate | Aggregate top 10 sources, fix together as a coordinated change rather than per-source |
| Targeted fix exposes new compensating bug (R18/R25 pattern repeating at deeper layer) | High | Medium — same revert cycle but at deeper code layer | Mandatory pipeline.verify between every fix, no parallel changes |
| Bottom-5 floor doesn't move even after all sources fixed | Low | Critical — proves cascade theory wrong | Investigate alternative architectural model (e.g., line-counting vs height-based pagination) |
| Multi-week investment yields < 0.05 floor improvement | Medium | High — ROI justification fails | Accept 0.05 as success, declare floor architectural and pivot to greenfield |
| Word version drift between Phase 1 measurement and Phase 4 verify | Low | Medium — measurements stale | Re-measure Phase 1 if > 4 weeks elapsed |

---

## 5. Estimated total scope

| Phase | Sessions | Calendar weeks |
|---|---|---|
| Phase 1 measurement | 2–3 | 1–2 |
| Phase 2 source identification | 1–2 | 1 |
| Phase 3 targeted fixes (3+ sources × 1–2 sessions each) | 4–8 | 2–4 |
| Phase 4 cumulative verify | 1 | 0.5 |
| Phase 5 re-apply Phase C | 1–2 | 1 |
| **Total** | **9–16 sessions** | **5.5–8.5 weeks** |

---

## 6. Concrete first session checklist (Phase 1, Session 1)

When a future session resumes this work, start here:

1. Read this file + `MEMORY.md` Session 45 entries (R18–R27)
2. Read `docs/spec/word_layout_spec_ra.md` §1, §2, §11.2, §12, §13
3. Verify current main HEAD = `ee3c625` (or successor); confirm
   bottom-5 floor still 3.2645 by re-running verify
4. Build `tools/metrics/measure_cascade_y_diff.py`:
   - Input: list of 5 floor docs (d77a/b837/29dc6e/2ea81a/e3c545)
   - Output: per-page per-paragraph (page, para_idx, text[:30], y_pt)
   - Use COM `Range.Information(3)` for page, `Range.Information(6)` for y
5. Test the script on 2ea81a (only 2 pages, fastest feedback)
6. Then build `extract_oxi_layout_y.py` using oxi-gdi-renderer
   `--dump-layout` flag (audit the binary first to confirm flag exists)
7. Cross-join the two JSONs by content text match → delta table
8. Sort by abs(delta), inspect top 10 — these are the cascade sources

**Stopping rule for Session 1**: if cross-join produces a clear top-3
sources with > 2pt cumulative delta each, stop and write findings to
`pipeline_data/cascade_y_diff.json` + a brief summary in
`ra_manual_measurements.json`. Next session starts Phase 2.

---

## 7. What NOT to do

Based on Session 45 lessons:

1. **Do not attempt single-rule fixes via cherry-pick or new code without
   first measuring**. R18 (LM0), R22 (middle-dot), R25 (vertical writing)
   all failed this way.
2. **Do not assume "spec correct" means "ship ready"**. Word's actual
   rendering depends on Oxi's INTEGRATED behavior, not just any one
   value. R18 LM0 was COM-correct in isolation but broke
   `test_line_heights` because LM0 was load-bearing.
3. **Do not commit Phase 3 fixes that pass the per-fixture test but fail
   pipeline.verify**. The fixture-vs-baseline gap is exactly the cascade
   problem manifesting; ignoring it perpetuates the cycle.
4. **Do not skip Phase 1 to "save time"**. Without per-element measurement,
   the investigation devolves into guess-and-check (Session 45 pattern).
5. **Do not investigate cascade in single-session bursts**. The cascade
   architecture is genuinely multi-week. Session-by-session continuation
   with this plan as anchor is the only realistic approach.

---

## 8. Recovery path if this plan also fails

If after 9–16 sessions the bottom-5 floor still hasn't moved meaningfully:
- Document the failure mode in detail (which sources resisted fixing, why)
- Consider whether the underlying assumption (Oxi's height calculations
  approximate Word's) is structurally wrong — maybe Word uses a
  fundamentally different model (e.g., line-count-based pagination
  instead of height-based)
- At that point the project's architectural strategy itself needs
  revisiting; the plan's failure becomes a strategic data point rather
  than a tactical setback

---

## Appendix A — Session 45 round-by-round reference

| Round | Topic | Outcome |
|---|---|---|
| R8 | Ruby Phase C | SHIPPED (greenfield, 0 SSIM impact) |
| R9–17 | LM0 line-height research + audit | Spec doc +1199 lines, no ship |
| R18 | LM0 universal removal | NG: 2 regressions, reverted |
| R19 | LM0 mixed-quality finding | Per-entry analysis |
| R20 | LM0 CJK-only targeted | Noise: +0.000018 floor, reverted |
| R21 | Bottom-5 architectural plateau diagnosis | All 5 docs cascade-affected |
| R22 | Held branch middle-dot-width cherry-pick | No-op (md5-identical to R20) |
| R23 | Vertical writing scoping | 4/184 docs use textDirection |
| R24 | VW_V1 measurement | tbRlV geometry confirmed clean |
| R25 | Vertical writing layout attempt | Mixed: +0.0198 / −0.0277, reverted |
| R26 | Vertical writing column clamp | Identical to R25 (column not the issue) |
| R27 | Cascade source visual confirm | Oxi p.1 packs 2 forms vs Word's 1 |

Memory entries: 925 → 944 (+19) across rounds 9–27.
Spec doc additions: §1.2.1 / §1.2.2 / §18.7+ / §19 (vertical writing scaffold).
