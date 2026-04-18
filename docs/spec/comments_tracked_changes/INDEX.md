# Master index — `feat/comments-tracked-changes` Phase 1 assets

Phase 1 of the `feat/comments-tracked-changes` mission produced the following assets under `oxi-2`. This file is the canonical entry point for anyone picking up the Phase 2 implementation session.

Session date: **2026-04-18**
Branch: `feat/comments-tracked-changes`
Mission scope: **measurement, memo, and fixture only** — no code changes to `crates/`.

---

## 1. Spec notes

| File                                             | Purpose                                                                   |
|--------------------------------------------------|---------------------------------------------------------------------------|
| [`comments_notes.md`](./comments_notes.md)       | ECMA-376 §17.13.1 — parts, inline markers, `comments.xml` / extended / ids structure, Word display rules, parser checklist |
| [`revisions_notes.md`](./revisions_notes.md)     | ECMA-376 §17.13.5 — element taxonomy, accept/reject semantics, IR sketch, parser checklist |

## 2. Attack matrix

| File                                             | Purpose                                                                   |
|--------------------------------------------------|---------------------------------------------------------------------------|
| [`attack_matrix.md`](./attack_matrix.md)         | 33-row task matrix (12 parser + 4 IR + 13 renderer + 4 settings) with effort, blast radius, fixture coverage, COM-measurement dependency, baseline risk. Recommended execution order. |

## 3. Baseline inventory

| File                                                             | Purpose                                                                     |
|------------------------------------------------------------------|-----------------------------------------------------------------------------|
| [`inventory/README.md`](./inventory/README.md)                   | Key findings: 0 / 184 docs have `word/comments.xml`; 5 / 184 have lone `w:del`. |
| [`inventory/comments_inventory.json`](./inventory/comments_inventory.json)             | Per-doc comment presence + counts (from 184-doc baseline scan)             |
| [`inventory/tracked_changes_inventory.json`](./inventory/tracked_changes_inventory.json) | Per-doc revision marker counts + authors                                   |
| `tools/metrics/inventory_comments_tracked_changes.py`            | The scanner itself. Re-run any time; outputs land in `tools/metrics/output/`. |

## 4. Minimal repro fixtures

Location: `tools/fixtures/comments_samples/` (10 files + `MANIFEST.json` + `build_comments_samples.py`).

| File                                                | Isolates                                    | Used by attack-matrix rows     |
|-----------------------------------------------------|---------------------------------------------|--------------------------------|
| `fixture_01_single_comment.docx`                    | Single comment, single paragraph            | P-01, P-02, R-04, R-05, R-07   |
| `fixture_02_comment_with_reply.docx`                | Parent comment + one reply (w15:paraIdParent) | P-01, P-02, P-10, R-05, R-08 |
| `fixture_03_resolved_comment.docx`                  | Resolved comment (w15:done=1)               | P-01, P-02, P-10, R-09         |
| `fixture_04_multi_para_range.docx`                  | Comment range spanning 3 paragraphs         | P-01, P-02, R-04, R-05         |
| `fixture_05_single_ins.docx`                        | Single `<w:ins>`                            | P-03, I-02, R-01, R-02, R-10   |
| `fixture_06_single_del.docx`                        | Single `<w:del>`                            | P-04, I-02, R-03, R-10         |
| `fixture_07_mixed_ins_del.docx`                     | Mixed ins + del interleaved                 | P-03, P-04, R-01, R-03         |
| `fixture_08_move_from_to.docx`                      | `moveFrom` + `moveTo` between paragraphs    | P-05, R-11                     |
| `fixture_09_rPrChange_bold.docx`                    | `rPrChange` toggling bold                   | P-06, R-12                     |
| `fixture_10_multiple_reviewers.docx`                | Alice's ins + Bob's del + `people.xml`      | P-03, P-04, P-12, R-02, R-10   |

Fixtures are deterministic — regenerate via `python tools/fixtures/comments_samples/build_comments_samples.py`.

## 5. Coordination state

| File                             | Purpose                                                                    |
|----------------------------------|----------------------------------------------------------------------------|
| `AGENTS_STATE.json`              | oxi-2 entry holds per-tick outcome + dedicated-session handoff notes       |
| `RESEARCH_LOG.md`                | Append-only log; Phase 1 ticks documented 2026-04-18                       |

## 6. Deferred — Tick 2-3 Word COM measurement

`attack_matrix.md` §"Tick 2-3 deferred COM checklist" lists the 12 measurements needed before any renderer row starts. Requires:
- A live Word session on Windows with python win32com
- Each fixture opened once to capture pixel-level rendered output
- Output: `tools/metrics/output/comments_tracked_changes_com.json` (proposed)
- Append a RESEARCH_LOG entry tagged `com-measured`

This was deferred from Phase 1 per the mission's `/loop = measurement + memo only` policy; Phase 2 must open this in a dedicated session before beginning R-01.

## 7. Dogfood — three lookup simulations

Three sample implementation tasks and the lookup path someone would follow to pick up the work:

### 7.1 "I need to implement `<w:ins>` parsing"

1. Open `INDEX.md` → attack matrix row P-03.
2. Follow attack-matrix reference to `revisions_notes.md` §1.1.
3. Use `fixture_05_single_ins.docx` + `fixture_07_mixed_ins_del.docx` as unit-test inputs.
4. IR shape in `revisions_notes.md` §8.
5. Commit message template: `parse(oxi-core): <w:ins> → Run::revisions — P-03`.

### 7.2 "I need to render comment balloons"

1. Open `INDEX.md` → attack matrix rows R-05 (position), R-06 (stacking), R-07 (connector).
2. Rows are marked `COM? = Y` → stop and run the Tick 2-3 COM measurement first.
3. Use fixtures 01 + 02 + 04 to capture single, reply-bearing, and multi-para-range cases in Word.
4. Only after COM measurement, use `comments_notes.md` §5 (display rules) as the implementation reference.

### 7.3 "A doc in the regression baseline has `<w:del>` and I'm worried about breaking SSIM"

1. Open `INDEX.md` → `inventory/README.md`.
2. Find the 5 `w:del`-bearing docs named explicitly (15f9755…, 338c92d6…, 8efcd416…, d6fd9a51…, d94cb2a6…).
3. Run `pipeline.verify --only-docs <list>` after your change.
4. Baseline risk flagged as **none** in the attack matrix — expected SSIM delta is 0 whether `<w:del>` is rendered or silently stripped, because the baseline page contains just one deletion not visible under the default "show all markup = off when writing / on when reading" flow.

---

## Status at end of Phase 1

- [x] Tick 1 — Inventory scan
- [x] Tick 2 (pulled forward from Tick 5-6) — 10 minimal-repro fixtures
- [x] Tick 3 (was Tick 4) — Spec notes
- [x] Tick 4 (was Tick 7) — Attack matrix + master index (this file)
- [ ] Tick 2-3 — **Deferred** Word COM measurement (blocks R-* rows; see §6)

Phase 2 can begin at any parser row (P-01 … P-12) without the deferred COM tick.
