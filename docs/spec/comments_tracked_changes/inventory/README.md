# Baseline inventory — comments & tracked changes

Snapshot of the 184-document baseline scanned for comment / tracked-change feature usage, taken 2026-04-18 as Phase 1 Tick 1 of `feat/comments-tracked-changes`.

## Key findings

- **0 / 184** baseline .docx files contain `word/comments.xml`. The baseline exercises **no** comment rendering at all.
- **5 / 184** files contain any revision marker. All five have a single `<w:del>`; one also has a single `<w:pPrChange>`. Single author, boilerplate `word/people.xml`. No `<w:ins>`, no `<w:moveFrom/To>`, no `<w:rPrChange>`, no reply threads, no multi-reviewer scenarios.

## Implications for Phase 1 & 2

1. **No regression risk to bottom-N SSIM floor.** Implementing comment + revision rendering cannot degrade the baseline because the baseline never exercises these code paths. Merge gate naturally defaults to **Path B `[confidence-merge]`** — spec reference + COM-verified fixtures + minimal repro, not SSIM delta.
2. **All Tick 2–3 COM measurement must use self-authored fixtures.** There are no baseline docs that stress multi-reviewer color, reply-thread stacking, moveFrom/moveTo geometry, etc. Tick 5–6 (minimal-repro generation) is effectively a prerequisite for Tick 2–3, not a follow-on.
3. The 5 `w:del`-bearing docs (`15f9755cbccc_190094`, `338c92d6e393_190097`, `8efcd416dfb8_190098`, `d6fd9a516382_190095`, `d94cb2a61ef4_190096`) are useful as a tiny smoke-test set for `<w:del>` parsing only.

## Regeneration

```bash
python tools/metrics/inventory_comments_tracked_changes.py
cp tools/metrics/output/{comments,tracked_changes}_inventory.json docs/spec/comments_tracked_changes/inventory/
```

Script reads from `C:/Users/ryuji/oxi-main/tools/golden-test/documents/docx/` (shared-worktree canonical location).
