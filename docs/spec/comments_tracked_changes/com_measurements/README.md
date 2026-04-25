# Word COM measurement snapshot — Tick 2-3 (object-model pass)

Initial pragmatic pass on 2026-04-18, fixture-fix follow-up on 2026-04-25 against Word 16.0 (Office 2016/365 family).

## Scope

Per `../attack_matrix.md` §"Tick 2-3 deferred COM checklist", the full tick calls for 12 measurements including balloon geometry and RGB color capture. Those require UIA or pixel-sampling and were not attempted here. This pass captures what Word's **object model** sees — enough to validate that the 10 hand-authored fixtures are parsed correctly and to give Phase 2 parsers a ground-truth diff target.

## Results — 10 of 10 fixtures validated

Word's object model dump (`Revisions` + `Comments` collections) on each fixture:

| Fixture                                   | Revisions                                     | Comments                                                                              |
|-------------------------------------------|-----------------------------------------------|---------------------------------------------------------------------------------------|
| fixture_01_single_comment                 | 0                                             | 1 — "Alice Reviewer" [AR] scope="brown fox"                                           |
| fixture_02_comment_with_reply             | 0                                             | 2 — parent + reply (Word reports reply via `Comment.Ancestor`; `reply_count`=1 on parent) |
| fixture_03_resolved_comment               | 0                                             | 1 — `done=true` exposed as `Comment.Done`                                              |
| fixture_04_multi_para_range               | 0                                             | 1 — "Alice Reviewer" [AR] scope spans 3 paragraphs                                    |
| fixture_05_single_ins                     | 1 × wdRevisionInsert "INSERTED TEXT "         | 0                                                                                     |
| fixture_06_single_del                     | 1 × wdRevisionDelete "DELETED TEXT "          | 0                                                                                     |
| fixture_07_mixed_ins_del                  | 3 (ins "ins1 ", del "del1 ", ins "ins2")      | 0                                                                                     |
| fixture_08_move_from_to                   | 2 × (wdRevisionMovedFrom + wdRevisionMovedTo) | 0                                                                                     |
| fixture_09_rPrChange_bold                 | 1 × wdRevisionProperty "Now bold (was plain)."| 0                                                                                     |
| fixture_10_multiple_reviewers             | 2 (Alice ins + Bob del)                       | 0 (people.xml lists both authors)                                                     |

All ten match the authoring intent exactly. Notable confirmations:

- **Move pairing.** Word's object model reports `wdRevisionMovedFrom` **and** `wdRevisionMovedTo` separately with identical `range_text` — our pairing model in `revisions_notes.md` §1.2 is correct.
- **rPrChange is wdRevisionProperty.** The `Revisions.Type` enum bucket for `<w:rPrChange>` is `wdRevisionProperty (3)`, not a distinct value. This is implementation guidance for Phase 2 — a single `Inserted`/`Deleted`/`Property` enum in our IR matches Word's own model.
- **Comment scope.** Word's `Comment.Scope.Text` returns the full range (spanning `\r`-separated paragraph boundaries for multi-para ranges), so our parser's representation of range as `(start: RunRef, end: RunRef)` spanning a flat glyph list is right.
- **Reply tree (fixture 02).** Word's COM exposes the reply via `Comment.Ancestor` on the child and `Comment.Replies.Count == 1` on the parent. Our P-10 implementation joins by `paraIdParent` from `commentsExtended.xml`, which is the underlying XML mechanism Word uses.
- **Done flag (fixture 03).** `Comment.Done == True` is observed when `<w15:commentEx w15:done="1"/>` is set. Our P-10 parser surfaces this on `Comment.resolved`.
- **Multi-author (fixture 10).** Both authors appear in `Document.Revisions` with their respective revision types; `people.xml` is referenced via the standard rels. This validates I-03's color-index assignment input source.

## Fixture build fix (2026-04-25)

The earlier 3 failures (`fixture_02`, `fixture_03`, `fixture_10`) traced to wrong `Content-Type` strings emitted by `tools/fixtures/comments_samples/build_comments_samples.py`. Word 16.0's strict-mode `Documents.Open` rejects:

| Part                       | Old (rejected)                                   | New (accepted)                                                                |
|----------------------------|--------------------------------------------------|-------------------------------------------------------------------------------|
| `commentsExtended.xml`     | `application/vnd.ms-word.commentsExtended+xml`   | `application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml` |
| `people.xml`               | `application/vnd.ms-word.people+xml`             | `application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml`             |

Both forms appear in the wild (older Microsoft samples use `vnd.ms-word.*`), but Word 16.0's strict open path only accepts the `openxmlformats-officedocument.wordprocessingml.*` flavor for these parts. Diagnosed by saving `OpenAndRepair`-output and diffing the content types Word rewrote. Fix is one-line per part in the build script.

## Not captured in this pass

These need a future session:

- Balloon x-offset, width, border width, fill RGB (requires UIA or pixel-sampling a rendered page)
- Author-color palette for Alice vs Bob (R-02 in the attack matrix) — fixture 10 now Word-OK; pixel-sampling pass can proceed
- Strikethrough line Y for CJK glyphs (R-03) — needs a CJK-body revision fixture; the current fixture set is Latin-only
- Connector-line style + endpoints (R-07)
- Stacking geometry when multiple balloons cluster on the same Y (R-06)

Any of the above is a candidate 1-tick follow-up; fixture 02/03/10 are no longer blockers.

## Regeneration

```bash
python tools/metrics/measure_comments_tracked_changes_com.py
cp tools/metrics/output/comments_tracked_changes_com.json docs/spec/comments_tracked_changes/com_measurements/
```
