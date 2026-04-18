# Word COM measurement snapshot — Tick 2-3 partial

Pragmatic pass of the Tick 2-3 COM measurement on 2026-04-18 against Word 16.0 (Office 2016/365 family).

## Scope

Per `../attack_matrix.md` §"Tick 2-3 deferred COM checklist", the full tick calls for 12 measurements including balloon geometry and RGB color capture. Those require UIA or pixel-sampling and were not attempted here. This pass captures what Word's **object model** sees — enough to validate that the 10 hand-authored fixtures are parsed correctly and to give Phase 2 parsers a ground-truth diff target.

## Results — 7 of 10 fixtures validated

Word's object model dump (`Revisions` + `Comments` collections) on each successfully-opened fixture:

| Fixture                                   | Revisions                                     | Comments                                                  |
|-------------------------------------------|-----------------------------------------------|-----------------------------------------------------------|
| fixture_01_single_comment                 | 0                                             | 1 — "Alice Reviewer" [AR] scope="brown fox"               |
| fixture_04_multi_para_range               | 0                                             | 1 — "Alice Reviewer" [AR] scope spans 3 paragraphs        |
| fixture_05_single_ins                     | 1 × wdRevisionInsert "INSERTED TEXT "         | 0                                                         |
| fixture_06_single_del                     | 1 × wdRevisionDelete "DELETED TEXT "          | 0                                                         |
| fixture_07_mixed_ins_del                  | 3 (ins "ins1 ", del "del1 ", ins "ins2")      | 0                                                         |
| fixture_08_move_from_to                   | 2 × (wdRevisionMovedFrom + wdRevisionMovedTo) | 0                                                         |
| fixture_09_rPrChange_bold                 | 1 × wdRevisionProperty "Now bold (was plain)."| 0                                                         |

All seven match the authoring intent exactly. Notable confirmations:

- **Move pairing.** Word's object model reports `wdRevisionMovedFrom` **and** `wdRevisionMovedTo` separately with identical `range_text` — our pairing model in `revisions_notes.md` §1.2 is correct.
- **rPrChange is wdRevisionProperty.** The `Revisions.Type` enum bucket for `<w:rPrChange>` is `wdRevisionProperty (3)`, not a distinct value. This is implementation guidance for Phase 2 — a single `Inserted`/`Deleted`/`Property` enum in our IR matches Word's own model.
- **Comment scope.** Word's `Comment.Scope.Text` returns the full range (spanning `\r`-separated paragraph boundaries for multi-para ranges), so our parser's representation of range as `(start: RunRef, end: RunRef)` spanning a flat glyph list is right.
- **Reply count = 0 in Word's COM.** Even where `commentsExtended.xml` is absent, `Comments.Replies.Count` is 0 — consistent. But note: the three failing fixtures all involve `commentsExtended.xml` or `people.xml`, so we haven't yet validated Word's reply-tree view in COM.

## Three failures — fixture-authoring defects to fix

| Fixture                                   | Error                                                   | Suspected cause                                          |
|-------------------------------------------|---------------------------------------------------------|----------------------------------------------------------|
| fixture_02_comment_with_reply             | `com_error` on `Documents.Open`                          | commentsExtended.xml schema detail — `paraIdParent` pointer is likely well-formed (our scanner reads it) but Word's validator is stricter |
| fixture_03_resolved_comment               | `com_error` on `Documents.Open`                          | commentsExtended.xml — same family of issue as 02        |
| fixture_10_multiple_reviewers             | `com_error` on `Documents.Open`                          | people.xml — may need specific `providerId` value (Word rejects "None") or additional `w15:presenceInfo` attributes |

These three need a dedicated debug pass: open each in Word UI to get a human-readable error, then repair the fixture builder. The fixture XML is **syntactically** correct (opens in python-docx, scanner reads all markers), so the defects are schema-level rather than XML-structural.

Until repaired, Phase 2 parser work can use fixtures 01 / 04-09 as ground truth. The three failing fixtures exercise features (reply threading, resolved state, multi-reviewer author palette) that can be validated later without blocking P-03…P-09 parser rows.

## Not captured in this pass

These need a future session:

- Balloon x-offset, width, border width, fill RGB (requires UIA or pixel-sampling a rendered page)
- Author-color palette for Alice vs Bob (R-02 in the attack matrix) — blocked on fixture 10 repair
- Strikethrough line Y for CJK glyphs (R-03) — needs a CJK-body revision fixture; the current fixture set is Latin-only
- Connector-line style + endpoints (R-07)
- Stacking geometry when multiple balloons cluster on the same Y (R-06)

Any of the above is a candidate 1-tick follow-up after fixture 02/03/10 are fixed.

## Regeneration

```bash
python tools/metrics/measure_comments_tracked_changes_com.py
cp tools/metrics/output/comments_tracked_changes_com.json docs/spec/comments_tracked_changes/com_measurements/
```
