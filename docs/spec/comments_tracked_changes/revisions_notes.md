# Tracked changes (revisions) — ECMA-376 §17.13.5 notes

Summary of Word's revision-tracking model. Prepared for the `feat/comments-tracked-changes` mission; pairs with `comments_notes.md`.

## 1. Element taxonomy

Revisions in ECMA-376 Part 1 §17.13.5 split into three categories. A parser needs to handle all three because Word writes them indiscriminately.

### 1.1 Content insertions / deletions

| Element              | Role                                                                                     | Where it appears                  |
|----------------------|------------------------------------------------------------------------------------------|-----------------------------------|
| `<w:ins>`            | Wraps one or more runs that were **inserted**.                                           | Inside a paragraph (`<w:p>`)      |
| `<w:del>`            | Wraps one or more runs that were **deleted**.                                            | Inside a paragraph (`<w:p>`)      |
| `<w:delText>`        | Replaces `<w:t>` inside a deleted run so the text doesn't re-appear if revs are accepted.| Inside `<w:r>` inside `<w:del>`   |
| `<w:delInstrText>`   | Deleted counterpart of `<w:instrText>` (field instructions).                             | Inside `<w:r>` inside `<w:del>`   |

Attribute shape (on `<w:ins>` and `<w:del>`):

| Attribute   | Type          | Required | Note                                          |
|-------------|---------------|----------|-----------------------------------------------|
| `w:id`      | ST_DecimalNumber | Yes   | Unique per revision inside the document; **NOT durable across saves**. |
| `w:author`  | string        | Yes      | Free-text display name                        |
| `w:date`    | ST_DateTime   | No       | ISO 8601                                      |

### 1.2 Content moves

| Element                      | Role                                             |
|------------------------------|--------------------------------------------------|
| `<w:moveFrom>`               | Runs that were moved **from** this location.     |
| `<w:moveTo>`                 | Runs that were moved **to** this location.       |
| `<w:moveFromRangeStart>` / `…End>` | Zero-width markers wrapping the source span. |
| `<w:moveToRangeStart>` / `…End>`   | Zero-width markers wrapping the destination. |

**Pairing.** The `w:id` on `moveFromRangeStart/End` and `moveToRangeStart/End` is shared across the four elements — they reference each other via `w:id`. The underlying `<w:moveFrom>`/`<w:moveTo>` wrappers carry their own independent `w:id` (for revision-history bookkeeping) plus a `w:name` that matches between the move-from and move-to sides.

Attribute shape (on `Range*`):

| Attribute   | Required | Note                                               |
|-------------|----------|----------------------------------------------------|
| `w:id`      | Yes      | Pairs source/destination spans                     |
| `w:author`  | Yes      | Same author on both ends                           |
| `w:date`    | No       | Same date on both ends                             |
| `w:name`    | No       | Opaque label linking `moveFrom` ↔ `moveTo`         |

### 1.3 Property changes

These are the "I changed this *property*" revisions. They record the **prior** state of the property so the diff can be rendered.

| Element                | Captured prior state      | Owner element           |
|------------------------|---------------------------|-------------------------|
| `<w:rPrChange>`        | Prior `<w:rPr>`           | Run (`<w:r>`)           |
| `<w:pPrChange>`        | Prior `<w:pPr>`           | Paragraph (`<w:p>`)     |
| `<w:tblPrChange>`      | Prior `<w:tblPr>`         | Table (`<w:tbl>`)       |
| `<w:tblGridChange>`    | Prior `<w:tblGrid>`       | Table (`<w:tbl>`)       |
| `<w:trPrChange>`       | Prior `<w:trPr>`          | Table row (`<w:tr>`)    |
| `<w:tcPrChange>`       | Prior `<w:tcPr>`          | Table cell (`<w:tc>`)   |
| `<w:sectPrChange>`     | Prior `<w:sectPr>`        | Section (`<w:sectPr>`)  |
| `<w:numberingChange>`  | Prior numbering state     | Paragraph               |

**Subtle.** The owner element's current properties are the **new** state; the `Change` child holds the **prior** state as a full copy of the relevant property container. Accepting the revision means discarding the `Change` element. Rejecting means moving the inner `<w:rPr>`/`<w:pPr>`/etc. up, replacing the owner's current properties.

Same attribute shape as `w:ins` (`w:id`, `w:author`, `w:date`).

## 2. Block-level insertion / deletion

A paragraph itself can be inserted or deleted as a whole. In Word this is expressed **without** a top-level `<w:ins>` around the paragraph — instead:

- **Paragraph inserted:** the paragraph's `<w:pPr>` contains `<w:rPr><w:ins …/></w:rPr>` on the paragraph-mark run properties. The paragraph-mark pilcrow is what counts as inserted.
- **Paragraph deleted:** `<w:pPr><w:rPr><w:del …/></w:rPr>`. The pilcrow is deleted. All body runs inside are typically also wrapped in individual `<w:del>` blocks so that accept/reject can discard them cohesively.

This means a parser cannot assume that "inserted paragraph" implies a wrapping `<w:ins>`; it must also inspect `pPr/rPr`.

## 3. Acceptance / rejection semantics (reference)

Per the spec, the revisions form an **immutable log** embedded in the document. An editor computes the "accept all" / "reject all" views by walking the tree and:

| Revision type      | Accept                                                    | Reject                                                |
|--------------------|-----------------------------------------------------------|-------------------------------------------------------|
| `<w:ins>`          | Unwrap (keep children)                                    | Delete wrapper + children                             |
| `<w:del>`          | Delete wrapper + children                                 | Unwrap + convert `<w:delText>` back to `<w:t>`        |
| `<w:moveFrom>`     | Delete wrapper + children                                 | Unwrap                                                |
| `<w:moveTo>`       | Unwrap                                                    | Delete wrapper + children                             |
| `<w:rPrChange>`    | Delete the `Change` element (keep current `<w:rPr>`)      | Replace current `<w:rPr>` with the one inside `Change`|
| Other `*PrChange`  | Same: drop `Change`, or replace owner properties          | Same principle                                        |

Phase 2 Oxi will likely defer accept/reject to a later session — only the render of "show all revisions" is needed first.

## 4. Word display behavior (renderer notes — not in spec)

| Aspect                           | Rule                                                                                                           |
|----------------------------------|----------------------------------------------------------------------------------------------------------------|
| Insert rendering                 | Single underline; text in author color; underline color = same color.                                          |
| Delete rendering                 | Single strikethrough; text in author color; strikethrough color = same color.                                  |
| Move-from / move-to              | Word uses double-underline (move-to) and double-strikethrough (move-from) by default, or moved-arrow margin mark.|
| Property change                  | Depends on property — e.g. `rPrChange` of bold → text rendered bold with a descriptive balloon in margin.       |
| Margin change bar                | Thin vertical bar in the left outer margin (or right, user-configurable) on every line that contains any revision.|
| Author-specific color            | Same author-color palette as comments (§5 in `comments_notes.md`); stable within session.                      |
| Insert/delete interleave order   | Rendered in document order; adjacent ins+del common from a "replace" operation.                                |
| Paragraph-mark revisions         | Pilcrow glyph itself rendered colored + underlined/strikethrough — visible only when "show formatting" is on.   |

**Display modes Word supports.** The spec doesn't define these but the renderer must decide:

1. **All markup** — render every revision marker visually.
2. **Simple markup** — hide insert/delete styling, keep margin change bars only.
3. **No markup** — treat document as if all revisions were accepted.
4. **Original** — treat as if all revisions were rejected.

Oxi will likely default to mode (1) and treat (3)/(4) as derived views.

## 5. JIS X 4051 / kinsoku interaction

- `<w:ins>` and `<w:del>` are run-level wrappers; the text inside them participates in line composition exactly like any other run.
- `<w:delText>` behaves identically to `<w:t>` for line-break classification — strikethrough is a visual decoration, not a typesetting hint.
- Move markers (`moveFromRangeStart` etc.) are zero-width and do not affect wrapping.
- JIS X 4051 has nothing to say specifically about revision rendering; existing yakumono / kinsoku / character-spacing rules apply as normal.

## 6. Known Word-vs-spec divergences

| Item                                                  | Spec?              | Word behavior                                                    |
|-------------------------------------------------------|--------------------|------------------------------------------------------------------|
| Paragraph-level insert/delete via `pPr/rPr`           | Yes (§17.13.5.18)  | Easy to miss — not a wrapping `<w:ins>`                          |
| `<w:delInstrText>` for field code deletion            | Yes                | Rare in practice                                                 |
| `<w:sectPrChange>` tracked section-break revisions    | Yes                | Word writes them but UI rarely surfaces them                     |
| Move rendering as "moveFrom text with arrow"          | Not in spec        | Word's default; configurable in Word options                     |
| Change bar position                                   | Not in spec        | User preference; emitted as `<w:trackChanges>` in settings.xml   |
| Author color palette                                  | Not in spec        | Implementation-defined                                            |
| `w:id` durability                                     | Not durable        | Renumbered freely on save; do not use as stable identifier       |

## 7. Parser checklist (for Phase 2)

- [ ] Treat `<w:ins>`, `<w:del>`, `<w:moveFrom>`, `<w:moveTo>` as transparent run containers — their children are flattened into the run stream, with a `RevisionMarker` attached to each run.
- [ ] Track active revision scope via a stack while walking `document.xml` so nested revisions are possible (e.g. an `rPrChange` inside an `ins` run).
- [ ] Parse `*Change` property-change elements into a `PriorProperty(kind, body)` struct; store alongside the current properties.
- [ ] Detect paragraph-mark `<w:ins>`/`<w:del>` in `pPr/rPr` and mark the paragraph as block-inserted / block-deleted.
- [ ] Collect unique `w:author` values into an author table; look up author color at render time.
- [ ] Pair `moveFromRangeStart/End` ↔ `moveToRangeStart/End` via matching `w:id`; store cross-reference in the IR so the renderer can draw move arrows.

## 8. IR sketch (for Phase 2 planning only; not implementation)

```rust
pub struct RevisionMeta {
    pub id: u32,
    pub author: String,
    pub date: Option<DateTime<Utc>>,
}

pub enum RevisionKind {
    Inserted(RevisionMeta),
    Deleted(RevisionMeta),
    MoveFrom { meta: RevisionMeta, pair_id: u32, name: Option<String> },
    MoveTo   { meta: RevisionMeta, pair_id: u32, name: Option<String> },
    PropertyChange {
        meta: RevisionMeta,
        kind: PriorPropertyKind,   // rPr / pPr / tblPr / …
        prior: PriorPropertyBody,  // serialised original
    },
}

pub struct Run {
    pub text: String,
    pub rpr: RunProperties,
    pub revisions: SmallVec<[RevisionKind; 1]>,  // usually 0 or 1
}
```

## 9. Test coverage in this repo

See `tools/fixtures/comments_samples/` (built 2026-04-18):

| Fixture  | Exercises                                              |
|----------|--------------------------------------------------------|
| 05       | Single `<w:ins>`                                       |
| 06       | Single `<w:del>`                                       |
| 07       | Mixed `<w:ins>` + `<w:del>` in one paragraph           |
| 08       | `<w:moveFrom>` + `<w:moveTo>` between two paragraphs   |
| 09       | `<w:rPrChange>` (bold toggle)                          |
| 10       | Two reviewers — Alice's ins + Bob's del (color test)   |
| (01-04)  | Comment coverage — see `comments_notes.md`             |

## 10. References

- ECMA-376 Part 1, 5th edition, §17.13.5 *Revisions*
- ECMA-376 Part 1, 5th edition, §22.1.2 run and paragraph property schemas (for the `*Change` elements)
- `[MS-DOCX]` §2.1.1 — Word-specific extensions to revisions
- `word/settings.xml` — `<w:trackChanges/>` toggles whether Word writes revisions; a document can contain pre-existing revisions without this toggle being set.
