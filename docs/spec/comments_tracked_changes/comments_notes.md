# Comments — ECMA-376 §17.13.1 notes

Summary of the Word comment model as used by Word 2013+ (`wordprocessingml.xml` + the `w15:`/`w16cid:` extensions). Prepared for the `feat/comments-tracked-changes` mission; serves as reference for parser and renderer work.

## 1. Parts involved

| Part                              | Purpose                                                                     | When present                           |
|-----------------------------------|-----------------------------------------------------------------------------|----------------------------------------|
| `word/document.xml`               | Holds the inline markers that pin a comment to body content                 | Always (no-op if no comments)          |
| `word/comments.xml`               | The comment bodies themselves                                               | Whenever any comment exists            |
| `word/commentsExtended.xml`       | Threading (`w15:paraIdParent`) and resolved state (`w15:done`)              | Word 2013+ when reply or resolve used  |
| `word/commentsIds.xml`            | Durable comment IDs (`w16cid:commentId`) that survive save cycles           | Word 2019+ (optional)                  |
| `word/people.xml`                 | Author presence / display-name / provider metadata                          | Word 2013+ when co-authoring used      |
| `[Content_Types].xml` overrides   | Content-type mapping for each of the above parts                            | Always when the part is present        |
| `word/_rels/document.xml.rels`    | Relationship from `document.xml` to each part                               | Always when the part is present        |

Content types + relationships used (exact strings):

```text
comments:
  ct:  application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml
  rel: http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments

commentsExtended:
  ct:  application/vnd.ms-word.commentsExtended+xml
  rel: http://schemas.microsoft.com/office/2011/relationships/commentsExtended

commentsIds:
  ct:  application/vnd.ms-word.commentsIds+xml
  rel: http://schemas.microsoft.com/office/2016/09/relationships/commentsIds

people:
  ct:  application/vnd.ms-word.people+xml
  rel: http://schemas.microsoft.com/office/2011/relationships/people
```

## 2. Inline markers in `document.xml`

### 2.1 `<w:commentRangeStart w:id="N"/>` and `<w:commentRangeEnd w:id="N"/>`

- Empty elements (self-closing).
- `w:id` is an integer that matches the `w:id` on the corresponding `<w:comment>` in `comments.xml`. IDs are document-local.
- The **range may span paragraphs, tables, and runs** — there is no requirement that start and end be in the same `<w:p>`. They may even sandwich whole sections.
- Order matters: `w:commentRangeStart` must precede `w:commentRangeEnd` in document order. Nested or overlapping ranges **are legal** — each is a separate id.
- The range defines which content Word paints with the "commented" highlight (typically a shaded fill in review mode). It is **not** the comment body — that lives in `comments.xml`.

### 2.2 `<w:commentReference w:id="N"/>`

- Must appear **inside a `<w:r>`** — it is a run-level child, not a paragraph-level marker.
- Conventionally the enclosing run carries `<w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>` so Word can style the small number balloon in its own text color. The style definition lives in `styles.xml`.
- The reference marker is what draws the in-margin indicator / balloon; removing it but leaving `commentRangeStart/End` produces a phantom highlight with no balloon.
- For a comment with N references (unusual but legal), Word draws one balloon per reference.

### 2.3 Practical consequences for rendering

- Highlight bounds = glyph run from `commentRangeStart(id)` to `commentRangeEnd(id)`. Must be computed **after** layout, because line wrapping determines which glyph rows get highlighted.
- Balloon anchor = glyph position of `commentReference(id)` inside its run, projected to the **right page margin** in LTR docs (or left in RTL).
- Stacking: multiple comments anchored near the same Y stack vertically in the margin; Word's algorithm packs them bottom-aligned to each anchor then pushes downward to avoid overlap. This is **not** in the spec — it's a Word display rule (see §5).

## 3. `comments.xml` body structure

```xml
<w:comments xmlns:w="…">
  <w:comment w:id="0"
             w:author="Alice Reviewer"
             w:date="2026-04-18T10:00:00Z"
             w:initials="AR">
    <w:p w14:paraId="00000010">
      <w:r><w:t>Comment body text…</w:t></w:r>
    </w:p>
  </w:comment>
  <w:comment w:id="1" …>…</w:comment>
</w:comments>
```

### Attributes on `<w:comment>`

| Attribute      | Semantics                                                                 | Renderer use                        |
|----------------|---------------------------------------------------------------------------|-------------------------------------|
| `w:id`         | Integer, matches `commentRangeStart/End`/`commentReference` ids           | Join to inline markers              |
| `w:author`     | Author display name (free text)                                           | Balloon header; color lookup        |
| `w:date`       | ISO 8601 date-time                                                        | Balloon header timestamp            |
| `w:initials`   | 1–6 glyphs, author initials                                               | Small monogram on balloon header    |

### Body

The comment body is **zero or more `<w:p>` paragraphs**, with the same rich content model as body paragraphs (runs, tables, images — although Word practically emits only runs). Each paragraph may carry a `w14:paraId` attribute — this is the join key used by `commentsExtended.xml`.

### Ordering

Comments may appear in any order inside `<w:comments>`. Word conventionally writes them in ascending `w:id` order, but renderers must not rely on this.

## 4. `commentsExtended.xml` — threading and resolved state

```xml
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
  <w15:commentEx w15:paraId="00000010" w15:done="0"/>
  <w15:commentEx w15:paraId="00000011"
                 w15:paraIdParent="00000010"
                 w15:done="0"/>
  <w15:commentEx w15:paraId="00000020" w15:done="1"/>
</w15:commentsEx>
```

- One `<w15:commentEx>` per paragraph of every comment that Word wants to annotate (typically one per comment — match by `w15:paraId` on the comment body `<w:p>`).
- `w15:paraIdParent` turns a comment into a reply: the reply's `paraIdParent` equals the parent comment's `paraId`. Arbitrary depth is theoretically legal; Word's UI practically renders flat child lists.
- `w15:done` is `"1"` when the comment is **resolved** (Word ≥ 2013 UI). Resolved comments render in a desaturated style.
- The `w15:paraId` namespace belongs to the **comment body**, not the document body. These are 8-digit hex strings generated by Word; renderers may regenerate them but must update every reference consistently.

**Namespace subtlety.** Some Word versions write `w15:paraIdParent`, others accept `w15:parentParaId`. The canonical schema in MS-DOCX is `w15:paraIdParent`. Accept both when parsing; emit `w15:paraIdParent` when writing.

## 5. Word display behavior (renderer notes — not in spec)

These are behaviors observed in Word 2016+ that a faithful renderer should reproduce. They are **not** in ECMA-376.

| Aspect                          | Rule                                                                                                      |
|---------------------------------|-----------------------------------------------------------------------------------------------------------|
| Balloon position                | Right margin in LTR; anchored to the Y of the first character of `commentRangeStart` (glyph top).          |
| Balloon width                   | Fixed fraction of page margin; Word default ≈ page margin − 0.25" padding.                                 |
| Balloon fill                    | Light tint of the author's assigned color; border = saturated variant of same color.                       |
| Author color assignment         | Word assigns a color per author from an internal palette (same author gets same color across sessions).    |
| Connector line                  | A dotted line runs from the in-text reference marker to the balloon.                                       |
| Stacking                        | Multiple balloons near the same Y stack downward with 2pt gap; later balloons push up only if no overlap.  |
| Resolved (`w15:done=1`)         | Renders desaturated + 50% opacity; connector line dimmed.                                                  |
| Reply indent                    | Reply balloons are horizontally nested (indented ≈ 12pt) relative to their parent within the same balloon. |
| Hidden (no references visible)  | If all references are hidden (e.g. inside `<w:vanish/>`), balloon is not drawn but comment data remains.   |

**Implication for Oxi.** The display rules above live in the renderer, not the spec. Path A bottom-5 SSIM gains are not expected — but golden-test screenshots will be needed for any comment-bearing fixture.

## 6. JIS X 4051 / 組版 interaction

- JIS X 4051 rules (kinsoku, yakumono, character spacing) apply inside comment balloon text exactly as they do in body text; the balloon is a sub-layout with its own line length and margin. No special cross-rule is specified.
- Body-side line wrapping is **not** altered by comment markers — `commentRangeStart/End` are zero-width.
- Some layout engines (LibreOffice) insert a zero-width marker glyph which can shift kinsoku classification. Word does not.

## 7. Known Word-vs-spec divergences

| Item                                              | Spec?         | Word behavior                                                  |
|---------------------------------------------------|---------------|----------------------------------------------------------------|
| `w15:done` resolved state                         | Not in Part 1 | Word 2013+ UI-level resolve                                    |
| `w15:paraIdParent` threading                      | Not in Part 1 | Word 2013+; drives reply tree                                  |
| `w16cid:commentId` (durable IDs)                  | Not in Part 1 | Word 2019+; survives save-as roundtrips                        |
| `<w:comment>` body allowing tables and images     | Allowed       | Word writes runs only; unusual bodies may not round-trip       |
| Overlapping / nested comment ranges               | Allowed       | Word renders but the UI collapses overlaps to outer            |
| Balloon geometry                                  | Not in spec   | See §5                                                         |

## 8. Parser checklist (for Phase 2)

- [ ] Detect `word/comments.xml` via relationship (not filename — allow rename).
- [ ] Parse `<w:comment>` as `Comment { id, author, date, initials, runs }`.
- [ ] Parse optional `word/commentsExtended.xml`; map `paraId → paraIdParent` for reply tree.
- [ ] Parse optional `word/commentsIds.xml`; stash durable IDs for round-trip.
- [ ] In `document.xml`, record `(commentId → { rangeStart: RunRef, rangeEnd: RunRef, reference: RunRef[] })`.
- [ ] Do not drop markers; zero-width placeholder in the Run stream so renderer can query glyph positions later.
- [ ] Fail gracefully if `commentRangeStart` has no matching `End` (Word writes these occasionally after manual edits) — treat as open-ended through EOF.

## 9. Test coverage in this repo

See `tools/fixtures/comments_samples/` (built 2026-04-18):

| Fixture  | Exercises                                          |
|----------|----------------------------------------------------|
| 01       | Single comment, one paragraph                      |
| 02       | Comment + one reply (`paraIdParent`)               |
| 03       | Resolved (`w15:done="1"`)                          |
| 04       | Range spans three paragraphs                       |
| (05-10)  | Tracked-changes coverage — see `revisions_notes.md`|

## 10. References

- ECMA-376 Part 1, 5th edition, §17.13.1 *Annotations* → *Comments*
- ECMA-376 Part 1, 5th edition, §22.1.2.56 `<w:commentRangeStart>` etc.
- `[MS-DOCX]` §2.2 Extension elements — `w15:commentEx`, `w15:person`, `w16cid:commentId`
- Microsoft OpenSpecs `[MS-DOCX]` latest revision — canonical reference for the `w15`/`w16cid` namespaces
