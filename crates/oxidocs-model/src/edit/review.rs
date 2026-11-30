// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Track Changes: editing with changes recorded, and Word's Accept and
//! Reject.
//!
//! [`track_edits`] turns the edits an editor makes for typing, deleting
//! and Enter into the tracked ones Word makes while Track Changes is on.
//! [`revisions_in`] and [`revision_marks`] find the changes a selection
//! touches and every change in reading order; the `review` edit accepts or
//! rejects them:
//! - an insertion (w:ins, w:moveTo) accepted stays as plain content, and
//!   rejected goes; a deletion (w:del, w:moveFrom) the other way round, its
//!   deleted text coming back as text when it is rejected;
//! - an inserted paragraph mark rejected, or a deleted one accepted, joins
//!   its paragraph with the next;
//! - a formatting change (w:rPrChange, w:pPrChange, and the table ones)
//!   accepted keeps the new formatting, and rejected puts back the old;
//! - an inserted table row rejected, or a deleted one accepted, goes.

use std::collections::HashSet;

use super::{
    apply, attr, children, children_mut, coalesce, count, entries, inline_len, localize, max_revision_id, paragraph_texts,
    prefix, revision_attrs, story_list_mut, Edit, EditError, Patch, Pos, Story,
};
use crate::content::{Block, CellItem, Inline, Paragraph, RowItem, RunItem};
use crate::package::DocxModel;
use crate::props::Props;
use crate::xml::{Element, Node};

// ---------------------------------------------------------------------------
// Editing with changes tracked
// ---------------------------------------------------------------------------

/// Each paragraph's length in positions.
fn lengths(model: &DocxModel, story: &Story) -> Result<Vec<usize>, EditError> {
    Ok(paragraph_texts(model, story)?.iter().map(|s| count(s)).collect())
}

/// A position as one number through the story, a paragraph mark counting one.
fn flat(lens: &[usize], p: &Pos) -> usize {
    lens[..p.para.min(lens.len())].iter().map(|l| l + 1).sum::<usize>() + p.offset
}

fn unflat(lens: &[usize], story: &Story, mut f: usize) -> Pos {
    for (para, l) in lens.iter().enumerate() {
        if f <= *l {
            return Pos { story: story.clone(), para, offset: f };
        }
        f -= l + 1;
    }
    let para = lens.len().saturating_sub(1);
    Pos { story: story.clone(), para, offset: lens.last().copied().unwrap_or(0) }
}

/// Where a position an editor worked out as if `[from, ...)` had been
/// deleted outright lies once the deletion is tracked and its text stays,
/// up to `end`.
fn shift(p: &Pos, from: &Pos, end: &Pos) -> Pos {
    if p.story != from.story || (p.para, p.offset) < (from.para, from.offset) {
        return p.clone();
    }
    if p.para == from.para {
        Pos { story: p.story.clone(), para: end.para, offset: end.offset + (p.offset - from.offset) }
    } else {
        Pos { story: p.story.clone(), para: p.para + (end.para - from.para), offset: p.offset }
    }
}

fn map_positions(e: &Edit, f: &impl Fn(&Pos) -> Pos) -> Edit {
    match e {
        Edit::InsertText { at, text } => Edit::InsertText { at: f(at), text: text.clone() },
        Edit::Delete { from, to } => Edit::Delete { from: f(from), to: f(to) },
        Edit::Replace { from, to, text } => Edit::Replace { from: f(from), to: f(to), text: text.clone() },
        Edit::SplitParagraph { at } => Edit::SplitParagraph { at: f(at) },
        Edit::FormatText { from, to, patch } => Edit::FormatText { from: f(from), to: f(to), patch: patch.clone() },
        Edit::FormatParagraphs { from, to, patch } => Edit::FormatParagraphs { from: f(from), to: f(to), patch: patch.clone() },
        Edit::InsertInline { at, inline } => Edit::InsertInline { at: f(at), inline: inline.clone() },
        other => other.clone(),
    }
}

/// The tracked edits Word makes, with Track Changes on, for edits an editor
/// made as if it were off, by `author` at `date`:
/// - typed text goes in as an insertion;
/// - a deletion marks the text deleted, and it stays (text the same author
///   inserted goes outright);
/// - typing over a range marks it deleted and types after it;
/// - Enter breaks the paragraph and marks the new paragraph mark inserted.
///
/// The editor worked out its positions as if deleted text went; each
/// position after a deletion is moved past the text that stays, and so is
/// `cursor`, which comes back with the edits. Other edits pass unchanged.
pub fn track_edits(model: &DocxModel, edits: &[Edit], author: &str, date: &str, cursor: Option<&Pos>) -> Result<(Vec<Edit>, Option<Pos>), EditError> {
    let mut work = model.clone();
    let mut moves: Vec<(Pos, Pos)> = Vec::new();
    let rebase = |p: &Pos, moves: &[(Pos, Pos)]| moves.iter().fold(p.clone(), |p, (from, end)| shift(&p, from, end));
    let mut out = Vec::new();
    for e in edits {
        let e = map_positions(e, &|p| rebase(p, &moves));
        let rev = |work: &DocxModel| revision_attrs(max_revision_id(work) + 1, author, date);
        let mut push = |work: &mut DocxModel, edit: Edit| -> Result<(), EditError> {
            apply(work, &edit)?;
            out.push(edit);
            Ok(())
        };
        match e {
            Edit::InsertText { at, text } => {
                let revision = rev(&work);
                push(&mut work, Edit::InsertTracked { at, text, revision })?;
            }
            Edit::Delete { ref from, ref to } | Edit::Replace { ref from, ref to, .. } => {
                let (from, to) = if (to.para, to.offset) < (from.para, from.offset) { (to.clone(), from.clone()) } else { (from.clone(), to.clone()) };
                if from == to {
                    // Nothing to delete: a replace only types.
                    if let Edit::Replace { text, .. } = &e {
                        let revision = rev(&work);
                        push(&mut work, Edit::InsertTracked { at: from, text: text.clone(), revision })?;
                    }
                    continue;
                }
                let story = from.story.clone();
                let before = lengths(&work, &story)?;
                let revision = rev(&work);
                push(&mut work, Edit::DeleteTracked { from: from.clone(), to: to.clone(), revision })?;
                let after = lengths(&work, &story)?;
                let gone = before.iter().map(|l| l + 1).sum::<usize>() - after.iter().map(|l| l + 1).sum::<usize>();
                let end = unflat(&after, &story, flat(&before, &to) - gone);
                if let Edit::Replace { text, .. } = &e {
                    if !text.is_empty() {
                        let revision = rev(&work);
                        push(&mut work, Edit::InsertTracked { at: end.clone(), text: text.clone(), revision })?;
                    }
                }
                moves.push((from, end));
            }
            Edit::SplitParagraph { at } => {
                push(&mut work, Edit::SplitParagraph { at: at.clone() })?;
                // The new mark ends the first half.
                let mut ins = Element::new("w:ins");
                for (k, v) in rev(&work) {
                    ins.set_attr(k, v);
                }
                let next = Pos { para: at.para + 1, offset: 0, ..at.clone() };
                push(&mut work, Edit::FormatText { from: at, to: next, patch: Patch { set: vec![ins], ..Default::default() } })?;
            }
            other => push(&mut work, other)?,
        }
    }
    Ok((out, cursor.map(|c| rebase(c, &moves))))
}

// ---------------------------------------------------------------------------
// Finding changes
// ---------------------------------------------------------------------------

fn id_of(attrs: &[(String, String)]) -> Option<String> {
    attr(attrs, "w:id").map(str::to_string)
}

fn is_insert(name: &str) -> bool {
    matches!(name, "w:ins" | "w:moveTo")
}

/// The revision on a paragraph's mark: its w:ins or w:del (or move) element.
fn mark_revision(p: &Paragraph) -> Option<&Element> {
    let rpr = p.props.as_ref()?.get("w:rPr")?;
    rpr.elements().find(|e| matches!(e.name.as_str(), "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo"))
}

/// The formatting change in a bag (w:rPrChange in a w:rPr, ...).
fn change_of(props: &Props) -> Option<&Element> {
    props.get(&format!("{}Change", props.name()))
}

/// Revision ids in `v` whose characters meet `[lo, hi)` (with `caret`,
/// whose span holds `lo`, edges included), starting at position `pos`.
fn ids_in(v: &[Inline], pos: &mut usize, lo: usize, hi: usize, caret: bool, out: &mut Vec<String>) {
    for i in v {
        let start = *pos;
        let len = inline_len(i);
        let hit = if caret { start <= lo && lo <= start + len } else { start < hi && start + len > lo };
        if hit {
            match i {
                Inline::Revision(r) => out.extend(id_of(&r.attrs)),
                Inline::Run(r) => out.extend(r.props.as_ref().and_then(change_of).and_then(|c| id_of(&c.attrs))),
                _ => {}
            }
            if let Some(c) = children(i) {
                let mut p = start + count(&prefix(i));
                ids_in(c, &mut p, lo, hi, caret, out);
            }
        }
        *pos = start + len;
    }
}

/// The ids of the changes between `from` and `to` (at a caret, those it
/// touches): text inserted or deleted, formatting changed, and paragraph
/// marks inserted or deleted, the paragraphs' own formatting changes
/// included. Word's Accept and Reject act on these.
pub fn revisions_in(model: &DocxModel, from: &Pos, to: &Pos) -> Result<Vec<String>, EditError> {
    let (from, to) = if (to.para, to.offset) < (from.para, from.offset) { (to, from) } else { (from, to) };
    let caret = from == to;
    let (lf, lt) = (localize(model, from)?, localize(model, to)?);
    let all = entries(model, &from.story)?;
    let mut out = Vec::new();
    for (k, e) in all.iter().enumerate().take(to.para + 1).skip(from.para) {
        let p = e.para;
        let lo = if k == from.para { lf.offset } else { 0 };
        let hi = if k == to.para { lt.offset } else { usize::MAX };
        ids_in(&p.content, &mut 0, lo, hi, caret, &mut out);
        let end = super::list_len(&p.content);
        if k < to.para || (caret && lo == end) || (!caret && hi > end) {
            out.extend(mark_revision(p).and_then(|e| id_of(&e.attrs)));
        }
        out.extend(p.props.as_ref().and_then(change_of).and_then(|c| id_of(&c.attrs)));
    }
    let mut seen = HashSet::new();
    out.retain(|id| seen.insert(id.clone()));
    Ok(out)
}

/// A change in the body, where it starts.
#[derive(Debug, Clone, PartialEq, serde::Serialize)]
pub struct RevisionMark {
    pub id: String,
    /// "insert", "delete", "format" or "paragraph" (a paragraph mark
    /// inserted or deleted).
    pub kind: String,
    pub author: String,
    pub date: String,
    pub at: Pos,
}

/// Every change in the body, in reading order, each once (where it starts):
/// for Word's Previous and Next.
pub fn revision_marks(model: &DocxModel) -> Result<Vec<RevisionMark>, EditError> {
    fn walk(v: &[Inline], pos: &mut usize, para: usize, lead: usize, out: &mut Vec<RevisionMark>) {
        for i in v {
            let start = *pos;
            let mark = |attrs: &[(String, String)], kind: &str| RevisionMark {
                id: attr(attrs, "w:id").unwrap_or("").to_string(),
                kind: kind.into(),
                author: attr(attrs, "w:author").unwrap_or("").to_string(),
                date: attr(attrs, "w:date").unwrap_or("").to_string(),
                at: Pos::body(para, lead + start),
            };
            match i {
                Inline::Revision(r) => out.push(mark(&r.attrs, if is_insert(&r.name) { "insert" } else { "delete" })),
                Inline::Run(r) => {
                    if let Some(c) = r.props.as_ref().and_then(change_of) {
                        out.push(mark(&c.attrs, "format"));
                    }
                }
                _ => {}
            }
            if let Some(c) = children(i) {
                let mut p = start + count(&prefix(i));
                walk(c, &mut p, para, lead, out);
            }
            *pos = start + inline_len(i);
        }
    }
    let mut out = Vec::new();
    for (k, e) in entries(model, &Story::Body)?.iter().enumerate() {
        if let Some(c) = e.para.props.as_ref().and_then(change_of) {
            out.push(RevisionMark {
                id: attr(&c.attrs, "w:id").unwrap_or("").to_string(),
                kind: "format".into(),
                author: attr(&c.attrs, "w:author").unwrap_or("").to_string(),
                date: attr(&c.attrs, "w:date").unwrap_or("").to_string(),
                at: Pos::body(k, e.lead),
            });
        }
        walk(&e.para.content, &mut 0, k, e.lead, &mut out);
        if let Some(m) = mark_revision(e.para) {
            out.push(RevisionMark {
                id: attr(&m.attrs, "w:id").unwrap_or("").to_string(),
                kind: "paragraph".into(),
                author: attr(&m.attrs, "w:author").unwrap_or("").to_string(),
                date: attr(&m.attrs, "w:date").unwrap_or("").to_string(),
                at: Pos::body(k, e.lead + super::list_len(&e.para.content)),
            });
        }
    }
    let mut seen = HashSet::new();
    out.retain(|m| m.id.is_empty() || seen.insert(m.id.clone()));
    Ok(out)
}

// ---------------------------------------------------------------------------
// Accept and Reject
// ---------------------------------------------------------------------------

/// Which changes a review takes: those with these ids, or all.
#[derive(Clone, Copy)]
struct Pick<'a>(Option<&'a HashSet<String>>);

impl Pick<'_> {
    fn takes(&self, attrs: &[(String, String)]) -> bool {
        self.0.is_none_or(|s| attr(attrs, "w:id").is_some_and(|id| s.contains(id)))
    }
}

/// Deleted text that comes back: its items turn into their plain forms.
fn undelete(v: &mut [Inline]) {
    for i in v.iter_mut() {
        if let Inline::Run(r) = i {
            for c in r.content.iter_mut() {
                let new = match std::mem::replace(c, RunItem::Tab) {
                    RunItem::DeletedText(t) => RunItem::Text(t),
                    RunItem::DeletedInstrText(t) => RunItem::InstrText(t),
                    other => other,
                };
                *c = new;
            }
        }
        if let Some(c) = children_mut(i) {
            undelete(c);
        }
    }
}

/// Accept or reject a formatting change in a bag held by `parent` (w:r,
/// w:p, w:tbl, w:tr, w:tc): accepted, the record goes; rejected, the old
/// formatting it holds comes back, keeping the `keep` properties (a
/// paragraph's mark formatting and section, which the record leaves out).
fn review_change(props: &mut Props, parent: &str, pick: Pick, accept: bool, keep: &[&str]) {
    let name = props.name().to_string();
    let change = format!("{name}Change");
    let Some(ch) = props.get(&change).cloned() else { return };
    if !pick.takes(&ch.attrs) {
        return;
    }
    if accept {
        props.remove(&change);
        return;
    }
    let old = ch.child(&name).cloned().unwrap_or_else(|| Element::new(name.clone()));
    match Props::read(parent, &old) {
        Ok(mut fresh) => {
            for k in keep {
                if let Some(e) = props.get(k).cloned() {
                    let _ = fresh.set(e);
                }
            }
            *props = fresh;
        }
        Err(_) => props.remove(&change),
    }
}

fn review_inlines(v: &mut Vec<Inline>, pick: Pick, accept: bool) {
    let mut out = Vec::with_capacity(v.len());
    for mut it in std::mem::take(v) {
        if let Inline::Revision(r) = &mut it {
            if pick.takes(&r.attrs) {
                if is_insert(&r.name) == accept {
                    let mut inner = std::mem::take(&mut r.content);
                    if !is_insert(&r.name) {
                        undelete(&mut inner);
                    }
                    review_inlines(&mut inner, pick, accept);
                    out.extend(inner);
                }
                continue;
            }
        }
        if let Inline::Run(run) = &mut it {
            if let Some(p) = run.props.as_mut() {
                review_change(p, "w:r", pick, accept, &[]);
                if p.is_empty() {
                    run.props = None;
                }
            }
        }
        if let Some(c) = children_mut(&mut it) {
            review_inlines(c, pick, accept);
        }
        out.push(it);
    }
    *v = out;
}

/// Review a paragraph's own changes but its mark's; says whether its mark
/// goes (an insertion rejected, a deletion accepted) and, if so, whether it
/// was an insertion.
fn review_paragraph(p: &mut Paragraph, pick: Pick, accept: bool) -> Option<bool> {
    review_inlines(&mut p.content, pick, accept);
    coalesce(&mut p.content);
    let pp = p.props.as_mut()?;
    review_change(pp, "w:p", pick, accept, &["w:rPr", "w:sectPr"]);
    let mut gone = None;
    if let Some(rpr) = pp.get_mut("w:rPr") {
        // The mark's own formatting change.
        if let Some(ch) = rpr.child("w:rPrChange").cloned() {
            if pick.takes(&ch.attrs) {
                if !accept {
                    let marks: Vec<Node> = rpr
                        .children
                        .iter()
                        .filter(|n| matches!(n, Node::Element(e) if matches!(e.name.as_str(), "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo")))
                        .cloned()
                        .collect();
                    let old = ch.child("w:rPr").map(|o| o.children.clone()).unwrap_or_default();
                    rpr.children = marks.into_iter().chain(old).collect();
                }
                rpr.children.retain(|n| !matches!(n, Node::Element(e) if e.name == "w:rPrChange"));
            }
        }
        let rev = rpr.elements().find(|e| matches!(e.name.as_str(), "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo")).cloned();
        if let Some(rev) = rev.filter(|r| pick.takes(&r.attrs)) {
            rpr.children.retain(|n| !matches!(n, Node::Element(e) if e.name == rev.name));
            if is_insert(&rev.name) != accept {
                gone = Some(is_insert(&rev.name));
            }
        }
        if rpr.children.is_empty() && rpr.attrs.is_empty() {
            pp.remove("w:rPr");
        }
    }
    if pp.is_empty() {
        p.props = None;
    }
    gone
}

fn review_blocks(v: &mut Vec<Block>, pick: Pick, accept: bool) {
    let mut i = 0;
    while i < v.len() {
        match &mut v[i] {
            Block::Paragraph(p) => {
                if let Some(was_insert) = review_paragraph(p, pick, accept) {
                    // The mark goes: the paragraph joins the next one.
                    if let Some(Block::Paragraph(_)) = v.get(i + 1) {
                        let Block::Paragraph(mut next) = v.remove(i + 1) else { unreachable!() };
                        review_paragraph(&mut next, pick, accept);
                        let Block::Paragraph(p) = &mut v[i] else { unreachable!() };
                        p.content.append(&mut next.content);
                        coalesce(&mut p.content);
                        // An inserted paragraph rejected leaves the one it
                        // was split from as it was; a deleted mark accepted
                        // keeps the first paragraph's formatting (as Word
                        // joins), with the mark that now ends it.
                        let mark = next.props.as_ref().and_then(|pp| pp.get("w:rPr")).cloned();
                        if was_insert {
                            p.props = next.props;
                        } else {
                            let pp = p.props.get_or_insert_with(|| Props::new("w:pPr"));
                            pp.remove("w:rPr");
                            if let Some(m) = mark {
                                let _ = pp.set(m);
                            }
                            if pp.is_empty() {
                                p.props = None;
                            }
                        }
                    }
                }
            }
            Block::Table(t) => {
                review_change(&mut t.props, "w:tbl", pick, accept, &[]);
                review_rows(&mut t.rows, pick, accept);
                if !t.rows.iter().any(|r| matches!(r, RowItem::Row(_) | RowItem::Sdt(_) | RowItem::CustomXml(_) | RowItem::Revision(_))) {
                    v.remove(i);
                    continue;
                }
            }
            Block::Sdt(s) => review_blocks(&mut s.content, pick, accept),
            Block::CustomXml(w) => review_blocks(&mut w.content, pick, accept),
            Block::Revision(r) => {
                if pick.takes(&r.attrs) {
                    let Block::Revision(mut r) = v.remove(i) else { unreachable!() };
                    if is_insert(&r.name) == accept {
                        // What comes out is reviewed next, at its new place.
                        v.splice(i..i, std::mem::take(&mut r.content));
                    }
                    continue;
                }
                review_blocks(&mut r.content, pick, accept);
            }
            Block::Marker(_) | Block::AltChunk(_) => {}
        }
        i += 1;
    }
}

fn review_rows(v: &mut Vec<RowItem>, pick: Pick, accept: bool) {
    let mut i = 0;
    while i < v.len() {
        match &mut v[i] {
            RowItem::Row(row) => {
                let mut gone = false;
                if let Some(p) = row.props.as_mut() {
                    review_change(p, "w:tr", pick, accept, &["w:ins", "w:del"]);
                    let rev = p.children().find(|e| matches!(e.name.as_str(), "w:ins" | "w:del")).cloned();
                    if let Some(rev) = rev.filter(|r| pick.takes(&r.attrs)) {
                        p.remove(&rev.name);
                        gone = is_insert(&rev.name) != accept;
                    }
                    if p.is_empty() {
                        row.props = None;
                    }
                }
                if gone {
                    v.remove(i);
                    continue;
                }
                review_cells(&mut row.cells, pick, accept);
            }
            RowItem::Sdt(s) => review_rows(&mut s.content, pick, accept),
            RowItem::CustomXml(w) => review_rows(&mut w.content, pick, accept),
            RowItem::Revision(r) => {
                if pick.takes(&r.attrs) {
                    let RowItem::Revision(mut r) = v.remove(i) else { unreachable!() };
                    if is_insert(&r.name) == accept {
                        v.splice(i..i, std::mem::take(&mut r.content));
                    }
                    continue;
                }
                review_rows(&mut r.content, pick, accept);
            }
            RowItem::Marker(_) => {}
        }
        i += 1;
    }
}

fn review_cells(v: &mut Vec<CellItem>, pick: Pick, accept: bool) {
    let mut i = 0;
    while i < v.len() {
        match &mut v[i] {
            CellItem::Cell(c) => {
                if let Some(p) = c.props.as_mut() {
                    review_change(p, "w:tc", pick, accept, &[]);
                }
                review_blocks(&mut c.content, pick, accept);
                if c.content.is_empty() {
                    c.content.push(Block::Paragraph(Paragraph::default()));
                }
            }
            CellItem::Sdt(s) => review_cells(&mut s.content, pick, accept),
            CellItem::CustomXml(w) => review_cells(&mut w.content, pick, accept),
            CellItem::Revision(r) => {
                if pick.takes(&r.attrs) {
                    let CellItem::Revision(mut r) = v.remove(i) else { unreachable!() };
                    if is_insert(&r.name) == accept {
                        v.splice(i..i, std::mem::take(&mut r.content));
                    }
                    continue;
                }
                review_cells(&mut r.content, pick, accept);
            }
            CellItem::Marker(_) => {}
        }
        i += 1;
    }
}

/// Accept (or reject) the changes with these ids, or every change, in
/// every story (the `review` edit).
pub(super) fn review(model: &mut DocxModel, accept: bool, ids: Option<&[String]>) -> Result<(), EditError> {
    let set: Option<HashSet<String>> = ids.map(|v| v.iter().cloned().collect());
    let pick = Pick(set.as_ref());
    let mut stories = vec![Story::Body];
    stories.extend((0..model.headers_footers.len()).map(Story::HeaderFooter));
    stories.extend((0..model.footnotes.as_ref().map_or(0, Vec::len)).map(Story::Footnote));
    stories.extend((0..model.endnotes.as_ref().map_or(0, Vec::len)).map(Story::Endnote));
    stories.extend((0..model.comments.as_ref().map_or(0, Vec::len)).map(Story::Comment));
    for s in stories {
        let list = story_list_mut(model, &s)?;
        review_blocks(list, pick, accept);
        if list.is_empty() {
            list.push(Block::Paragraph(Paragraph::default()));
        }
    }
    Ok(())
}
