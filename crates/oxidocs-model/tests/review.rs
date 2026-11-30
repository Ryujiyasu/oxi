// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Track Changes in the editor: typing, deleting and Enter recorded as
//! changes, and Word's Accept and Reject of one change or all of them.

use oxidocs_model::edit::{self, apply_all, Edit, Pos, Story};
use oxidocs_model::xml::Element;
use oxidocs_model::{Block, DocxModel, Inline, Paragraph, Props, Run, RunItem};

const WHO: &str = "Ann";
const WHEN: &str = "2026-11-30T10:00:00Z";

fn doc(paras: &[&str]) -> DocxModel {
    DocxModel {
        body: paras
            .iter()
            .map(|t| {
                Block::Paragraph(Paragraph {
                    content: vec![Inline::Run(Run { props: None, content: vec![RunItem::Text((*t).into())] })],
                    ..Default::default()
                })
            })
            .collect(),
        ..Default::default()
    }
}

/// Apply editor edits with changes tracked; the cursor they give.
fn tracked(m: &mut DocxModel, edits: Vec<Edit>, cursor: Option<Pos>) -> Option<Pos> {
    let (edits, cursor) = edit::track_edits(m, &edits, WHO, WHEN, cursor.as_ref()).unwrap();
    apply_all(m, &edits).unwrap();
    cursor
}

/// Each paragraph's characters, deleted ones included.
fn texts(m: &DocxModel) -> Vec<String> {
    edit::paragraph_texts(m, &Story::Body).unwrap()
}

/// What the document reads once every change is accepted, and rejected.
fn outcomes(m: &DocxModel) -> (Vec<String>, Vec<String>) {
    let mut a = m.clone();
    apply_all(&mut a, &[Edit::Review { accept: true, ids: None }]).unwrap();
    let mut r = m.clone();
    apply_all(&mut r, &[Edit::Review { accept: false, ids: None }]).unwrap();
    assert!(edit::revision_marks(&a).unwrap().is_empty() && edit::revision_marks(&r).unwrap().is_empty(), "changes left after review");
    (texts(&a), texts(&r))
}

fn kinds(m: &DocxModel) -> Vec<String> {
    edit::revision_marks(m).unwrap().into_iter().map(|r| format!("{}@{}:{}", r.kind, r.at.para, r.at.offset)).collect()
}

#[test]
fn typing_and_deleting_are_recorded() {
    let mut m = doc(&["Hello world"]);
    let at = tracked(&mut m, vec![Edit::InsertText { at: Pos::body(0, 5), text: ",".into() }], Some(Pos::body(0, 6)));
    assert_eq!(at, Some(Pos::body(0, 6)));
    // Backspace over "world" (the text stays, marked deleted).
    tracked(&mut m, vec![Edit::Delete { from: Pos::body(0, 7), to: Pos::body(0, 12) }], None);
    assert_eq!(texts(&m), ["Hello, world"]);
    assert_eq!(kinds(&m), ["insert@0:5", "delete@0:7"]);
    let r = edit::revision_marks(&m).unwrap();
    assert_eq!((r[0].author.as_str(), r[0].date.as_str()), (WHO, WHEN));
    assert_eq!(outcomes(&m), (vec!["Hello, ".to_string()], vec!["Hello world".to_string()]));
    // It writes and reads back.
    let back = DocxModel::read(&m.write(None).unwrap()).unwrap();
    assert_eq!(kinds(&back), kinds(&m));
}

#[test]
fn deleting_ones_own_insertion_takes_it_out() {
    let mut m = doc(&["ab"]);
    tracked(&mut m, vec![Edit::InsertText { at: Pos::body(0, 1), text: "XYZ".into() }], None);
    tracked(&mut m, vec![Edit::Delete { from: Pos::body(0, 2), to: Pos::body(0, 3) }], None);
    assert_eq!(texts(&m), ["aXZb"]);
    assert_eq!(kinds(&m), ["insert@0:1"]);
}

#[test]
fn typing_over_a_selection_types_after_the_deleted_text() {
    let mut m = doc(&["Hello world"]);
    // The editor puts the cursor after the new text as if "world" went.
    let at = tracked(&mut m, vec![Edit::Replace { from: Pos::body(0, 6), to: Pos::body(0, 11), text: "earth".into() }], Some(Pos::body(0, 11)));
    assert_eq!(texts(&m), ["Hello worldearth"]);
    assert_eq!(at, Some(Pos::body(0, 16)));
    assert_eq!(kinds(&m), ["delete@0:6", "insert@0:11"]);
    assert_eq!(outcomes(&m), (vec!["Hello earth".to_string()], vec!["Hello world".to_string()]));
}

#[test]
fn positions_after_a_deletion_move_past_the_text_that_stays() {
    // A paste over "one\ntwo": delete the range, then type two lines at its
    // start, worked out as if the range had gone.
    let mut m = doc(&["one", "two", "end"]);
    let edits = vec![
        Edit::Delete { from: Pos::body(0, 0), to: Pos::body(1, 3) },
        Edit::InsertText { at: Pos::body(0, 0), text: "A".into() },
        Edit::SplitParagraph { at: Pos::body(0, 1) },
        Edit::InsertText { at: Pos::body(1, 0), text: "B".into() },
    ];
    let at = tracked(&mut m, edits, Some(Pos::body(1, 1)));
    let (accepted, rejected) = outcomes(&m);
    assert_eq!(accepted, ["A", "B", "end"]);
    assert_eq!(rejected, ["one", "two", "end"]);
    // The deleted text stays before what was typed, and the cursor is after "B".
    assert_eq!(texts(&m), ["one", "twoA", "B", "end"]);
    assert_eq!(at, Some(Pos::body(2, 1)));
}

#[test]
fn enter_records_an_inserted_paragraph_mark() {
    let mut m = doc(&["Hello world"]);
    let at = tracked(&mut m, vec![Edit::SplitParagraph { at: Pos::body(0, 5) }], Some(Pos::body(1, 0)));
    assert_eq!(at, Some(Pos::body(1, 0)));
    assert_eq!(texts(&m), ["Hello", " world"]);
    assert_eq!(kinds(&m), ["paragraph@0:5"]);
    assert_eq!(outcomes(&m), (vec!["Hello".to_string(), " world".to_string()], vec!["Hello world".to_string()]));
}

#[test]
fn accept_or_reject_one_change_at_the_caret() {
    let mut m = doc(&["Hello world"]);
    tracked(&mut m, vec![Edit::InsertText { at: Pos::body(0, 0), text: "Oh ".into() }], None);
    tracked(&mut m, vec![Edit::Delete { from: Pos::body(0, 9), to: Pos::body(0, 14) }], None);
    // The caret inside "world" picks the deletion only.
    let ids = edit::revisions_in(&m, &Pos::body(0, 11), &Pos::body(0, 11)).unwrap();
    assert_eq!(ids.len(), 1);
    apply_all(&mut m, &[Edit::Review { accept: false, ids: Some(ids) }]).unwrap();
    assert_eq!(kinds(&m), ["insert@0:0"]);
    // A selection over everything picks the rest.
    let ids = edit::revisions_in(&m, &Pos::body(0, 0), &Pos::body(0, 14)).unwrap();
    apply_all(&mut m, &[Edit::Review { accept: true, ids: Some(ids) }]).unwrap();
    assert!(kinds(&m).is_empty());
    assert_eq!(texts(&m), ["Oh Hello world"]);
}

#[test]
fn formatting_changes_accepted_keep_the_new_and_rejected_bring_back_the_old() {
    let mut rpr = Element::new("w:rPr");
    rpr.children.push(oxidocs_model::xml::Node::Element(Element::new("w:b")));
    let mut change = Element::new("w:rPrChange").with_attr("w:id", "7").with_attr("w:author", WHO).with_attr("w:date", WHEN);
    change.children.push(oxidocs_model::xml::Node::Element(Element::new("w:rPr")));
    rpr.children.push(oxidocs_model::xml::Node::Element(change));
    let props = Props::read("w:r", &rpr).unwrap();
    let m = DocxModel {
        body: vec![Block::Paragraph(Paragraph {
            content: vec![Inline::Run(Run { props: Some(props), content: vec![RunItem::Text("bold".into())] })],
            ..Default::default()
        })],
        ..Default::default()
    };
    assert_eq!(kinds(&m), ["format@0:0"]);
    let run_props = |m: &DocxModel| {
        let Block::Paragraph(p) = &m.body[0] else { panic!() };
        let Inline::Run(r) = &p.content[0] else { panic!() };
        r.props.as_ref().map(|p| p.children().map(|e| e.name.clone()).collect::<Vec<_>>())
    };
    let mut a = m.clone();
    apply_all(&mut a, &[Edit::Review { accept: true, ids: None }]).unwrap();
    assert_eq!(run_props(&a), Some(vec!["w:b".to_string()]));
    let mut r = m.clone();
    apply_all(&mut r, &[Edit::Review { accept: false, ids: None }]).unwrap();
    assert_eq!(run_props(&r), None);
}
