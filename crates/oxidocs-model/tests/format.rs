// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Home › Styles and Clear All Formatting: styles found by name whatever
//! their ids, built-in ones defined when a document lacks them, and the
//! caret paragraph's style and spacing as the editor shows them.

use oxidocs_model::docparts::{Style, Styles};
use oxidocs_model::edit::{self, apply_all, Edit, Pos};
use oxidocs_model::xml::{Element, Node};
use oxidocs_model::{Block, DocxModel, Inline, Paragraph, Props, Run, RunItem};

fn el(name: &str, attrs: &[(&str, &str)], children: Vec<Element>) -> Element {
    let mut e = Element::new(name);
    for (k, v) in attrs {
        e.set_attr(*k, *v);
    }
    e.children.extend(children.into_iter().map(Node::Element));
    e
}

fn style(id: &str, name: &str, default: bool, ppr: Option<Element>) -> Style {
    let mut attrs = vec![("w:type".to_string(), "paragraph".to_string()), ("w:styleId".to_string(), id.to_string())];
    if default {
        attrs.push(("w:default".into(), "1".into()));
    }
    Style {
        attrs,
        meta: vec![el("w:name", &[("w:val", name)], vec![])],
        paragraph: ppr.map(|p| Props::read("w:style", &p).unwrap()),
        ..Default::default()
    }
}

/// Two paragraphs, the document's Normal (id `normal_id`) and `more` styles.
fn doc(normal_id: &str, more: Vec<Style>) -> DocxModel {
    let para = |t: &str| {
        Block::Paragraph(Paragraph {
            content: vec![Inline::Run(Run { props: None, content: vec![RunItem::Text(t.into())] })],
            ..Default::default()
        })
    };
    let mut styles = vec![style(normal_id, "Normal", true, None)];
    styles.extend(more);
    DocxModel { body: vec![para("one"), para("two")], styles: Some(Styles { styles, ..Default::default() }), ..Default::default() }
}

fn p_style(m: &DocxModel, i: usize) -> Option<String> {
    let Block::Paragraph(p) = &m.body[i] else { panic!() };
    p.props.as_ref()?.get("w:pStyle")?.attr("w:val").map(str::to_string)
}

fn apply_style(m: &mut DocxModel, name: &str) -> Vec<Edit> {
    let edits = edit::style_edits(m, &Pos::body(0, 0), &Pos::body(0, 0), name).unwrap();
    apply_all(m, &edits).unwrap();
    edits
}

#[test]
fn a_built_in_style_the_document_lacks_is_defined_on_first_use() {
    let mut m = doc("Normal", vec![]);
    let edits = apply_style(&mut m, "heading 1");
    assert!(matches!(edits[0], Edit::DefineStyle { .. }));
    assert_eq!(p_style(&m, 0).as_deref(), Some("Heading1"));
    let h = m.styles.as_ref().unwrap().styles.iter().find(|s| s.attrs.iter().any(|(_, v)| v == "Heading1")).unwrap();
    assert!(h.meta.iter().any(|e| e.name == "w:basedOn" && e.attr("w:val") == Some("Normal")));
    // Used again, it is not defined again.
    let again = edit::style_edits(&m, &Pos::body(1, 0), &Pos::body(1, 0), "heading 1").unwrap();
    assert_eq!(again.len(), 1);
    // It writes and reads back.
    DocxModel::read(&m.write(None).unwrap()).unwrap();
}

#[test]
fn styles_are_found_by_name_whatever_their_ids() {
    // Word in Japanese: Normal is "a", Heading 1 is "1".
    let mut m = doc("a", vec![style("1", "heading 1", false, None)]);
    let edits = apply_style(&mut m, "Heading 1");
    assert_eq!(edits.len(), 1, "the document's own style is used");
    assert_eq!(p_style(&m, 0).as_deref(), Some("1"));
    // Normal takes the style off.
    apply_style(&mut m, "Normal");
    assert_eq!(p_style(&m, 0), None);
    assert!(edit::style_edits(&m, &Pos::body(0, 0), &Pos::body(0, 0), "no such style").is_err());
}

#[test]
fn the_gallery_shows_quick_styles_and_words_built_ins() {
    let mut quick = style("Body", "Body Text Custom", false, None);
    quick.meta.push(Element::new("w:qFormat"));
    quick.meta.push(el("w:uiPriority", &[("w:val", "20")], vec![]));
    let hidden = style("Hidden", "Not shown", false, None);
    let m = doc("a", vec![quick, hidden]);
    let list = edit::paragraph_styles(&m);
    let names: Vec<&str> = list.iter().map(|s| s.name.as_str()).collect();
    assert_eq!(names, ["Normal", "heading 1", "heading 2", "heading 3", "Title", "Body Text Custom"]);
    let h1 = &list[1];
    assert_eq!((h1.id.as_deref(), h1.size, h1.color.as_deref()), (None, 16.0, Some("2F5496")));
    assert_eq!(list[4].size, 28.0);
    assert_eq!(list[0].id.as_deref(), Some("a"));
}

#[test]
fn clear_all_formatting_keeps_sections_and_tracked_changes() {
    let ppr = el(
        "w:pPr",
        &[],
        vec![
            el("w:pStyle", &[("w:val", "Heading1")], vec![]),
            el("w:numPr", &[], vec![el("w:ilvl", &[("w:val", "0")], vec![]), el("w:numId", &[("w:val", "3")], vec![])]),
            el("w:jc", &[("w:val", "center")], vec![]),
            el("w:sectPr", &[], vec![]),
        ],
    );
    let rpr = el("w:rPr", &[], vec![el("w:b", &[], vec![]), el("w:sz", &[("w:val", "40")], vec![])]);
    let mut m = DocxModel {
        body: vec![Block::Paragraph(Paragraph {
            props: Some(Props::read("w:p", &ppr).unwrap()),
            content: vec![Inline::Run(Run { props: Some(Props::read("w:r", &rpr).unwrap()), content: vec![RunItem::Text("bold".into())] })],
            ..Default::default()
        })],
        ..Default::default()
    };
    let edits = edit::clear_formatting_edits(&m, &Pos::body(0, 0), &Pos::body(0, 4)).unwrap();
    apply_all(&mut m, &edits).unwrap();
    let Block::Paragraph(p) = &m.body[0] else { panic!() };
    let names: Vec<&str> = p.props.as_ref().unwrap().children().map(|e| e.name.as_str()).collect();
    assert_eq!(names, ["w:sectPr"]);
    let Inline::Run(r) = &p.content[0] else { panic!() };
    assert!(r.props.as_ref().is_none_or(|p| p.is_empty()));
}

#[test]
fn the_caret_paragraph_shows_its_style_and_spacing() {
    let spacing = el("w:pPr", &[], vec![el("w:spacing", &[("w:before", "240"), ("w:after", "120")], vec![])]);
    let mut m = doc("Normal", vec![style("H", "heading 1", false, Some(spacing))]);
    apply_style(&mut m, "heading 1");
    let f = edit::paragraph_format(&m, &Pos::body(0, 0)).unwrap();
    assert_eq!((f.style.as_deref(), f.before, f.after), (Some("heading 1"), 240, 120));
    // The paragraph's own spacing wins, attribute by attribute.
    let patch = edit::Patch { merge: vec![el("w:spacing", &[("w:after", "0")], vec![])], ..Default::default() };
    apply_all(&mut m, &[Edit::FormatParagraphs { from: Pos::body(0, 0), to: Pos::body(0, 0), patch }]).unwrap();
    let f = edit::paragraph_format(&m, &Pos::body(0, 0)).unwrap();
    assert_eq!((f.before, f.after), (240, 0));
    assert_eq!(edit::paragraph_format(&m, &Pos::body(1, 0)).unwrap().style.as_deref(), Some("Normal"));
}

#[test]
fn superscript_shows_when_all_of_the_text_has_it() {
    let mut m = doc("Normal", vec![]);
    let sup = edit::Patch { set: vec![el("w:vertAlign", &[("w:val", "superscript")], vec![])], ..Default::default() };
    apply_all(&mut m, &[Edit::FormatText { from: Pos::body(0, 1), to: Pos::body(0, 3), patch: sup }]).unwrap();
    let va = |a: usize, b: usize| edit::vert_align_in(&m, &Pos::body(0, a), &Pos::body(0, b)).unwrap();
    assert_eq!(va(1, 3).as_deref(), Some("superscript"));
    assert_eq!(va(0, 3), None, "mixed");
    assert_eq!(va(2, 2).as_deref(), Some("superscript"), "the caret takes the character before it");
    assert_eq!(va(0, 0).as_deref(), Some("baseline"));
}

#[test]
fn spacing_in_points_replaces_spacing_in_lines() {
    let ppr = el("w:pPr", &[], vec![el("w:spacing", &[("w:beforeLines", "50"), ("w:before", "180"), ("w:line", "360"), ("w:lineRule", "auto")], vec![])]);
    let mut m = DocxModel {
        body: vec![Block::Paragraph(Paragraph { props: Some(Props::read("w:p", &ppr).unwrap()), ..Default::default() })],
        ..Default::default()
    };
    let edits = edit::spacing_edits(&m, &Pos::body(0, 0), &Pos::body(0, 0), Some(240), None).unwrap();
    apply_all(&mut m, &edits).unwrap();
    let Block::Paragraph(p) = &m.body[0] else { panic!() };
    let sp = p.props.as_ref().unwrap().get("w:spacing").unwrap();
    assert_eq!(sp.attr("w:beforeLines"), None);
    assert_eq!(sp.attr("w:before"), Some("240"));
    assert_eq!(sp.attr("w:line"), Some("360"), "line spacing stays");
}

#[test]
fn normal_leads_the_gallery_even_when_not_marked_default() {
    let mut m = doc("Normal", vec![]);
    m.styles.as_mut().unwrap().styles[0].attrs.retain(|(k, _)| k != "w:default");
    assert_eq!(edit::paragraph_styles(&m)[0].name, "Normal");
}
