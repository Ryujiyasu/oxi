// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Home › Styles and Clear All Formatting, and what the editor shows of the
//! caret's paragraph.
//!
//! Styles are found by name, as Word's gallery finds them: a document
//! names its styles in English (w:name "heading 1") whatever ids it gives
//! them (Word in Japanese writes w:styleId "1"). A built-in style the
//! document lacks is defined when it is first used, as Word adds it.

use serde::Serialize;

use super::{attr, default_style, err, paragraphs, val, Edit, EditError, Patch, Pos};
use crate::docparts::Style;
use crate::package::DocxModel;
use crate::props::Props;
use crate::schema;
use crate::xml::Element;

fn style_name(s: &Style) -> Option<&str> {
    s.meta.iter().find(|m| m.name == "w:name").and_then(|m| m.attr("w:val"))
}

fn meta<'a>(s: &'a Style, name: &str) -> Option<&'a Element> {
    s.meta.iter().find(|m| m.name == name)
}

fn is_on(e: Option<&Element>) -> bool {
    e.is_some_and(|e| !matches!(e.attr("w:val"), Some("0" | "false" | "off")))
}

fn paragraph_style_list(model: &DocxModel) -> Vec<&Style> {
    model
        .styles
        .as_ref()
        .map(|s| s.styles.iter().filter(|s| attr(&s.attrs, "w:type") == Some("paragraph")).collect())
        .unwrap_or_default()
}

/// The paragraph style named `name` (its w:name, any case) or with that id.
fn find_style<'a>(model: &'a DocxModel, name: &str) -> Option<&'a Style> {
    let list = paragraph_style_list(model);
    list.iter()
        .find(|s| style_name(s).is_some_and(|n| n.eq_ignore_ascii_case(name)))
        .or_else(|| list.iter().find(|s| attr(&s.attrs, "w:styleId") == Some(name)))
        .copied()
}

/// The paragraph styles Word's gallery offers when a document lacks them,
/// by name and the id Word gives them in English.
const BUILT_IN: &[(&str, &str)] = &[("Normal", "Normal"), ("heading 1", "Heading1"), ("heading 2", "Heading2"), ("heading 3", "Heading3"), ("Title", "Title")];

/// Word's own definition of a built-in paragraph style (Word 2016 and
/// later, Office theme colours written out, so it needs no theme).
fn built_in(name: &str, id: &str, normal: Option<&str>) -> Option<Style> {
    let lower = name.to_ascii_lowercase();
    let mut p = Props::new("w:pPr");
    let mut r = Props::new("w:rPr");
    let (before, after, size, color, outline): (Option<&str>, &str, &str, Option<&str>, Option<&str>) = match lower.as_str() {
        "heading 1" => (Some("240"), "0", "32", Some("2F5496"), Some("0")),
        "heading 2" => (Some("40"), "0", "26", Some("2F5496"), Some("1")),
        "heading 3" => (Some("40"), "0", "24", Some("1F3763"), Some("2")),
        "title" => (None, "0", "56", None, None),
        _ => return None,
    };
    if outline.is_some() {
        p.set(Element::new("w:keepNext")).ok()?;
        p.set(Element::new("w:keepLines")).ok()?;
    }
    let mut spacing = Element::new("w:spacing");
    if let Some(b) = before {
        spacing.set_attr("w:before", b);
    }
    spacing.set_attr("w:after", after);
    if lower == "title" {
        spacing.set_attr("w:line", "240");
        spacing.set_attr("w:lineRule", "auto");
        p.set(Element::new("w:contextualSpacing")).ok()?;
        r.set(val("w:spacing", "-10")).ok()?;
        r.set(val("w:kern", "28")).ok()?;
    }
    p.set(spacing).ok()?;
    if let Some(o) = outline {
        p.set(val("w:outlineLvl", o)).ok()?;
    }
    if let Some(c) = color {
        r.set(val("w:color", c)).ok()?;
    }
    r.set(val("w:sz", size)).ok()?;
    r.set(val("w:szCs", size)).ok()?;
    let mut m = vec![val("w:name", name)];
    if let Some(n) = normal {
        m.push(val("w:basedOn", n));
        m.push(val("w:next", n));
    }
    m.push(val("w:uiPriority", if lower == "title" { "10" } else { "9" }));
    m.push(Element::new("w:qFormat"));
    Some(Style {
        attrs: vec![("w:type".into(), "paragraph".into()), ("w:styleId".into(), id.into())],
        meta: m,
        paragraph: Some(p),
        run: Some(r),
        ..Default::default()
    })
}

/// The edits Word's style gallery makes to give the paragraphs from `from`
/// to `to` the paragraph style named `name` (w:name or id): the document's
/// own style of that name, or Word's built-in one, defined first. The
/// default paragraph style (Normal) is given by taking any style off.
pub fn style_edits(model: &DocxModel, from: &Pos, to: &Pos, name: &str) -> Result<Vec<Edit>, EditError> {
    let mut edits = Vec::new();
    let id = match find_style(model, name) {
        Some(s) => attr(&s.attrs, "w:styleId").unwrap_or(name).to_string(),
        None if name.eq_ignore_ascii_case("normal") => String::new(),
        None => {
            let base = BUILT_IN
                .iter()
                .find(|(n, _)| n.eq_ignore_ascii_case(name))
                .map(|(_, id)| *id)
                .ok_or_else(|| EditError(format!("no paragraph style {name:?}")))?;
            let taken = |id: &str| model.styles.as_ref().is_some_and(|s| s.styles.iter().any(|x| attr(&x.attrs, "w:styleId") == Some(id)));
            let mut id = base.to_string();
            let mut n = 1;
            while taken(&id) {
                n += 1;
                id = format!("{base}{n}");
            }
            let normal = default_style(model, "paragraph");
            let style = built_in(name, &id, normal.as_deref()).ok_or_else(|| EditError(format!("no paragraph style {name:?}")))?;
            edits.push(Edit::DefineStyle { with_effects: false, style: Box::new(style) });
            id
        }
    };
    let default = default_style(model, "paragraph");
    let patch = if id.is_empty() || default.as_deref() == Some(id.as_str()) {
        Patch { remove: vec!["w:pStyle".into()], ..Default::default() }
    } else {
        Patch { set: vec![val("w:pStyle", &id)], ..Default::default() }
    };
    edits.push(Edit::FormatParagraphs { from: from.clone(), to: to.clone(), patch });
    Ok(edits)
}

/// The edits Word's Clear All Formatting makes: the paragraphs from `from`
/// to `to` lose their style, list and other paragraph formatting (they
/// become the default paragraph style), and the text between, the
/// paragraph mark too when the range takes it in, its character formatting.
/// Sections and the record of tracked changes stay.
pub fn clear_formatting_edits(model: &DocxModel, from: &Pos, to: &Pos) -> Result<Vec<Edit>, EditError> {
    if to.para >= paragraphs(model, &from.story)?.len() {
        return err(format!("no paragraph {}", to.para));
    }
    let keep_p = ["w:sectPr", "w:rPr", "w:pPrChange"];
    let keep_r = ["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"];
    let remove = |all: &[&str], keep: &[&str]| all.iter().filter(|n| !keep.contains(n)).map(|n| n.to_string()).collect::<Vec<_>>();
    let mut edits = vec![Edit::FormatParagraphs {
        from: from.clone(),
        to: to.clone(),
        patch: Patch { remove: remove(schema::PPR, &keep_p), ..Default::default() },
    }];
    if from != to {
        edits.push(Edit::FormatText { from: from.clone(), to: to.clone(), patch: Patch { remove: remove(schema::RPR, &keep_r), ..Default::default() } });
    }
    Ok(edits)
}

/// A paragraph style as the gallery shows it.
#[derive(Debug, Clone, PartialEq, Serialize)]
pub struct StyleInfo {
    /// Its w:name ("heading 1"), which [`style_edits`] takes.
    pub name: String,
    /// Its id, or none for a built-in style the document lacks yet.
    pub id: Option<String>,
    /// How it looks, for the gallery's sample: size in points, bold,
    /// italic, colour (RRGGBB).
    pub size: f64,
    pub bold: bool,
    pub italic: bool,
    pub color: Option<String>,
}

/// A paragraph style's chain of property bags, its own first, then the
/// styles it is based on, then the document defaults.
fn chain<'a>(model: &'a DocxModel, id: Option<&str>, run: bool) -> Vec<&'a Props> {
    let list = paragraph_style_list(model);
    let mut out = Vec::new();
    let mut id = id.map(str::to_string);
    for _ in 0..32 {
        let Some(s) = id.as_deref().and_then(|i| list.iter().find(|s| attr(&s.attrs, "w:styleId") == Some(i))) else { break };
        out.extend(if run { s.run.as_ref() } else { s.paragraph.as_ref() });
        id = meta(s, "w:basedOn").and_then(|m| m.attr("w:val")).map(str::to_string);
    }
    if let Some(st) = model.styles.as_ref() {
        out.extend(if run { st.default_run.as_ref() } else { st.default_paragraph.as_ref() });
    }
    out
}

fn look(model: &DocxModel, name: &str, id: Option<&str>, fallback: Option<&Style>) -> StyleInfo {
    let mut bags = chain(model, id, true);
    if let Some(r) = fallback.and_then(|s| s.run.as_ref()) {
        bags.insert(0, r);
    }
    let first = |n: &str| bags.iter().find_map(|b| b.get(n));
    StyleInfo {
        name: name.to_string(),
        id: id.map(str::to_string),
        size: first("w:sz").and_then(|e| e.attr("w:val")).and_then(|v| v.parse::<f64>().ok()).map_or(11.0, |hp| hp / 2.0),
        bold: is_on(first("w:b")),
        italic: is_on(first("w:i")),
        color: first("w:color").and_then(|e| e.attr("w:val")).filter(|c| *c != "auto").map(str::to_string),
    }
}

/// The paragraph styles Word's gallery shows: the document's quick styles
/// (w:qFormat, not hidden) in its priority order, Normal first, with
/// Word's Normal, Heading 1 to 3 and Title added when the document lacks
/// them.
pub fn paragraph_styles(model: &DocxModel) -> Vec<StyleInfo> {
    let normal = default_style(model, "paragraph");
    let mut shown: Vec<(i64, StyleInfo)> = Vec::new();
    for s in paragraph_style_list(model) {
        let Some(name) = style_name(s) else { continue };
        let id = attr(&s.attrs, "w:styleId");
        let is_normal = (id.is_some() && id == normal.as_deref()) || name.eq_ignore_ascii_case("normal");
        let built = BUILT_IN.iter().any(|(n, _)| n.eq_ignore_ascii_case(name));
        if !(is_normal || built || meta(s, "w:qFormat").is_some()) || is_on(meta(s, "w:hidden")) {
            continue;
        }
        let prio = if is_normal { -1 } else { meta(s, "w:uiPriority").and_then(|m| m.attr("w:val")).and_then(|v| v.parse().ok()).unwrap_or(99) };
        shown.push((prio, look(model, name, id, None)));
    }
    for (name, id) in BUILT_IN {
        if find_style(model, name).is_none() {
            let def = built_in(name, id, normal.as_deref());
            let prio = match *name { "Normal" => -1, "Title" => 10, _ => 9 };
            shown.push((prio, look(model, name, None, def.as_ref())));
        }
    }
    shown.sort_by_key(|(p, _)| *p);
    shown.into_iter().map(|(_, s)| s).collect()
}

/// What the editor shows of a paragraph: its style's name and its space
/// before and after in twips, as its formatting, its style's and the
/// document defaults give them.
#[derive(Debug, Clone, PartialEq, Serialize)]
pub struct ParagraphFormat {
    pub style: Option<String>,
    pub before: i64,
    pub after: i64,
}

pub fn paragraph_format(model: &DocxModel, at: &Pos) -> Result<ParagraphFormat, EditError> {
    let paras = paragraphs(model, &at.story)?;
    let p = paras.get(at.para).ok_or_else(|| EditError(format!("no paragraph {}", at.para)))?;
    let own = p.props.as_ref();
    let id = own.and_then(|pp| pp.get("w:pStyle")).and_then(|e| e.attr("w:val")).map(str::to_string).or_else(|| default_style(model, "paragraph"));
    let mut bags: Vec<&Props> = own.into_iter().collect();
    bags.extend(chain(model, id.as_deref(), false));
    let spacing = |a: &str| bags.iter().find_map(|b| b.get("w:spacing").and_then(|e| e.attr(a))).and_then(|v| v.parse().ok()).unwrap_or(0);
    let style = id
        .as_deref()
        .and_then(|i| paragraph_style_list(model).into_iter().find(|s| attr(&s.attrs, "w:styleId") == Some(i)))
        .and_then(style_name)
        .map(str::to_string)
        .or(Some("Normal".into()));
    Ok(ParagraphFormat { style, before: spacing("w:before"), after: spacing("w:after") })
}

/// The w:vertAlign the text from `from` to `to` shares ("superscript",
/// "subscript"; "baseline" for none), or None when it is mixed. At a caret,
/// the character before it (the first one at a paragraph's start), whose
/// formatting typed text takes. Word's Superscript and Subscript buttons
/// show on when all of the text has theirs, and then turn it off.
pub fn vert_align_in(model: &DocxModel, from: &Pos, to: &Pos) -> Result<Option<String>, EditError> {
    use crate::content::Inline;
    fn walk(v: &[Inline], pos: &mut usize, lo: usize, hi: usize, out: &mut Vec<String>) {
        for i in v {
            let start = *pos;
            let len = super::inline_len(i);
            if let Inline::Run(r) = i {
                if len > 0 && start < hi && start + len > lo {
                    let va = r.props.as_ref().and_then(|p| p.get("w:vertAlign")).and_then(|e| e.attr("w:val")).unwrap_or("baseline");
                    out.push(va.to_string());
                }
            } else if let Some(c) = super::children(i) {
                let mut p = start + super::count(&super::prefix(i));
                walk(c, &mut p, lo, hi, out);
            }
            *pos = start + len;
        }
    }
    let (from, to) = if (to.para, to.offset) < (from.para, from.offset) { (to, from) } else { (from, to) };
    let (lf, lt) = (super::localize(model, from)?, super::localize(model, to)?);
    let paras = paragraphs(model, &from.story)?;
    let mut seen = Vec::new();
    for (k, p) in paras.iter().enumerate().take(to.para + 1).skip(from.para) {
        let (mut lo, mut hi) = (if k == from.para { lf.offset } else { 0 }, if k == to.para { lt.offset } else { usize::MAX });
        if from == to {
            (lo, hi) = if lo > 0 { (lo - 1, lo) } else { (0, 1) };
        }
        walk(&p.content, &mut 0, lo, hi, &mut seen);
    }
    seen.dedup();
    Ok(match seen.as_slice() {
        [one] => Some(one.clone()),
        [] => Some("baseline".into()),
        _ => None,
    })
}

/// The edits for setting the space before and/or after the paragraphs from
/// `from` to `to`, in twips, as Word's Spacing boxes do: the value is set
/// in points (w:before, w:after), and any spacing in lines or automatic
/// spacing for that side, which would win over it, goes.
pub fn spacing_edits(model: &DocxModel, from: &Pos, to: &Pos, before: Option<i64>, after: Option<i64>) -> Result<Vec<Edit>, EditError> {
    let (from, to) = if to.para < from.para { (to, from) } else { (from, to) };
    let paras = paragraphs(model, &from.story)?;
    if to.para >= paras.len() {
        return err(format!("no paragraph {}", to.para));
    }
    let mut edits = Vec::new();
    for (k, p) in paras.iter().enumerate().take(to.para + 1).skip(from.para) {
        let mut sp = p.props.as_ref().and_then(|pp| pp.get("w:spacing")).cloned().unwrap_or_else(|| Element::new("w:spacing"));
        for (side, v) in [("before", before), ("after", after)] {
            let Some(v) = v else { continue };
            sp.remove_attr(&format!("w:{side}Lines"));
            sp.remove_attr(&format!("w:{side}Autospacing"));
            sp.set_attr(format!("w:{side}"), v.max(0).to_string());
        }
        let at = Pos { story: from.story.clone(), para: k, offset: 0 };
        edits.push(Edit::FormatParagraphs { from: at.clone(), to: at, patch: Patch { set: vec![sp], ..Default::default() } });
    }
    Ok(edits)
}
