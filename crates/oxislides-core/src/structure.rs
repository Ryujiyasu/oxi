// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Structural edits on a .pptx package: whole slides (new, duplicate,
//! paste from a deck, delete, move) and whole shapes (insert a text box or a
//! picture, delete, fill colour).
//!
//! Every function takes the package bytes and returns new package bytes, the
//! same contract as `PptxEditor::save`, so an editor can apply pending text
//! edits first and then a structural edit, and re-read the result.
//!
//! Shape indices count `p:sp` and `p:pic` elements inside `p:spTree` in
//! document order -- the same count `PptxEditor` uses for its text, format and
//! geometry edits, so an index a page got from one stays valid for the other.

use std::io::{Cursor, Read, Write};

use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

use crate::parser::PptxError;

const REL_SLIDE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
const CT_SLIDE: &str = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";

/// One part of the package: either still the source archive's entry `orig`
/// (copied through compressed, never re-encoded) or new bytes.
struct Part {
    name: String,
    orig: Option<usize>,
    data: Option<Vec<u8>>,
}

/// The package as an ordered list of parts. Untouched parts -- pictures,
/// media, fonts, most of the XML -- are copied raw on write, so a structural
/// edit costs the parts it changes, not the size of the deck.
struct Package {
    src: Vec<u8>,
    parts: Vec<Part>,
}

fn zerr(e: impl std::fmt::Display) -> PptxError {
    PptxError::InvalidData(e.to_string())
}

impl Package {
    fn read(data: &[u8]) -> Result<Self, PptxError> {
        let zip = ZipArchive::new(Cursor::new(data)).map_err(zerr)?;
        let parts = (0..zip.len())
            .filter_map(|i| zip.name_for_index(i).map(|n| Part { name: n.to_string(), orig: Some(i), data: None }))
            .collect();
        Ok(Package { src: data.to_vec(), parts })
    }

    fn write(&self) -> Result<Vec<u8>, PptxError> {
        let mut zip = ZipArchive::new(Cursor::new(self.src.as_slice())).map_err(zerr)?;
        let mut out = Vec::new();
        {
            let mut w = ZipWriter::new(Cursor::new(&mut out));
            for p in &self.parts {
                match (&p.data, p.orig) {
                    (Some(data), orig) => {
                        let stored = orig
                            .and_then(|i| zip.by_index_raw(i).ok().map(|f| f.compression() == CompressionMethod::Stored))
                            .unwrap_or(false);
                        let comp = if stored { CompressionMethod::Stored } else { CompressionMethod::Deflated };
                        w.start_file(p.name.as_str(), SimpleFileOptions::default().compression_method(comp)).map_err(zerr)?;
                        w.write_all(data).map_err(zerr)?;
                    }
                    (None, Some(i)) => {
                        let f = zip.by_index_raw(i).map_err(zerr)?;
                        w.raw_copy_file(f).map_err(zerr)?;
                    }
                    (None, None) => {}
                }
            }
            w.finish().map_err(zerr)?;
        }
        Ok(out)
    }

    fn get(&self, name: &str) -> Option<Vec<u8>> {
        let p = self.parts.iter().find(|p| p.name == name)?;
        if let Some(d) = &p.data {
            return Some(d.clone());
        }
        let mut zip = ZipArchive::new(Cursor::new(self.src.as_slice())).ok()?;
        let mut f = zip.by_index(p.orig?).ok()?;
        let mut buf = Vec::new();
        f.read_to_end(&mut buf).ok()?;
        Some(buf)
    }

    fn text(&self, name: &str) -> Result<String, PptxError> {
        let b = self.get(name).ok_or_else(|| PptxError::InvalidData(format!("missing part {name}")))?;
        Ok(String::from_utf8_lossy(&b).into_owned())
    }

    fn set(&mut self, name: &str, data: Vec<u8>) {
        if let Some(p) = self.parts.iter_mut().find(|p| p.name == name) {
            p.data = Some(data);
        } else {
            self.parts.push(Part { name: name.to_string(), orig: None, data: Some(data) });
        }
    }

    fn remove(&mut self, name: &str) {
        self.parts.retain(|p| p.name != name);
    }

    fn has(&self, name: &str) -> bool {
        self.parts.iter().any(|p| p.name == name)
    }
}

/// One `Relationship` element of a .rels part.
#[derive(Clone, Debug)]
struct Rel {
    id: String,
    rtype: String,
    target: String,
    /// The whole element text, so unknown attributes (TargetMode) survive.
    raw: String,
}

fn attr(tag: &str, name: &str) -> Option<String> {
    let pat = format!(" {name}=\"");
    let i = tag.find(&pat)? + pat.len();
    let j = tag[i..].find('"')? + i;
    Some(tag[i..j].to_string())
}

fn parse_rels(xml: &str) -> Vec<Rel> {
    let mut out = Vec::new();
    let mut rest = xml;
    while let Some(i) = rest.find("<Relationship ") {
        let tail = &rest[i..];
        let end = tail.find("/>").map(|e| e + 2).or_else(|| tail.find("</Relationship>").map(|e| e + 15));
        let Some(end) = end else { break };
        let raw = &tail[..end];
        out.push(Rel {
            id: attr(raw, "Id").unwrap_or_default(),
            rtype: attr(raw, "Type").unwrap_or_default(),
            target: attr(raw, "Target").unwrap_or_default(),
            raw: raw.to_string(),
        });
        rest = &tail[end..];
    }
    out
}

fn write_rels(original: &str, rels: &[Rel]) -> String {
    let head_end = original.find("<Relationships").and_then(|i| original[i..].find('>').map(|j| i + j + 1));
    let head = match head_end {
        Some(h) => original[..h].to_string(),
        None => "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">".to_string(),
    };
    let mut s = head;
    for r in rels {
        s.push_str(&r.raw);
    }
    s.push_str("</Relationships>");
    s
}

/// The .rels part that belongs to a part ("ppt/slides/slide3.xml" ->
/// "ppt/slides/_rels/slide3.xml.rels").
fn rels_of(part: &str) -> String {
    match part.rfind('/') {
        Some(i) => format!("{}/_rels/{}.rels", &part[..i], &part[i + 1..]),
        None => format!("_rels/{part}.rels"),
    }
}

/// Resolve a relationship target against the directory of its source part.
fn resolve(source_part: &str, target: &str) -> String {
    if let Some(t) = target.strip_prefix('/') {
        return t.to_string();
    }
    let mut dir: Vec<&str> = match source_part.rfind('/') {
        Some(i) => source_part[..i].split('/').collect(),
        None => Vec::new(),
    };
    for seg in target.split('/') {
        match seg {
            ".." => {
                dir.pop();
            }
            "." | "" => {}
            s => dir.push(s),
        }
    }
    dir.join("/")
}

/// A target for `to_part` written relative to the directory of `from_part`.
fn relative(from_part: &str, to_part: &str) -> String {
    let from_dir: Vec<&str> = match from_part.rfind('/') {
        Some(i) => from_part[..i].split('/').collect(),
        None => Vec::new(),
    };
    let to: Vec<&str> = to_part.split('/').collect();
    let mut common = 0;
    while common < from_dir.len() && common + 1 < to.len() && from_dir[common] == to[common] {
        common += 1;
    }
    let mut out: Vec<String> = Vec::new();
    for _ in common..from_dir.len() {
        out.push("..".to_string());
    }
    for seg in &to[common..] {
        out.push((*seg).to_string());
    }
    out.join("/")
}

fn next_rid(rels: &[Rel]) -> String {
    let max = rels
        .iter()
        .filter_map(|r| r.id.strip_prefix("rId").and_then(|n| n.parse::<u32>().ok()))
        .max()
        .unwrap_or(0);
    format!("rId{}", max + 1)
}

/// A fresh part name "dir/stemN.ext" not yet in the package.
fn fresh_name(pkg: &Package, dir: &str, stem: &str, ext: &str) -> String {
    let mut n = 1;
    loop {
        let name = format!("{dir}/{stem}{n}.{ext}");
        if !pkg.has(&name) {
            return name;
        }
        n += 1;
    }
}

fn add_override(ct: &str, part: &str, content_type: &str) -> String {
    let entry = format!("<Override PartName=\"/{part}\" ContentType=\"{content_type}\"/>");
    match ct.rfind("</Types>") {
        Some(i) => format!("{}{}{}", &ct[..i], entry, &ct[i..]),
        None => ct.to_string(),
    }
}

fn remove_override(ct: &str, part: &str) -> String {
    let key = format!("PartName=\"/{part}\"");
    let Some(i) = ct.find(&key) else { return ct.to_string() };
    let start = ct[..i].rfind("<Override").unwrap_or(i);
    let end = ct[i..].find("/>").map(|e| i + e + 2).unwrap_or(i);
    format!("{}{}", &ct[..start], &ct[end..])
}

/// The `p:sldId` entries of presentation.xml as (full element text, r:id), in order,
/// with the byte span of the whole `p:sldIdLst` content.
type SlideIdList = (usize, usize, Vec<(String, String)>);

fn slide_ids(pres: &str) -> Option<SlideIdList> {
    let lst = pres.find("<p:sldIdLst")?;
    let open_end = lst + pres[lst..].find('>')? + 1;
    let close = open_end + pres[open_end..].find("</p:sldIdLst>")?;
    let mut items = Vec::new();
    let mut rest = &pres[open_end..close];
    while let Some(i) = rest.find("<p:sldId ") {
        let tail = &rest[i..];
        let end = tail.find("/>").map(|e| e + 2)?;
        let raw = tail[..end].to_string();
        let rid = attr(&raw, "r:id").unwrap_or_default();
        items.push((raw, rid));
        rest = &tail[end..];
    }
    Some((open_end, close, items))
}

/// The slide part names in presentation order.
pub fn slide_parts(data: &[u8]) -> Result<Vec<String>, PptxError> {
    let pkg = Package::read(data)?;
    slide_parts_of(&pkg)
}

fn slide_parts_of(pkg: &Package) -> Result<Vec<String>, PptxError> {
    let pres = pkg.text("ppt/presentation.xml")?;
    let rels = parse_rels(&pkg.text("ppt/_rels/presentation.xml.rels")?);
    let (_, _, items) = slide_ids(&pres).ok_or_else(|| PptxError::InvalidData("no sldIdLst".into()))?;
    Ok(items
        .iter()
        .filter_map(|(_, rid)| rels.iter().find(|r| &r.id == rid))
        .map(|r| resolve("ppt/presentation.xml", &r.target))
        .collect())
}

fn bad(msg: &str) -> PptxError {
    PptxError::InvalidData(msg.to_string())
}

/// Remove slide `index` (0-based). Its part, its relationships and its content
/// type entry go; parts only it pointed to (notes, charts) are left orphaned,
/// which PowerPoint ignores.
pub fn delete_slide(data: &[u8], index: usize) -> Result<Vec<u8>, PptxError> {
    let mut pkg = Package::read(data)?;
    let pres = pkg.text("ppt/presentation.xml")?;
    let (open, close, mut items) = slide_ids(&pres).ok_or_else(|| bad("no sldIdLst"))?;
    if index >= items.len() {
        return Err(bad("slide index out of range"));
    }
    if items.len() == 1 {
        return Err(bad("cannot delete the only slide"));
    }
    let (_, rid) = items.remove(index);
    let new_pres = format!("{}{}{}", &pres[..open], items.iter().map(|i| i.0.as_str()).collect::<String>(), &pres[close..]);
    pkg.set("ppt/presentation.xml", new_pres.into_bytes());

    let rels_xml = pkg.text("ppt/_rels/presentation.xml.rels")?;
    let mut rels = parse_rels(&rels_xml);
    let target = rels.iter().find(|r| r.id == rid).map(|r| resolve("ppt/presentation.xml", &r.target));
    rels.retain(|r| r.id != rid);
    pkg.set("ppt/_rels/presentation.xml.rels", write_rels(&rels_xml, &rels).into_bytes());

    if let Some(part) = target {
        pkg.remove(&part);
        pkg.remove(&rels_of(&part));
        let ct = pkg.text("[Content_Types].xml")?;
        pkg.set("[Content_Types].xml", remove_override(&ct, &part).into_bytes());
    }
    pkg.write()
}

/// Move slide `from` to position `to` (both 0-based, `to` counted after removal).
pub fn move_slide(data: &[u8], from: usize, to: usize) -> Result<Vec<u8>, PptxError> {
    let mut pkg = Package::read(data)?;
    let pres = pkg.text("ppt/presentation.xml")?;
    let (open, close, mut items) = slide_ids(&pres).ok_or_else(|| bad("no sldIdLst"))?;
    if from >= items.len() || to >= items.len() {
        return Err(bad("slide index out of range"));
    }
    let it = items.remove(from);
    items.insert(to, it);
    let new_pres = format!("{}{}{}", &pres[..open], items.iter().map(|i| i.0.as_str()).collect::<String>(), &pres[close..]);
    pkg.set("ppt/presentation.xml", new_pres.into_bytes());
    pkg.write()
}

/// The content type an Override gives `part`, if any.
fn override_type(ct: &str, part: &str) -> Option<String> {
    let key = format!("PartName=\"/{part}\"");
    let i = ct.find(&key)?;
    let start = ct[..i].rfind("<Override")?;
    let end = ct[i..].find("/>")? + i + 2;
    attr(&ct[start..end], "ContentType")
}

/// Relationship types whose target belongs to its source alone, so a copied
/// source needs its own copy: a chart and what hangs off it (embedded
/// workbook, style, colours, user shapes), SmartArt's data and drawing parts,
/// embedded OLE packages, and a notes page. Everything else (layout, pictures,
/// media, tags, hyperlinks) may be shared and is.
fn owned_rel(rtype: &str) -> bool {
    const OWNED: [&str; 11] = [
        "/chart", "/package", "/oleObject", "/chartUserShapes", "/diagramData", "/diagramDrawing",
        "/diagramLayout", "/diagramQuickStyle", "/diagramColors", "/notesSlide", "/chartStyle",
    ];
    OWNED.iter().any(|t| rtype.ends_with(t)) || rtype.ends_with("/chartColorStyle")
}

/// "ppt/charts/chart3.xml" -> ("ppt/charts", "chart", "xml").
fn split_part(part: &str) -> (String, String, String) {
    let (dir, file) = match part.rfind('/') {
        Some(i) => (&part[..i], &part[i + 1..]),
        None => ("", part),
    };
    let (base, ext) = match file.rfind('.') {
        Some(i) => (&file[..i], &file[i + 1..]),
        None => (file, ""),
    };
    let stem = base.trim_end_matches(|c: char| c.is_ascii_digit());
    (dir.to_string(), stem.to_string(), ext.to_string())
}

/// Copy `part` (and, recursively, the parts it owns) under fresh names; return
/// the copy's name. A relationship of type `.../slide` inside the copy (a notes
/// page pointing back at its slide) is re-aimed from `old_slide` to `new_slide`.
fn clone_part(pkg: &mut Package, ct: &mut String, part: &str, old_slide: &str, new_slide: &str) -> Option<String> {
    let data = pkg.get(part)?;
    let (dir, stem, ext) = split_part(part);
    let copy = fresh_name(pkg, &dir, &stem, &ext);
    pkg.set(&copy, data);
    if let Some(t) = override_type(ct, part) {
        *ct = add_override(ct, &copy, &t);
    }
    if let Some(rb) = pkg.get(&rels_of(part)) {
        let rels_xml = String::from_utf8_lossy(&rb).into_owned();
        let mut rels = parse_rels(&rels_xml);
        relink(pkg, ct, &mut rels, part, &copy, old_slide, new_slide);
        pkg.set(&rels_of(&copy), write_rels(&rels_xml, &rels).into_bytes());
    }
    Some(copy)
}

/// Re-aim the relationships of a copied part (`from` copied to `to`): owned
/// targets are cloned, a back-pointer to the old slide goes to the new one,
/// and shared targets keep pointing where they did.
fn relink(pkg: &mut Package, ct: &mut String, rels: &mut [Rel], from: &str, to: &str, old_slide: &str, new_slide: &str) {
    for r in rels.iter_mut() {
        if r.raw.contains("TargetMode=\"External\"") {
            continue;
        }
        let target = resolve(from, &r.target);
        let new_target = if r.rtype.ends_with("/slide") && target == old_slide {
            Some(new_slide.to_string())
        } else if owned_rel(&r.rtype) {
            clone_part(pkg, ct, &target, old_slide, new_slide)
        } else {
            None
        };
        if let Some(nt) = new_target {
            let rel_t = relative(to, &nt);
            r.raw = r.raw.replace(&format!("Target=\"{}\"", r.target), &format!("Target=\"{rel_t}\""));
            r.target = rel_t;
        }
    }
}

/// Copy slide `index` and insert the copy right after it, as PowerPoint's
/// Duplicate Slide does.
///
/// The copy shares its layout and pictures with the original. Parts that
/// belong to one slide alone -- its notes page, charts with their embedded
/// workbooks, SmartArt data -- are copied: two slides naming one of those make
/// PowerPoint refuse or repair the file.
pub fn duplicate_slide(data: &[u8], index: usize) -> Result<Vec<u8>, PptxError> {
    let mut pkg = Package::read(data)?;
    let parts = slide_parts_of(&pkg)?;
    let src = parts.get(index).cloned().ok_or_else(|| bad("slide index out of range"))?;
    let dst = fresh_name(&pkg, "ppt/slides", "slide", "xml");

    let slide_xml = pkg.get(&src).ok_or_else(|| bad("missing slide part"))?;
    pkg.set(&dst, slide_xml);
    let mut ct = pkg.text("[Content_Types].xml")?;
    ct = add_override(&ct, &dst, CT_SLIDE);

    if let Some(rels_bytes) = pkg.get(&rels_of(&src)) {
        let rels_xml = String::from_utf8_lossy(&rels_bytes).into_owned();
        let mut rels = parse_rels(&rels_xml);
        // Comments are about the original slide; the copy starts without them.
        rels.retain(|r| !r.rtype.ends_with("/comments"));
        relink(&mut pkg, &mut ct, &mut rels, &src, &dst, &src, &dst);
        pkg.set(&rels_of(&dst), write_rels(&rels_xml, &rels).into_bytes());
    }
    pkg.set("[Content_Types].xml", ct.into_bytes());

    let prels_xml = pkg.text("ppt/_rels/presentation.xml.rels")?;
    let mut prels = parse_rels(&prels_xml);
    let rid = next_rid(&prels);
    let target = relative("ppt/presentation.xml", &dst);
    prels.push(Rel {
        id: rid.clone(),
        rtype: REL_SLIDE.to_string(),
        target: target.clone(),
        raw: format!("<Relationship Id=\"{rid}\" Type=\"{REL_SLIDE}\" Target=\"{target}\"/>"),
    });
    pkg.set("ppt/_rels/presentation.xml.rels", write_rels(&prels_xml, &prels).into_bytes());

    let pres = pkg.text("ppt/presentation.xml")?;
    let (open, close, mut items) = slide_ids(&pres).ok_or_else(|| bad("no sldIdLst"))?;
    let next_id = items
        .iter()
        .filter_map(|(raw, _)| attr(raw, "id").and_then(|v| v.parse::<u32>().ok()))
        .max()
        .unwrap_or(255)
        .max(255)
        + 1;
    items.insert(index + 1, (format!("<p:sldId id=\"{next_id}\" r:id=\"{rid}\"/>"), rid));
    let new_pres = format!("{}{}{}", &pres[..open], items.iter().map(|i| i.0.as_str()).collect::<String>(), &pres[close..]);
    pkg.set("ppt/presentation.xml", new_pres.into_bytes());
    pkg.write()
}

/// Byte spans of the top-level shape elements a shape index addresses: every
/// `p:sp` / `p:pic` inside `p:spTree`, in document order (nested ones in
/// groups included, the same count `PptxEditor` keeps).
fn shape_spans(xml: &str) -> Vec<(usize, usize)> {
    let mut out = Vec::new();
    let Some(tree) = xml.find("<p:spTree") else { return out };
    let tree_end = xml[tree..].find("</p:spTree>").map(|e| tree + e).unwrap_or(xml.len());
    let mut pos = tree;
    while pos < tree_end {
        let next = ["<p:sp>", "<p:sp ", "<p:pic>", "<p:pic "]
            .iter()
            .filter_map(|t| xml[pos..tree_end].find(t).map(|i| (pos + i, *t)))
            .min_by_key(|x| x.0);
        let Some((start, tag)) = next else { break };
        let name = if tag.starts_with("<p:sp") { "p:sp" } else { "p:pic" };
        let close = format!("</{name}>");
        // Same-named elements do not nest (a p:sp holds no p:sp), so the first
        // close tag ends this one.
        let end = match xml[start..tree_end].find(&close) {
            Some(e) => start + e + close.len(),
            None => break,
        };
        out.push((start, end));
        pos = start + 1;
        // Skip past this element's opening tag so its children are scanned too,
        // exactly as the editor counts nested shapes.
        pos = xml[pos..].find('>').map(|g| pos + g + 1).unwrap_or(end);
    }
    out
}

fn slide_part(pkg: &Package, slide: usize) -> Result<String, PptxError> {
    slide_parts_of(pkg)?.get(slide).cloned().ok_or_else(|| bad("slide index out of range"))
}

/// Remove shape `shape` (a `p:sp` or `p:pic`) from slide `slide`.
pub fn delete_shape(data: &[u8], slide: usize, shape: usize) -> Result<Vec<u8>, PptxError> {
    let mut pkg = Package::read(data)?;
    let part = slide_part(&pkg, slide)?;
    let xml = pkg.text(&part)?;
    let spans = shape_spans(&xml);
    let (s, e) = *spans.get(shape).ok_or_else(|| bad("shape index out of range"))?;
    let new_xml = format!("{}{}", &xml[..s], &xml[e..]);
    pkg.set(&part, new_xml.into_bytes());
    pkg.write()
}

/// Cut run `run` of paragraph `paragraph` of shape `shape` on slide `slide`
/// into pieces at the character offsets `at`, each piece keeping the run's
/// properties. A selection that covers part of a run becomes its own run this
/// way, so a format can then go on exactly the selected text.
pub fn split_run(
    data: &[u8],
    slide: usize,
    shape: usize,
    paragraph: usize,
    run: usize,
    at: &[usize],
) -> Result<Vec<u8>, PptxError> {
    let mut pkg = Package::read(data)?;
    let part = slide_part(&pkg, slide)?;
    let xml = pkg.text(&part)?;
    let new_xml = crate::editor::split_run_xml(&xml, shape, paragraph, run, at)?;
    if new_xml == xml {
        return Ok(data.to_vec());
    }
    pkg.set(&part, new_xml.into_bytes());
    pkg.write()
}

/// Give slide `slide` the transition `transition`, or take its transition
/// away when None. Only the transition element of the slide part changes.
pub fn set_transition(
    data: &[u8],
    slide: usize,
    transition: Option<&crate::transition::SlideTransition>,
) -> Result<Vec<u8>, PptxError> {
    let mut pkg = Package::read(data)?;
    let part = slide_part(&pkg, slide)?;
    let xml = pkg.text(&part)?;
    let new_xml = crate::transition::with_transition(&xml, transition);
    if new_xml == xml {
        return Ok(data.to_vec());
    }
    pkg.set(&part, new_xml.into_bytes());
    pkg.write()
}

fn xml_escape(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

fn max_shape_id(xml: &str) -> u32 {
    let mut max = 1;
    let mut rest = xml;
    while let Some(i) = rest.find("<p:cNvPr ") {
        let tail = &rest[i..];
        let end = tail.find('>').unwrap_or(tail.len());
        if let Some(v) = attr(&tail[..end], "id").and_then(|v| v.parse::<u32>().ok()) {
            max = max.max(v);
        }
        rest = &tail[end.min(tail.len())..];
        if end == 0 {
            break;
        }
    }
    max
}

/// Append a text box to slide `slide`. Geometry is in POINTS; the text is split
/// into paragraphs on '\n'. Returns the new package and the new shape's index.
#[allow(clippy::too_many_arguments)]
pub fn add_text_box(
    data: &[u8],
    slide: usize,
    x: f32,
    y: f32,
    w: f32,
    h: f32,
    text: &str,
    font_size: Option<f32>,
) -> Result<(Vec<u8>, usize), PptxError> {
    let mut pkg = Package::read(data)?;
    let part = slide_part(&pkg, slide)?;
    let xml = pkg.text(&part)?;
    let index = shape_spans(&xml).len();
    let id = max_shape_id(&xml) + 1;
    let emu = |v: f32| (v as f64 * 12700.0).round() as i64;
    let rpr = match font_size {
        Some(sz) => format!("<a:rPr lang=\"en-US\" sz=\"{}\" dirty=\"0\"/>", (sz * 100.0).round() as i64),
        None => "<a:rPr lang=\"en-US\" dirty=\"0\"/>".to_string(),
    };
    let paras: String = text
        .split('\n')
        .map(|line| {
            if line.is_empty() {
                "<a:p><a:endParaRPr lang=\"en-US\" dirty=\"0\"/></a:p>".to_string()
            } else {
                format!("<a:p><a:r>{rpr}<a:t>{}</a:t></a:r></a:p>", xml_escape(line))
            }
        })
        .collect();
    let sp = format!(
        "<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"TextBox {id}\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr>\
<p:spPr><a:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>\
<p:txBody><a:bodyPr wrap=\"square\" rtlCol=\"0\"><a:spAutoFit/></a:bodyPr><a:lstStyle/>{paras}</p:txBody></p:sp>",
        emu(x),
        emu(y),
        emu(w.max(1.0)),
        emu(h.max(1.0))
    );
    let end = xml.find("</p:spTree>").ok_or_else(|| bad("slide has no spTree"))?;
    let new_xml = format!("{}{}{}", &xml[..end], sp, &xml[end..]);
    pkg.set(&part, new_xml.into_bytes());
    Ok((pkg.write()?, index))
}

/// Set (Some "RRGGBB") or clear to no fill (None) the fill of shape `shape`.
/// The new fill replaces any existing fill child of `p:spPr` and sits where
/// the schema wants it: after `a:xfrm` and the geometry.
pub fn set_shape_fill(data: &[u8], slide: usize, shape: usize, color: Option<&str>) -> Result<Vec<u8>, PptxError> {
    let mut pkg = Package::read(data)?;
    let part = slide_part(&pkg, slide)?;
    let xml = pkg.text(&part)?;
    let (s, e) = *shape_spans(&xml).get(shape).ok_or_else(|| bad("shape index out of range"))?;
    let shape_xml = &xml[s..e];
    let sp_open = shape_xml.find("<p:spPr").ok_or_else(|| bad("shape has no spPr"))?;
    let new_fill = match color {
        Some(c) => format!("<a:solidFill><a:srgbClr val=\"{}\"/></a:solidFill>", c.trim_start_matches('#').to_uppercase()),
        None => "<a:noFill/>".to_string(),
    };
    let patched = if shape_xml[sp_open..].starts_with("<p:spPr/>") {
        format!("{}<p:spPr>{new_fill}</p:spPr>{}", &shape_xml[..sp_open], &shape_xml[sp_open + 9..])
    } else {
        let body_start = sp_open + shape_xml[sp_open..].find('>').ok_or_else(|| bad("bad spPr"))? + 1;
        let body_end = body_start + shape_xml[body_start..].find("</p:spPr>").ok_or_else(|| bad("bad spPr"))?;
        let body = &shape_xml[body_start..body_end];
        // Drop existing fill children (top level of spPr only).
        let mut kept = String::new();
        let mut rest = body;
        let mut insert_at: Option<usize> = None;
        let fills = ["a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"];
        while !rest.is_empty() {
            let Some(lt) = rest.find('<') else {
                kept.push_str(rest);
                break;
            };
            kept.push_str(&rest[..lt]);
            let tail = &rest[lt..];
            let name_end = tail[1..].find([' ', '>', '/']).map(|i| i + 1).unwrap_or(tail.len());
            let name = &tail[1..name_end];
            // Extent of this child element.
            let child_end = if tail[..tail.find('>').unwrap_or(0) + 1].ends_with("/>") {
                tail.find('>').unwrap() + 1
            } else {
                let close = format!("</{name}>");
                // Children of spPr may nest same-named elements only inside
                // a:extLst; count depth to be safe.
                let open = format!("<{name}");
                let mut depth = 0i32;
                let mut i = 0usize;
                let mut endpos = tail.len();
                while i < tail.len() {
                    if tail[i..].starts_with(&close) {
                        depth -= 1;
                        if depth == 0 {
                            endpos = i + close.len();
                            break;
                        }
                        i += close.len();
                    } else if tail[i..].starts_with(&open)
                        && tail[i + open.len()..].starts_with([' ', '>', '/'])
                    {
                        let gt = tail[i..].find('>').map(|g| i + g).unwrap_or(tail.len() - 1);
                        if !tail[..=gt].ends_with("/>") {
                            depth += 1;
                        }
                        i = gt + 1;
                    } else {
                        i += tail[i..].chars().next().map(|c| c.len_utf8()).unwrap_or(1);
                    }
                }
                endpos
            };
            if fills.contains(&name) {
                if insert_at.is_none() {
                    insert_at = Some(kept.len());
                }
            } else {
                kept.push_str(&tail[..child_end]);
                if name == "a:xfrm" || name == "a:custGeom" || name == "a:prstGeom" {
                    insert_at = Some(kept.len());
                }
            }
            rest = &tail[child_end..];
        }
        let at = insert_at.unwrap_or(0);
        let new_body = format!("{}{}{}", &kept[..at], new_fill, &kept[at..]);
        format!("{}{}{}", &shape_xml[..body_start], new_body, &shape_xml[body_end..])
    };
    let new_xml = format!("{}{}{}", &xml[..s], patched, &xml[e..]);
    pkg.set(&part, new_xml.into_bytes());
    pkg.write()
}

const REL_LAYOUT: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
const REL_IMAGE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

/// Add `part` to presentation.xml's slide list at position `at`, with a fresh
/// slide id and a relationship from the presentation.
fn insert_slide_entry(pkg: &mut Package, part: &str, at: usize) -> Result<(), PptxError> {
    let prels_xml = pkg.text("ppt/_rels/presentation.xml.rels")?;
    let mut prels = parse_rels(&prels_xml);
    let rid = next_rid(&prels);
    let target = relative("ppt/presentation.xml", part);
    prels.push(Rel {
        id: rid.clone(),
        rtype: REL_SLIDE.to_string(),
        target: target.clone(),
        raw: format!("<Relationship Id=\"{rid}\" Type=\"{REL_SLIDE}\" Target=\"{target}\"/>"),
    });
    pkg.set("ppt/_rels/presentation.xml.rels", write_rels(&prels_xml, &prels).into_bytes());

    let mut pres = pkg.text("ppt/presentation.xml")?;
    if slide_ids(&pres).is_none() {
        // A deck with no slides may have no list at all: it goes after the
        // masters' list, where the schema wants it.
        let at = pres
            .find("</p:sldMasterIdLst>")
            .map(|i| i + "</p:sldMasterIdLst>".len())
            .ok_or_else(|| bad("no sldMasterIdLst"))?;
        pres = format!("{}<p:sldIdLst></p:sldIdLst>{}", &pres[..at], &pres[at..]);
    }
    let (open, close, mut items) = slide_ids(&pres).ok_or_else(|| bad("no sldIdLst"))?;
    let next_id = items
        .iter()
        .filter_map(|(raw, _)| attr(raw, "id").and_then(|v| v.parse::<u32>().ok()))
        .max()
        .unwrap_or(255)
        .max(255)
        + 1;
    let at = at.min(items.len());
    items.insert(at, (format!("<p:sldId id=\"{next_id}\" r:id=\"{rid}\"/>"), rid));
    let new_pres = format!("{}{}{}", &pres[..open], items.iter().map(|i| i.0.as_str()).collect::<String>(), &pres[close..]);
    pkg.set("ppt/presentation.xml", new_pres.into_bytes());
    Ok(())
}

/// The `type` a slide layout declares (`title`, `obj`, `blank`...), "cust" when
/// it declares none.
fn layout_type(xml: &str) -> String {
    xml.find("<p:sldLayout")
        .and_then(|i| xml[i..].find('>').map(|j| &xml[i..i + j]))
        .and_then(|tag| attr(tag, "type"))
        .unwrap_or_else(|| "cust".into())
}

/// The layouts of the master `layout` belongs to, in the master's order.
fn sibling_layouts(pkg: &Package, layout: &str) -> Vec<String> {
    let Some(rels) = pkg.get(&rels_of(layout)) else { return Vec::new() };
    let rels = parse_rels(&String::from_utf8_lossy(&rels));
    let Some(master) = rels.iter().find(|r| r.rtype.ends_with("/slideMaster")).map(|r| resolve(layout, &r.target)) else {
        return Vec::new();
    };
    master_layouts(pkg, &master)
}

fn master_layouts(pkg: &Package, master: &str) -> Vec<String> {
    let Some(rels) = pkg.get(&rels_of(master)) else { return Vec::new() };
    let rels = parse_rels(&String::from_utf8_lossy(&rels));
    // The master's sldLayoutIdLst gives PowerPoint's order; the relationships
    // are what it points through.
    let xml = pkg.text(master).unwrap_or_default();
    let mut ordered = Vec::new();
    let mut rest = xml.as_str();
    while let Some(i) = rest.find("<p:sldLayoutId ") {
        let tail = &rest[i..];
        let end = tail.find('>').unwrap_or(tail.len());
        if let Some(rid) = attr(&tail[..end], "r:id") {
            if let Some(r) = rels.iter().find(|r| r.id == rid) {
                ordered.push(resolve(master, &r.target));
            }
        }
        rest = &tail[end..];
    }
    if ordered.is_empty() {
        ordered = rels.iter().filter(|r| r.rtype.ends_with("/slideLayout")).map(|r| resolve(master, &r.target)).collect();
    }
    ordered
}

/// The layout a slide is built on.
fn layout_of(pkg: &Package, slide: &str) -> Option<String> {
    let rels = parse_rels(&String::from_utf8_lossy(&pkg.get(&rels_of(slide))?));
    rels.iter().find(|r| r.rtype.ends_with("/slideLayout")).map(|r| resolve(slide, &r.target))
}

/// The first layout of the first master, of `want` type when there is one.
fn first_layout(pkg: &Package, want: &str) -> Option<String> {
    let rels = parse_rels(&pkg.text("ppt/_rels/presentation.xml.rels").ok()?);
    let master = rels.iter().find(|r| r.rtype.ends_with("/slideMaster")).map(|r| resolve("ppt/presentation.xml", &r.target))?;
    let layouts = master_layouts(pkg, &master);
    layouts
        .iter()
        .find(|l| pkg.text(l).map(|x| layout_type(&x) == want).unwrap_or(false))
        .or(layouts.first())
        .cloned()
}

/// A slide's shapes for a layout: one empty placeholder for each the layout
/// has, as PowerPoint makes a new slide, leaving out the date, footer and
/// slide number (which a new slide only gets from Header & Footer).
fn placeholder_shapes(layout_xml: &str) -> String {
    let mut out = String::new();
    let mut id = 2;
    for (s, e) in shape_spans(layout_xml) {
        let sp = &layout_xml[s..e];
        if !sp.starts_with("<p:sp") {
            continue;
        }
        let Some(ph_at) = sp.find("<p:ph") else { continue };
        let ph_end = match sp[ph_at..].find("/>") {
            Some(j) if !sp[ph_at..ph_at + j].contains('>') => ph_at + j + 2,
            _ => match sp[ph_at..].find("</p:ph>") {
                Some(j) => ph_at + j + "</p:ph>".len(),
                None => continue,
            },
        };
        let ph = &sp[ph_at..ph_end];
        let ph_tag_end = ph.find('>').unwrap_or(ph.len());
        let kind = attr(&ph[..ph_tag_end], "type").unwrap_or_else(|| "body".into());
        if matches!(kind.as_str(), "dt" | "ftr" | "sldNum" | "hdr") {
            continue;
        }
        let ph = ph.replace(" hasCustomPrompt=\"1\"", "");
        let name = sp
            .find("<p:cNvPr ")
            .and_then(|i| sp[i..].find('>').map(|j| &sp[i..i + j]))
            .and_then(|tag| attr(tag, "name"))
            .unwrap_or_else(|| format!("Placeholder {id}"));
        let body = if matches!(kind.as_str(), "pic" | "chart" | "tbl" | "dgm" | "media" | "clipArt") {
            String::new()
        } else {
            "<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang=\"ja-JP\" altLang=\"en-US\" dirty=\"0\"/></a:p></p:txBody>".to_string()
        };
        out.push_str(&format!(
            "<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"{}\"/><p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:spPr/>{body}</p:sp>",
            xml_escape(&name)
        ));
        id += 1;
    }
    out
}

/// Insert a new slide after slide `after` (or first, in a deck with none), as
/// Home › New Slide does: on the layout of the slide it follows -- or, after a
/// title slide, on the master's Title and Content layout -- with that
/// layout's placeholders empty and ready to type into. Returns the package and
/// the new slide's index.
pub fn new_slide(data: &[u8], after: Option<usize>) -> Result<(Vec<u8>, usize), PptxError> {
    let mut pkg = Package::read(data)?;
    let parts = slide_parts_of(&pkg).unwrap_or_default();
    let at = match after {
        Some(i) if !parts.is_empty() => i.min(parts.len() - 1) + 1,
        _ => 0,
    };
    // A deck written without masters (some generators do) gets a slide with
    // no layout either: blank, as the slides it already has are.
    let layout = match parts.get(at.wrapping_sub(1)).filter(|_| at > 0) {
        Some(previous) => layout_of(&pkg, previous).map(|current| {
            if pkg.text(&current).map(|x| layout_type(&x) == "title").unwrap_or(false) {
                sibling_layouts(&pkg, &current)
                    .into_iter()
                    .find(|l| pkg.text(l).map(|x| layout_type(&x) == "obj").unwrap_or(false))
                    .unwrap_or(current)
            } else {
                current
            }
        }),
        None => first_layout(&pkg, "title"),
    };
    let shapes = match &layout {
        Some(layout) => placeholder_shapes(&pkg.text(layout)?),
        None => String::new(),
    };
    let slide_xml = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n\
<p:sld xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">\
<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>\
<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>\
{shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"
    );
    let part = fresh_name(&pkg, "ppt/slides", "slide", "xml");
    pkg.set(&part, slide_xml.into_bytes());
    if let Some(layout) = &layout {
        let target = relative(&part, layout);
        pkg.set(
            &rels_of(&part),
            format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{REL_LAYOUT}\" Target=\"{target}\"/></Relationships>"
            )
            .into_bytes(),
        );
    }
    let ct = pkg.text("[Content_Types].xml")?;
    pkg.set("[Content_Types].xml", add_override(&ct, &part, CT_SLIDE).into_bytes());
    insert_slide_entry(&mut pkg, &part, at)?;
    Ok((pkg.write()?, at))
}

/// The content type of a picture by its extension, for the pictures a slide
/// can take.
fn image_content_type(ext: &str) -> Option<&'static str> {
    Some(match ext {
        "png" => "image/png",
        "jpg" | "jpeg" => "image/jpeg",
        "gif" => "image/gif",
        "bmp" => "image/bmp",
        "tif" | "tiff" => "image/tiff",
        _ => return None,
    })
}

/// Give `[Content_Types].xml` a Default for `ext` when it has none.
fn ensure_default(ct: &str, ext: &str, content_type: &str) -> String {
    let lower = ct.to_ascii_lowercase();
    if lower.contains(&format!("extension=\"{}\"", ext.to_ascii_lowercase())) {
        return ct.to_string();
    }
    let entry = format!("<Default Extension=\"{ext}\" ContentType=\"{content_type}\"/>");
    match ct.find("<Types").and_then(|i| ct[i..].find('>').map(|j| i + j + 1)) {
        Some(at) => format!("{}{}{}", &ct[..at], entry, &ct[at..]),
        None => ct.to_string(),
    }
}

/// Make sure a slide's root declares the relationships namespace an `r:embed`
/// needs.
fn ensure_r_namespace(xml: &str) -> String {
    let Some(root) = xml.find("<p:sld") else { return xml.to_string() };
    let end = root + xml[root..].find('>').unwrap_or(0);
    if xml[root..end].contains("xmlns:r=") {
        return xml.to_string();
    }
    format!(
        "{} xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"{}",
        &xml[..root + 6],
        &xml[root + 6..]
    )
}

/// Insert a picture on slide `slide`, `ext` naming its format (png, jpeg, gif,
/// bmp, tiff). Geometry is in POINTS. The picture becomes a media part of its
/// own, the slide gets an image relationship to it, and the content types know
/// the extension. Returns the package and the new shape's index.
#[allow(clippy::too_many_arguments)]
pub fn add_picture(
    data: &[u8],
    slide: usize,
    x: f32,
    y: f32,
    w: f32,
    h: f32,
    image: &[u8],
    ext: &str,
    name: Option<&str>,
) -> Result<(Vec<u8>, usize), PptxError> {
    let ext = ext.trim_start_matches('.').to_ascii_lowercase();
    let ext = if ext == "jpg" { "jpeg".to_string() } else { ext };
    let content_type = image_content_type(&ext).ok_or_else(|| bad("this picture format cannot go on a slide"))?;
    let mut pkg = Package::read(data)?;
    let part = slide_part(&pkg, slide)?;
    let media = fresh_name(&pkg, "ppt/media", "image", &ext);
    pkg.set(&media, image.to_vec());
    let ct = pkg.text("[Content_Types].xml")?;
    pkg.set("[Content_Types].xml", ensure_default(&ct, &ext, content_type).into_bytes());

    let rels_part = rels_of(&part);
    let rels_xml = pkg.get(&rels_part).map(|b| String::from_utf8_lossy(&b).into_owned()).unwrap_or_default();
    let mut rels = parse_rels(&rels_xml);
    let rid = next_rid(&rels);
    let target = relative(&part, &media);
    rels.push(Rel {
        id: rid.clone(),
        rtype: REL_IMAGE.to_string(),
        target: target.clone(),
        raw: format!("<Relationship Id=\"{rid}\" Type=\"{REL_IMAGE}\" Target=\"{target}\"/>"),
    });
    pkg.set(&rels_part, write_rels(&rels_xml, &rels).into_bytes());

    let xml = ensure_r_namespace(&pkg.text(&part)?);
    let index = shape_spans(&xml).len();
    let id = max_shape_id(&xml) + 1;
    let emu = |v: f32| (v as f64 * 12700.0).round() as i64;
    let label = name.map(xml_escape).unwrap_or_else(|| format!("Picture {id}"));
    let pic = format!(
        "<p:pic><p:nvPicPr><p:cNvPr id=\"{id}\" name=\"{label}\"/><p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>\
<p:blipFill><a:blip r:embed=\"{rid}\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>\
<p:spPr><a:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:pic>",
        emu(x),
        emu(y),
        emu(w.max(1.0)),
        emu(h.max(1.0))
    );
    let end = xml.find("</p:spTree>").ok_or_else(|| bad("slide has no spTree"))?;
    let new_xml = format!("{}{}{}", &xml[..end], pic, &xml[end..]);
    pkg.set(&part, new_xml.into_bytes());
    Ok((pkg.write()?, index))
}

/// Parts a pasted slide never brings along: the deck's own masters, layouts,
/// themes and notes master are the receiving deck's.
fn template_rel(rtype: &str) -> bool {
    ["/slideLayout", "/slideMaster", "/notesMaster", "/theme", "/handoutMaster"].iter().any(|t| rtype.ends_with(t))
}

/// Bring `part` of `src` into `pkg`: the same part when `pkg` already holds it
/// byte for byte (a picture a slide of the same deck uses), else a copy under
/// a fresh name with its own relationships brought along too. `None` when the
/// part cannot come (it hangs off a template the receiving deck lacks).
#[allow(clippy::too_many_arguments)]
fn import_part(
    pkg: &mut Package,
    ct: &mut String,
    src: &Package,
    src_ct: &str,
    part: &str,
    owned: bool,
    old_slide: &str,
    new_slide: &str,
) -> Option<String> {
    let data = src.get(part)?;
    if !owned && pkg.get(part).as_deref() == Some(data.as_slice()) {
        return Some(part.to_string());
    }
    let (dir, stem, ext) = split_part(part);
    let copy = fresh_name(pkg, &dir, &stem, &ext);
    pkg.set(&copy, data);
    match override_type(src_ct, part) {
        Some(t) => *ct = add_override(ct, &copy, &t),
        None => {
            let lower = src_ct.to_ascii_lowercase();
            let key = format!("extension=\"{}\"", ext.to_ascii_lowercase());
            if let Some(i) = lower.find(&key) {
                let start = src_ct[..i].rfind("<Default").unwrap_or(i);
                let end = src_ct[i..].find("/>").map(|e| i + e + 2).unwrap_or(i);
                if let Some(t) = attr(&src_ct[start..end], "ContentType") {
                    *ct = ensure_default(ct, &ext, &t);
                }
            }
        }
    }
    if let Some(rb) = src.get(&rels_of(part)) {
        let rels_xml = String::from_utf8_lossy(&rb).into_owned();
        let mut rels = parse_rels(&rels_xml);
        if !import_rels(pkg, ct, src, src_ct, &mut rels, part, &copy, old_slide, new_slide) {
            pkg.remove(&copy);
            return None;
        }
        pkg.set(&rels_of(&copy), write_rels(&rels_xml, &rels).into_bytes());
    }
    Some(copy)
}

/// Re-aim the relationships of a part brought from `src` (`from`, now `to`).
/// False when one of them names a template the receiving deck lacks.
#[allow(clippy::too_many_arguments)]
fn import_rels(
    pkg: &mut Package,
    ct: &mut String,
    src: &Package,
    src_ct: &str,
    rels: &mut Vec<Rel>,
    from: &str,
    to: &str,
    old_slide: &str,
    new_slide: &str,
) -> bool {
    let mut keep = Vec::new();
    for mut r in rels.drain(..) {
        if r.raw.contains("TargetMode=\"External\"") {
            keep.push(r);
            continue;
        }
        let target = resolve(from, &r.target);
        let new_target = if r.rtype.ends_with("/slide") {
            // A link to a slide: the pasted slide itself, or a slide the
            // receiving deck has under that name, or else back to itself.
            Some(if target == old_slide || !pkg.has(&target) { new_slide.to_string() } else { target })
        } else if template_rel(&r.rtype) {
            if pkg.has(&target) {
                Some(target)
            } else {
                return false;
            }
        } else {
            match import_part(pkg, ct, src, src_ct, &target, owned_rel(&r.rtype), old_slide, new_slide) {
                Some(t) => Some(t),
                None => continue,
            }
        };
        if let Some(nt) = new_target {
            let rel_t = relative(to, &nt);
            r.raw = r.raw.replace(&format!("Target=\"{}\"", r.target), &format!("Target=\"{rel_t}\""));
            r.target = rel_t;
        }
        keep.push(r);
    }
    *rels = keep;
    true
}

/// Paste slide `index` of the package `source` into `data` at position `at`,
/// as Copy and Paste between slides do. `source` may be this deck as it was
/// (a cut slide, pasted back) or another deck.
///
/// The slide keeps a layout of the same name when the receiving deck has it
/// byte for byte (always so within one deck), else the receiving deck's
/// layout of the same type, else its first. Pictures it shares with the deck
/// are shared; charts, embedded workbooks and the notes page are its own
/// copies. Comments stay behind.
pub fn insert_slide_from(data: &[u8], source: &[u8], index: usize, at: usize) -> Result<(Vec<u8>, usize), PptxError> {
    let mut pkg = Package::read(data)?;
    let src = Package::read(source)?;
    let src_ct = src.text("[Content_Types].xml")?;
    let src_parts = slide_parts_of(&src)?;
    let src_slide = src_parts.get(index).cloned().ok_or_else(|| bad("slide index out of range"))?;
    let count = slide_parts_of(&pkg).map(|p| p.len()).unwrap_or(0);
    let at = at.min(count);

    let dst = fresh_name(&pkg, "ppt/slides", "slide", "xml");
    pkg.set(&dst, src.get(&src_slide).ok_or_else(|| bad("missing slide part"))?);
    let mut ct = pkg.text("[Content_Types].xml")?;
    ct = add_override(&ct, &dst, CT_SLIDE);

    let rels_xml = src.get(&rels_of(&src_slide)).map(|b| String::from_utf8_lossy(&b).into_owned()).unwrap_or_default();
    let mut rels = parse_rels(&rels_xml);
    rels.retain(|r| !r.rtype.ends_with("/comments"));
    // The layout first: the receiving deck's own, matched by bytes, then type.
    // A deck with no layouts at all takes the slide without one.
    let (layouts, mut others): (Vec<Rel>, Vec<Rel>) = rels.into_iter().partition(|r| r.rtype.ends_with("/slideLayout"));
    let layouts: Vec<Rel> = layouts
        .into_iter()
        .filter_map(|mut r| {
            let layout = resolve(&src_slide, &r.target);
            let same = pkg.get(&layout).is_some() && pkg.get(&layout) == src.get(&layout);
            let chosen = if same {
                layout
            } else {
                let kind = src.text(&layout).map(|x| layout_type(&x)).unwrap_or_default();
                first_layout(&pkg, &kind)?
            };
            let rel_t = relative(&dst, &chosen);
            r.raw = r.raw.replace(&format!("Target=\"{}\"", r.target), &format!("Target=\"{rel_t}\""));
            r.target = rel_t;
            Some(r)
        })
        .collect();
    import_rels(&mut pkg, &mut ct, &src, &src_ct, &mut others, &src_slide, &dst, &src_slide, &dst);
    let mut all = layouts;
    all.extend(others);
    pkg.set(&rels_of(&dst), write_rels(&rels_xml, &all).into_bytes());
    pkg.set("[Content_Types].xml", ct.into_bytes());
    insert_slide_entry(&mut pkg, &dst, at)?;
    Ok((pkg.write()?, at))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn relative_and_resolve_round_trip() {
        assert_eq!(relative("ppt/presentation.xml", "ppt/slides/slide3.xml"), "slides/slide3.xml");
        assert_eq!(relative("ppt/slides/slide2.xml", "ppt/charts/chart4.xml"), "../charts/chart4.xml");
        assert_eq!(resolve("ppt/slides/slide2.xml", "../charts/chart4.xml"), "ppt/charts/chart4.xml");
        assert_eq!(rels_of("ppt/slides/slide3.xml"), "ppt/slides/_rels/slide3.xml.rels");
    }

    #[test]
    fn shape_spans_count_sp_and_pic_including_group_children() {
        let xml = "<p:spTree><p:sp><a/></p:sp><p:grpSp><p:sp>x</p:sp><p:pic>y</p:pic></p:grpSp><p:pic>z</p:pic></p:spTree>";
        let s = shape_spans(xml);
        assert_eq!(s.len(), 4);
        assert_eq!(&xml[s[1].0..s[1].1], "<p:sp>x</p:sp>");
        assert_eq!(&xml[s[3].0..s[3].1], "<p:pic>z</p:pic>");
    }

    #[test]
    fn content_type_override_add_and_remove() {
        let ct = "<Types><Default Extension=\"xml\" ContentType=\"x\"/></Types>";
        let added = add_override(ct, "ppt/slides/slide9.xml", CT_SLIDE);
        assert!(added.contains("PartName=\"/ppt/slides/slide9.xml\""));
        assert_eq!(remove_override(&added, "ppt/slides/slide9.xml"), ct);
    }

    fn texts(data: &[u8]) -> Vec<String> {
        let pres = crate::parser::parse_pptx(data).expect("parse");
        pres.slides
            .iter()
            .map(|s| {
                s.shapes
                    .iter()
                    .filter_map(|sh| match &sh.content {
                        crate::ir::ShapeContent::TextBox { paragraphs } | crate::ir::ShapeContent::AutoShape { paragraphs, .. } => Some(
                            paragraphs.iter().flat_map(|p| p.runs.iter().map(|r| r.text.clone())).collect::<String>(),
                        ),
                        _ => None,
                    })
                    .collect::<Vec<_>>()
                    .join("|")
            })
            .collect()
    }

    const DECK: &[u8] = include_bytes!("../../../tests/fixtures/multi_slide.pptx");

    #[test]
    fn duplicate_inserts_copy_after_source_without_notes() {
        let before = texts(DECK);
        let out = duplicate_slide(DECK, 0).unwrap();
        let after = texts(&out);
        assert_eq!(after.len(), before.len() + 1);
        assert_eq!(after[0], before[0]);
        assert_eq!(after[1], before[0]);
        assert_eq!(after[2..], before[1..]);
        let parts = slide_parts(&out).unwrap();
        assert_eq!(parts[1], "ppt/slides/slide4.xml");
        let pkg = Package::read(&out).unwrap();
        assert!(pkg.text("[Content_Types].xml").unwrap().contains("/ppt/slides/slide4.xml"));
        let pres = pkg.text("ppt/presentation.xml").unwrap();
        let (_, _, ids) = slide_ids(&pres).unwrap();
        let mut nums: Vec<u32> = ids.iter().map(|(r, _)| attr(r, "id").unwrap().parse().unwrap()).collect();
        nums.sort();
        nums.dedup();
        assert_eq!(nums.len(), ids.len());
    }

    #[test]
    fn a_transition_is_set_read_back_and_removed_touching_only_its_slide() {
        use crate::transition::SlideTransition;
        let mut t = SlideTransition::new("push");
        t.direction = Some("u".into());
        t.duration_ms = 1200;
        let out = set_transition(DECK, 1, Some(&t)).unwrap();
        let pres = crate::parser::parse_pptx(&out).unwrap();
        assert_eq!(pres.slides[1].transition.as_ref(), Some(&t));
        assert_eq!(pres.slides[0].transition, crate::parser::parse_pptx(DECK).unwrap().slides[0].transition);
        // Every other part is the original's.
        let (a, b) = (Package::read(DECK).unwrap(), Package::read(&out).unwrap());
        for p in &a.parts {
            if p.name != "ppt/slides/slide2.xml" {
                assert_eq!(a.get(&p.name), b.get(&p.name), "{}", p.name);
            }
        }
        let cleared = set_transition(&out, 1, None).unwrap();
        assert_eq!(crate::parser::parse_pptx(&cleared).unwrap().slides[1].transition, None);
        assert_eq!(Package::read(&cleared).unwrap().get("ppt/slides/slide2.xml"), a.get("ppt/slides/slide2.xml"));
    }

    #[test]
    fn delete_and_move_reorder_slides() {
        let before = texts(DECK);
        let del = texts(&delete_slide(DECK, 1).unwrap());
        assert_eq!(del, vec![before[0].clone(), before[2].clone()]);
        let mv = texts(&move_slide(DECK, 2, 0).unwrap());
        assert_eq!(mv, vec![before[2].clone(), before[0].clone(), before[1].clone()]);
        assert!(delete_slide(DECK, 9).is_err());
    }

    #[test]
    fn add_text_box_then_fill_then_delete_shape() {
        let n0 = crate::parser::parse_pptx(DECK).unwrap().slides[0].shapes.len();
        let (out, idx) = add_text_box(DECK, 0, 100.0, 120.0, 200.0, 40.0, "Hello & <you>
line 2", Some(24.0)).unwrap();
        let pres = crate::parser::parse_pptx(&out).unwrap();
        assert_eq!(pres.slides[0].shapes.len(), n0 + 1);
        let t = texts(&out); assert!(t[0].contains("Hello & <you>line 2"), "{t:?}");
        let filled = set_shape_fill(&out, 0, idx, Some("#ff8800")).unwrap();
        let xml = Package::read(&filled).unwrap().text("ppt/slides/slide1.xml").unwrap();
        assert!(xml.contains("</a:prstGeom><a:solidFill><a:srgbClr val=\"FF8800\"/></a:solidFill></p:spPr>"));
        assert!(!xml.contains("<a:noFill/></p:spPr>"));
        let gone = delete_shape(&filled, 0, idx).unwrap();
        assert_eq!(texts(&gone), texts(DECK));
    }

    #[test]
    fn duplicate_copies_chart_and_its_workbook() {
        let deck: &[u8] = include_bytes!("../../../tests/fixtures/pptx_chart_surface.pptx");
        let out = duplicate_slide(deck, 0).unwrap();
        let pkg = Package::read(&out).unwrap();
        let rels = parse_rels(&pkg.text("ppt/slides/_rels/slide7.xml.rels").unwrap());
        let chart = rels.iter().find(|r| r.rtype.ends_with("/chart")).map(|r| resolve("ppt/slides/slide7.xml", &r.target)).unwrap();
        assert_eq!(chart, "ppt/charts/chart7.xml");
        let crels = parse_rels(&pkg.text("ppt/charts/_rels/chart7.xml.rels").unwrap());
        let wb = resolve("ppt/charts/chart7.xml", &crels[0].target);
        assert_eq!(wb, "ppt/embeddings/Microsoft_Excel_Sheet7.xlsx");
        assert!(pkg.has(&wb));
        assert!(pkg.text("[Content_Types].xml").unwrap().contains("/ppt/charts/chart7.xml"));
        assert_eq!(crate::parser::parse_pptx(&out).unwrap().slides.len(), 7);
    }

    fn slide_count(data: &[u8]) -> usize {
        crate::parser::parse_pptx(data).unwrap().slides.len()
    }

    const BLANK: &[u8] = include_bytes!("../../../crates/oxi-desktop/blank.pptx");
    const SHOWCASE: &[u8] = include_bytes!("../../../docs/showcase.pptx");

    #[test]
    fn a_slide_put_first_is_a_title_slide_and_the_next_title_and_content() {
        let (one, at) = new_slide(BLANK, None).unwrap();
        assert_eq!(at, 0);
        let pkg = Package::read(&one).unwrap();
        let first = slide_parts_of(&pkg).unwrap()[0].clone();
        assert_eq!(layout_type(&pkg.text(&layout_of(&pkg, &first).unwrap()).unwrap()), "title");
        let xml = pkg.text(&first).unwrap();
        assert!(xml.contains("<p:ph type=\"ctrTitle\"") && xml.contains("<p:ph type=\"subTitle\""), "{xml}");
        assert!(!xml.contains("type=\"sldNum\"") && !xml.contains("type=\"dt\"") && !xml.contains("type=\"ftr\""));
        assert!(pkg.text("[Content_Types].xml").unwrap().contains(&format!("PartName=\"/{first}\"")));

        let (two, at) = new_slide(&one, Some(0)).unwrap();
        assert_eq!(at, 1);
        let pkg = Package::read(&two).unwrap();
        let parts = slide_parts_of(&pkg).unwrap();
        assert_eq!(parts[0], first);
        assert_eq!(layout_type(&pkg.text(&layout_of(&pkg, &parts[1]).unwrap()).unwrap()), "obj");
        assert!(pkg.text(&parts[1]).unwrap().contains("<p:ph type=\"title\""));

        // The empty placeholders read back as shapes with one empty paragraph,
        // where text can be typed.
        let pres = crate::parser::parse_pptx(&two).unwrap();
        assert_eq!(pres.slides.len(), slide_count(BLANK) + 2);
        let shape = pres.slides[1].shapes.iter().find(|s| s.ph_type.as_deref() == Some("title")).expect("title placeholder");
        assert!(shape.width > 0.0 && shape.height > 0.0, "inherits the layout's frame");
        assert!(shape.sp_index.is_some());
        match &shape.content {
            crate::ir::ShapeContent::TextBox { paragraphs } | crate::ir::ShapeContent::AutoShape { paragraphs, .. } => {
                assert_eq!(paragraphs.len(), 1);
                assert!(paragraphs[0].runs.is_empty());
            }
            other => panic!("{other:?}"),
        }
        // A third after the second keeps its layout.
        let (three, _) = new_slide(&two, Some(1)).unwrap();
        let pkg3 = Package::read(&three).unwrap();
        let p3 = slide_parts_of(&pkg3).unwrap();
        assert_eq!(layout_of(&pkg3, &p3[2]), layout_of(&pkg3, &p3[1]));
    }

    #[test]
    fn a_new_slide_goes_after_the_current_one_on_its_layout() {
        let (out, at) = new_slide(SHOWCASE, Some(1)).unwrap();
        assert_eq!(at, 2);
        assert_eq!(slide_count(&out), slide_count(SHOWCASE) + 1);
        let before = Package::read(SHOWCASE).unwrap();
        let pkg = Package::read(&out).unwrap();
        let parts = slide_parts_of(&pkg).unwrap();
        assert_eq!(layout_of(&pkg, &parts[2]), layout_of(&before, &slide_parts_of(&before).unwrap()[1]));
        assert_eq!(texts(&out)[..2], texts(SHOWCASE)[..2]);
        assert_eq!(texts(&out)[3..], texts(SHOWCASE)[2..]);
        // A deck with no masters at all still takes a (blank) slide.
        let (bare, _) = new_slide(DECK, Some(0)).unwrap();
        assert_eq!(slide_count(&bare), slide_count(DECK) + 1);
    }

    #[test]
    fn a_picture_brings_its_media_part_relationship_and_content_type() {
        let png: &[u8] = b"\x89PNG\r\n\x1a\nfake";
        let n0 = crate::parser::parse_pptx(DECK).unwrap().slides[0].shapes.len();
        let (out, idx) = add_picture(DECK, 0, 10.0, 20.0, 300.0, 150.0, png, "png", Some("logo.png")).unwrap();
        let pkg = Package::read(&out).unwrap();
        let part = &slide_parts_of(&pkg).unwrap()[0];
        let rels = parse_rels(&pkg.text(&rels_of(part)).unwrap());
        let image = rels.iter().find(|r| r.rtype == REL_IMAGE && pkg.get(&resolve(part, &r.target)).as_deref() == Some(png)).unwrap();
        let xml = pkg.text(part).unwrap();
        assert!(xml.contains(&format!("<a:blip r:embed=\"{}\"/>", image.id)));
        assert!(xml.contains("<a:off x=\"127000\" y=\"254000\"/><a:ext cx=\"3810000\" cy=\"1905000\"/>"));
        assert!(pkg.text("[Content_Types].xml").unwrap().to_ascii_lowercase().contains("extension=\"png\""));
        let pres = crate::parser::parse_pptx(&out).unwrap();
        assert_eq!(pres.slides[0].shapes.len(), n0 + 1);
        assert_eq!(idx, shape_spans(&xml).len() - 1);
        let (jpeg, _) = add_picture(DECK, 0, 0.0, 0.0, 10.0, 10.0, b"\xFF\xD8\xFF", "jpg", None).unwrap();
        assert!(Package::read(&jpeg).unwrap().text("[Content_Types].xml").unwrap().contains("Extension=\"jpeg\""));
        assert!(add_picture(DECK, 0, 0.0, 0.0, 10.0, 10.0, b"x", "exe", None).is_err());
    }

    #[test]
    fn paste_within_a_deck_and_from_its_earlier_self() {
        let before = texts(SHOWCASE);
        // Copy slide 0, paste after slide 2.
        let (out, at) = insert_slide_from(SHOWCASE, SHOWCASE, 0, 3).unwrap();
        assert_eq!(at, 3);
        let after = texts(&out);
        assert_eq!(after.len(), before.len() + 1);
        assert_eq!(after[3], before[0]);
        assert_eq!(after[..3], before[..]);
        // The layout is the deck's own, not a copy of it.
        let pkg = Package::read(&out).unwrap();
        let src = Package::read(SHOWCASE).unwrap();
        let parts = slide_parts_of(&pkg).unwrap();
        assert_eq!(layout_of(&pkg, &parts[3]), layout_of(&src, &slide_parts_of(&src).unwrap()[0]));
        // Its pictures are the deck's own parts, not copies.
        assert_eq!(pkg.parts.iter().filter(|p| p.name.starts_with("ppt/media/")).count(),
                   src.parts.iter().filter(|p| p.name.starts_with("ppt/media/")).count());
        assert_eq!(pkg.parts.iter().filter(|p| p.name.starts_with("ppt/slideLayouts/") && !p.name.contains("_rels")).count(),
                   src.parts.iter().filter(|p| p.name.starts_with("ppt/slideLayouts/") && !p.name.contains("_rels")).count());
        // Cut slide 1 and paste it first: delete, then paste from the deck as it was.
        let cut = delete_slide(SHOWCASE, 1).unwrap();
        let (moved, _) = insert_slide_from(&cut, SHOWCASE, 1, 0).unwrap();
        assert_eq!(texts(&moved), vec![before[1].clone(), before[0].clone(), before[2].clone()]);
    }

    #[test]
    fn paste_from_another_deck_brings_its_chart() {
        let other: &[u8] = include_bytes!("../../../tests/fixtures/pptx_chart_surface.pptx");
        let (out, at) = insert_slide_from(SHOWCASE, other, 0, 1).unwrap();
        assert_eq!(at, 1);
        assert_eq!(slide_count(&out), slide_count(SHOWCASE) + 1);
        let pkg = Package::read(&out).unwrap();
        let part = &slide_parts_of(&pkg).unwrap()[1];
        let rels = parse_rels(&pkg.text(&rels_of(part)).unwrap());
        for r in &rels {
            if !r.raw.contains("External") {
                assert!(pkg.has(&resolve(part, &r.target)), "{} -> {}", r.rtype, r.target);
            }
        }
        let layout = layout_of(&pkg, part).unwrap();
        assert!(Package::read(SHOWCASE).unwrap().has(&layout));
        assert!(rels.iter().any(|r| r.rtype.ends_with("/chart")));
    }
}
