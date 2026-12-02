// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! A slide's speaker notes, as the presenter view shows them.
//!
//! The notes live in their own part (`ppt/notesSlides/notesSlideN.xml`),
//! reached from the slide's relationships. Of its placeholders only the body
//! holds the notes: the slide image and the slide number are PowerPoint's own
//! furniture. The text comes back plain, one line per paragraph, with line
//! breaks kept.

use quick_xml::events::Event;
use quick_xml::reader::Reader;

use oxidocs_common::archive::OoxmlArchive;
use oxidocs_common::relationships::parse_relationships;
use oxidocs_common::xml_utils::{get_attr, local_name};

const NOTES_SLIDE: &str = "/notesSlide";

/// The notes of the slide at `slide_path`, whose relationships are at
/// `slide_rels_path`; None when it has none or they hold no text.
pub(crate) fn slide_notes(
    archive: &mut OoxmlArchive,
    slide_path: &str,
    slide_rels_path: &str,
) -> Option<String> {
    let rels_xml = archive.try_read_part(slide_rels_path).ok()??;
    let rels = parse_relationships(&rels_xml).ok()?;
    let rel = rels
        .values()
        .filter(|rel| rel.rel_type.ends_with(NOTES_SLIDE))
        .min_by(|a, b| a.id.cmp(&b.id))?;
    let path = resolve(slide_path, &rel.target);
    let xml = archive.try_read_part(&path).ok()??;
    notes_text(&xml)
}

/// The text of a notes part's body placeholder.
pub fn notes_text(xml: &str) -> Option<String> {
    let mut reader = Reader::from_str(xml);
    let mut paragraphs: Vec<String> = Vec::new();
    // Depth of the <p:sp> being read, and whether it is the body placeholder.
    let mut sp_depth: Option<usize> = None;
    let mut is_body = false;
    let mut in_text = false;
    let mut depth = 0usize;
    let mut found_body = false;
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => {
                depth += 1;
                let qualified = e.name().as_ref().to_vec();
                let name = local_name(&qualified);
                match name.as_str() {
                    "sp" if sp_depth.is_none() => {
                        sp_depth = Some(depth);
                        is_body = false;
                    }
                    "p" if is_body && qualified.starts_with(b"a:") => paragraphs.push(String::new()),
                    "t" if is_body => in_text = true,
                    _ => {}
                }
            }
            Ok(Event::Empty(e)) => {
                let qualified = e.name().as_ref().to_vec();
                let name = local_name(&qualified);
                match name.as_str() {
                    "ph" if sp_depth.is_some() => {
                        if get_attr(&e, "type").as_deref() == Some("body") {
                            is_body = true;
                            found_body = true;
                        }
                    }
                    "br" if is_body => {
                        if let Some(last) = paragraphs.last_mut() {
                            last.push('\n');
                        }
                    }
                    "p" if is_body && qualified.starts_with(b"a:") => paragraphs.push(String::new()),
                    _ => {}
                }
            }
            Ok(Event::Text(t)) if in_text => {
                let text = t.unescape().map(|s| s.into_owned()).unwrap_or_default();
                if let Some(last) = paragraphs.last_mut() {
                    last.push_str(&text);
                }
            }
            Ok(Event::End(e)) => {
                let qualified = e.name().as_ref().to_vec();
                let name = local_name(&qualified);
                if name == "t" {
                    in_text = false;
                }
                if name == "sp" && sp_depth == Some(depth) {
                    sp_depth = None;
                    if is_body {
                        // One body placeholder holds the notes.
                        break;
                    }
                }
                depth = depth.saturating_sub(1);
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    if !found_body {
        return None;
    }
    while paragraphs.last().is_some_and(|p| p.trim().is_empty()) {
        paragraphs.pop();
    }
    let text = paragraphs.join("\n");
    (!text.trim().is_empty()).then_some(text)
}

/// A relationship target resolved against the part that holds it.
fn resolve(part: &str, target: &str) -> String {
    if let Some(absolute) = target.strip_prefix('/') {
        return absolute.to_string();
    }
    let mut segments: Vec<&str> = part.split('/').collect();
    segments.pop();
    for piece in target.split('/') {
        match piece {
            ".." => {
                segments.pop();
            }
            "." | "" => {}
            piece => segments.push(piece),
        }
    }
    segments.join("/")
}

#[cfg(test)]
mod tests {
    use super::*;

    const NOTES: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image"/><p:cNvSpPr/><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>
<p:txBody><a:bodyPr/><a:p><a:r><a:t>最初に挨拶</a:t></a:r></a:p><a:p><a:r><a:t>売上は </a:t></a:r><a:r><a:rPr b="1"/><a:t>120%</a:t></a:r><a:br/><a:r><a:t>次の行</a:t></a:r></a:p><a:p/><a:p><a:r><a:t>A &amp; B</a:t></a:r></a:p><a:p/></p:txBody></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="4" name="Number"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" idx="5"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>7</a:t></a:r></a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:notes>"#;

    #[test]
    fn reads_the_body_placeholder_only() {
        assert_eq!(notes_text(NOTES).as_deref(), Some("最初に挨拶\n売上は 120%\n次の行\n\nA & B"));
    }

    #[test]
    fn empty_notes_are_none() {
        let start = NOTES.find("<a:bodyPr/>").unwrap() + "<a:bodyPr/>".len();
        let end = NOTES.find("</p:txBody></p:sp>\n<p:sp>").unwrap();
        let empty = format!("{}<a:p/>{}", &NOTES[..start], &NOTES[end..]);
        assert_eq!(notes_text(&empty), None);
    }

    #[test]
    fn targets_resolve_against_the_slide() {
        assert_eq!(resolve("ppt/slides/slide1.xml", "../notesSlides/notesSlide1.xml"), "ppt/notesSlides/notesSlide1.xml");
        assert_eq!(resolve("ppt/slides/slide1.xml", "/ppt/notesSlides/n.xml"), "ppt/notesSlides/n.xml");
    }
}
