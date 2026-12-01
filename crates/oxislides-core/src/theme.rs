// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Design › Themes and Variants: swap a deck's theme colours and theme fonts.
//!
//! Every slide master names a theme part (`ppt/theme/themeN.xml`), and every
//! `schemeClr` and `+mj-lt` / `+mn-ea` in the deck resolves against it. So
//! changing the look of a whole deck, as PowerPoint's Design tab does, is
//! rewriting the `a:clrScheme` and the `a:fontScheme` of those theme parts and
//! nothing else: the slides keep their own XML, and every other part of the
//! package is copied across as the very bytes it was.
//!
//! The colour schemes are Office's built-in ones (the list under Design ›
//! Variants › Colors), with the values Office writes into a theme part. The
//! font schemes pair a Latin face with a Japanese one, as Office's do.

use std::collections::BTreeSet;
use std::io::{Cursor, Read, Write};

use serde::{Deserialize, Serialize};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::parser::PptxError;

/// A colour scheme: the twelve theme colour slots.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
pub struct ColorScheme {
    pub name: &'static str,
    /// dk1, lt1, dk2, lt2, accent1..accent6, hlink, folHlink, as RRGGBB.
    pub colors: [&'static str; 12],
}

/// A font scheme: the heading (major) and body (minor) faces, Latin and East
/// Asian.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
pub struct FontScheme {
    pub name: &'static str,
    pub major_latin: &'static str,
    pub major_ea: &'static str,
    pub minor_latin: &'static str,
    pub minor_ea: &'static str,
}

/// A theme as the Themes gallery offers it: a colour scheme and a font scheme.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
pub struct ThemePreset {
    pub name: &'static str,
    pub colors: &'static str,
    pub fonts: &'static str,
}

/// What to change: either part may be left as the deck has it.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
pub struct ThemeChoice {
    /// A colour scheme's name from [`COLOR_SCHEMES`].
    #[serde(default)]
    pub colors: Option<String>,
    /// A font scheme's name from [`FONT_SCHEMES`].
    #[serde(default)]
    pub fonts: Option<String>,
}

const SLOTS: [&str; 12] = [
    "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];

/// Office's built-in colour schemes.
pub const COLOR_SCHEMES: &[ColorScheme] = &[
    ColorScheme { name: "Office", colors: ["000000", "FFFFFF", "0E2841", "E8E8E8", "156082", "E97132", "196B24", "0F9ED5", "A02B93", "4EA72E", "467886", "96607D"] },
    ColorScheme { name: "Office 2013 - 2022", colors: ["000000", "FFFFFF", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"] },
    ColorScheme { name: "Office 2007 - 2010", colors: ["000000", "FFFFFF", "1F497D", "EEECE1", "4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646", "0000FF", "800080"] },
    ColorScheme { name: "Grayscale", colors: ["000000", "FFFFFF", "000000", "F8F8F8", "DDDDDD", "B2B2B2", "969696", "808080", "5F5F5F", "4D4D4D", "5F5F5F", "919191"] },
    ColorScheme { name: "Blue Warm", colors: ["000000", "FFFFFF", "242852", "ACCBF9", "4A66AC", "629DD1", "297FD5", "7F8FA9", "5AA2AE", "9D90A0", "9454C3", "3EBBF0"] },
    ColorScheme { name: "Blue", colors: ["000000", "FFFFFF", "17406D", "DBEFF9", "0F6FC6", "009DD9", "0BD0D9", "10CF9B", "7CCA62", "A5C249", "F49100", "85DFD0"] },
    ColorScheme { name: "Blue II", colors: ["000000", "FFFFFF", "335B74", "DFE3E5", "1CADE4", "2683C6", "27CED7", "42BA97", "3E8853", "62A39F", "6B9F25", "B26B02"] },
    ColorScheme { name: "Blue Green", colors: ["000000", "FFFFFF", "373545", "CEDBE6", "3494BA", "58B6C0", "75BDA7", "7A8C8E", "84ACB6", "2683C6", "6B9F25", "9F6715"] },
    ColorScheme { name: "Green", colors: ["000000", "FFFFFF", "455F51", "E3DED1", "549E39", "8AB833", "C0CF3A", "029676", "4AB5C4", "0989B1", "6B9F25", "BA6906"] },
    ColorScheme { name: "Yellow", colors: ["000000", "FFFFFF", "39302A", "E5DEDB", "FFCA08", "F8931D", "CE8D3E", "EC7016", "E64823", "9C6A6A", "2998E3", "7F723D"] },
    ColorScheme { name: "Orange", colors: ["000000", "FFFFFF", "637052", "CCDDEA", "E48312", "BD582C", "865640", "9B8357", "C2BC80", "94A088", "2998E3", "8C8C8C"] },
    ColorScheme { name: "Orange Red", colors: ["000000", "FFFFFF", "696464", "E9E5DC", "D34817", "9B2D1F", "A28E6A", "956251", "918485", "855D5D", "CC9900", "96A9A9"] },
    ColorScheme { name: "Red Orange", colors: ["000000", "FFFFFF", "505046", "EEECE1", "E84C22", "FFBD47", "B64926", "FF8427", "CC9900", "B22600", "CC9900", "666699"] },
    ColorScheme { name: "Red", colors: ["000000", "FFFFFF", "323232", "E5C243", "A5300F", "D55816", "E19825", "B19C7D", "7F5F52", "B27D49", "6B9F25", "B26B02"] },
    ColorScheme { name: "Red Violet", colors: ["000000", "FFFFFF", "454551", "D8D9DC", "E32D91", "C830CC", "4EA6DC", "4775E7", "8971E1", "D54773", "6B9F25", "8C8C8C"] },
    ColorScheme { name: "Violet", colors: ["000000", "FFFFFF", "373545", "DCD8DC", "AD84C6", "8784C7", "5D739A", "6997AF", "84ACB6", "6F8183", "69A020", "8C8C8C"] },
    ColorScheme { name: "Violet II", colors: ["000000", "FFFFFF", "632E62", "EAE5EB", "92278F", "9B57D3", "755DD9", "665EB8", "45A5ED", "5982DB", "0066FF", "666699"] },
    ColorScheme { name: "Median", colors: ["000000", "FFFFFF", "775F55", "EBDDC3", "94B6D2", "DD8047", "A5AB81", "D8B25C", "7BA79D", "968C8C", "F7B615", "704404"] },
    ColorScheme { name: "Paper", colors: ["000000", "FFFFFF", "444D26", "FEFAC9", "A5B592", "F3A447", "E7BC29", "D092A7", "9C85C0", "809EC2", "8E58B6", "7F6F6F"] },
    ColorScheme { name: "Marquee", colors: ["000000", "FFFFFF", "5E5E5E", "DDDDDD", "418AB3", "A6B727", "F69200", "838383", "FEC306", "DF5327", "F59E00", "B2B2B2"] },
    ColorScheme { name: "Slipstream", colors: ["000000", "FFFFFF", "212745", "B4DCFA", "4E67C8", "5ECCF3", "A7EA52", "5DCEAF", "FF8021", "F14124", "56C7AA", "59A8D1"] },
    ColorScheme { name: "Aspect", colors: ["000000", "FFFFFF", "323232", "E3DED1", "F07F09", "9F2936", "1B587C", "4E8542", "604878", "C19859", "6B9F25", "B26B02"] },
];

/// Font schemes: Latin and Japanese faces for headings and body text.
pub const FONT_SCHEMES: &[FontScheme] = &[
    FontScheme { name: "Office", major_latin: "Aptos Display", major_ea: "游ゴシック Light", minor_latin: "Aptos", minor_ea: "游ゴシック" },
    FontScheme { name: "Office 2013 - 2022", major_latin: "Calibri Light", major_ea: "游ゴシック Light", minor_latin: "Calibri", minor_ea: "游ゴシック" },
    FontScheme { name: "Office 2007 - 2010", major_latin: "Calibri", major_ea: "ＭＳ Ｐゴシック", minor_latin: "Calibri", minor_ea: "ＭＳ Ｐゴシック" },
    FontScheme { name: "Arial", major_latin: "Arial", major_ea: "ＭＳ Ｐゴシック", minor_latin: "Arial", minor_ea: "ＭＳ Ｐゴシック" },
    FontScheme { name: "Meiryo", major_latin: "Segoe UI", major_ea: "メイリオ", minor_latin: "Segoe UI", minor_ea: "メイリオ" },
    FontScheme { name: "Century Gothic", major_latin: "Century Gothic", major_ea: "游ゴシック", minor_latin: "Century Gothic", minor_ea: "游ゴシック" },
    FontScheme { name: "Yu Mincho", major_latin: "Georgia", major_ea: "游明朝 Demibold", minor_latin: "Georgia", minor_ea: "游明朝" },
    FontScheme { name: "Times New Roman", major_latin: "Times New Roman", major_ea: "ＭＳ Ｐ明朝", minor_latin: "Times New Roman", minor_ea: "ＭＳ Ｐ明朝" },
];

/// The Themes gallery: colours and fonts that go together.
pub const THEME_PRESETS: &[ThemePreset] = &[
    ThemePreset { name: "Office", colors: "Office", fonts: "Office" },
    ThemePreset { name: "Office 2013 - 2022", colors: "Office 2013 - 2022", fonts: "Office 2013 - 2022" },
    ThemePreset { name: "Office 2007 - 2010", colors: "Office 2007 - 2010", fonts: "Office 2007 - 2010" },
    ThemePreset { name: "Slipstream", colors: "Slipstream", fonts: "Century Gothic" },
    ThemePreset { name: "Marquee", colors: "Marquee", fonts: "Meiryo" },
    ThemePreset { name: "Median", colors: "Median", fonts: "Yu Mincho" },
    ThemePreset { name: "Paper", colors: "Paper", fonts: "Times New Roman" },
    ThemePreset { name: "Aspect", colors: "Aspect", fonts: "Arial" },
];

pub fn color_scheme(name: &str) -> Option<&'static ColorScheme> {
    COLOR_SCHEMES.iter().find(|s| s.name.eq_ignore_ascii_case(name))
}

pub fn font_scheme(name: &str) -> Option<&'static FontScheme> {
    FONT_SCHEMES.iter().find(|s| s.name.eq_ignore_ascii_case(name))
}

/// Rewrite the theme of every slide master to `choice`. Every other part of the
/// package, and the theme parts' other XML, stays byte for byte as it was.
pub fn set_theme(data: &[u8], choice: &ThemeChoice) -> Result<Vec<u8>, PptxError> {
    let colors = match choice.colors.as_deref() {
        Some(name) => Some(color_scheme(name).ok_or_else(|| PptxError::InvalidData(format!("no colour scheme named {name}")))?),
        None => None,
    };
    let fonts = match choice.fonts.as_deref() {
        Some(name) => Some(font_scheme(name).ok_or_else(|| PptxError::InvalidData(format!("no font scheme named {name}")))?),
        None => None,
    };
    if colors.is_none() && fonts.is_none() {
        return Ok(data.to_vec());
    }

    let mut archive = ZipArchive::new(Cursor::new(data)).map_err(|e| PptxError::InvalidData(e.to_string()))?;
    let themes = master_themes(&mut archive)?;
    if themes.is_empty() {
        return Err(PptxError::InvalidData("the presentation's slide masters name no theme".into()));
    }

    let mut output = Vec::new();
    {
        let mut writer = ZipWriter::new(Cursor::new(&mut output));
        for i in 0..archive.len() {
            let name = archive.by_index_raw(i).map_err(zip_error)?.name().to_string();
            if themes.contains(&name) {
                let mut entry = archive.by_index(i).map_err(zip_error)?;
                let mut xml = String::new();
                entry.read_to_string(&mut xml).map_err(|e| PptxError::InvalidData(e.to_string()))?;
                let mut patched = xml;
                if let Some(scheme) = colors {
                    patched = replace_color_scheme(&patched, scheme)?;
                }
                if let Some(scheme) = fonts {
                    patched = replace_font_scheme(&patched, scheme)?;
                }
                let options = SimpleFileOptions::default().compression_method(entry.compression());
                drop(entry);
                writer.start_file(&name, options).map_err(zip_error)?;
                writer.write_all(patched.as_bytes()).map_err(|e| PptxError::InvalidData(e.to_string()))?;
            } else {
                let entry = archive.by_index_raw(i).map_err(zip_error)?;
                writer.raw_copy_file(entry).map_err(zip_error)?;
            }
        }
        writer.finish().map_err(zip_error)?;
    }
    Ok(output)
}

fn zip_error(e: zip::result::ZipError) -> PptxError {
    PptxError::InvalidData(e.to_string())
}

/// The theme parts the slide masters point at, as package paths.
fn master_themes(archive: &mut ZipArchive<Cursor<&[u8]>>) -> Result<BTreeSet<String>, PptxError> {
    let rels: Vec<String> = archive
        .file_names()
        .filter(|n| n.starts_with("ppt/slideMasters/_rels/") && n.ends_with(".rels"))
        .map(str::to_string)
        .collect();
    let mut themes = BTreeSet::new();
    for path in rels {
        let mut xml = String::new();
        archive
            .by_name(&path)
            .map_err(zip_error)?
            .read_to_string(&mut xml)
            .map_err(|e| PptxError::InvalidData(e.to_string()))?;
        let rels = oxidocs_common::relationships::parse_relationships(&xml)?;
        for rel in rels.values() {
            if rel.rel_type.ends_with("/theme") && rel.target_mode.as_deref() != Some("External") {
                themes.insert(resolve("ppt/slideMasters/", &rel.target));
            }
        }
    }
    Ok(themes)
}

/// A relationship target against the folder of the part that names it.
fn resolve(base_dir: &str, target: &str) -> String {
    if let Some(absolute) = target.strip_prefix('/') {
        return absolute.to_string();
    }
    let mut parts: Vec<&str> = base_dir.split('/').filter(|p| !p.is_empty()).collect();
    for piece in target.split('/') {
        match piece {
            ".." => {
                parts.pop();
            }
            "." | "" => {}
            p => parts.push(p),
        }
    }
    parts.join("/")
}

/// Where the element `local` starts (its `<`) and ends (after its closing
/// tag), searching from `from`, with the prefix the part writes it with.
fn find_element(xml: &str, local: &str, from: usize) -> Option<(usize, usize, String)> {
    let mut at = from;
    loop {
        let found = xml[at..].find(local)? + at;
        let open = xml[..found].rfind('<')?;
        // Between the `<` and the name: nothing, or a prefix and its colon.
        let before = &xml[open + 1..found];
        let prefix_ok = before.is_empty()
            || (before.ends_with(':')
                && !before.contains(|c: char| c.is_whitespace() || matches!(c, '/' | '>' | '"' | '=')));
        let after = xml[found + local.len()..].chars().next()?;
        if prefix_ok && matches!(after, ' ' | '>' | '/' | '\t' | '\r' | '\n') {
            let prefix = before.to_string();
            let tag_end = xml[found..].find('>')? + found;
            if xml[..tag_end].ends_with('/') {
                return Some((open, tag_end + 1, prefix));
            }
            let close = format!("</{prefix}{local}>");
            let end = xml[tag_end..].find(&close)? + tag_end + close.len();
            return Some((open, end, prefix));
        }
        at = found + local.len();
    }
}

fn escape(text: &str) -> String {
    text.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

/// Swap the theme's own colour scheme: the first `clrScheme`, the one in
/// `themeElements`. The alternatives in `extraClrSchemeLst` come after it and
/// are left alone.
fn replace_color_scheme(xml: &str, scheme: &ColorScheme) -> Result<String, PptxError> {
    let (start, end, p) = find_element(xml, "clrScheme", 0)
        .ok_or_else(|| PptxError::InvalidData("the theme has no colour scheme".into()))?;
    let mut out = format!("<{p}clrScheme name=\"{}\">", escape(scheme.name));
    for (slot, hex) in SLOTS.iter().zip(scheme.colors.iter()) {
        let colour = match (*slot, *hex) {
            ("dk1", "000000") => format!("<{p}sysClr val=\"windowText\" lastClr=\"000000\"/>"),
            ("lt1", "FFFFFF") => format!("<{p}sysClr val=\"window\" lastClr=\"FFFFFF\"/>"),
            _ => format!("<{p}srgbClr val=\"{hex}\"/>"),
        };
        out.push_str(&format!("<{p}{slot}>{colour}</{p}{slot}>"));
    }
    out.push_str(&format!("</{p}clrScheme>"));
    Ok(format!("{}{}{}", &xml[..start], out, &xml[end..]))
}

/// Swap the heading and body faces of the theme's font scheme, Latin and East
/// Asian, and the Japanese script face Office reads when the East Asian face is
/// left empty. Other scripts' faces stay.
fn replace_font_scheme(xml: &str, scheme: &FontScheme) -> Result<String, PptxError> {
    let (start, end, p) = find_element(xml, "fontScheme", 0)
        .ok_or_else(|| PptxError::InvalidData("the theme has no font scheme".into()))?;
    let mut block = xml[start..end].to_string();
    // The scheme's own name.
    if let Some(tag_end) = block.find('>') {
        let tag = &block[..tag_end];
        let renamed = match tag.find(" name=\"") {
            Some(at) => {
                let value_start = at + 7;
                let value_end = tag[value_start..].find('"').map(|e| e + value_start).unwrap_or(tag.len());
                format!("{}{}{}", &tag[..value_start], escape(scheme.name), &tag[value_end..])
            }
            None => format!("{} name=\"{}\"", tag, escape(scheme.name)),
        };
        block = format!("{}{}", renamed, &block[tag_end..]);
    }
    for (group, latin, ea) in [
        ("majorFont", scheme.major_latin, scheme.major_ea),
        ("minorFont", scheme.minor_latin, scheme.minor_ea),
    ] {
        let Some((g_start, g_end, _)) = find_element(&block, group, 0) else { continue };
        let mut inner = block[g_start..g_end].to_string();
        inner = set_face(&inner, &p, "latin", latin);
        inner = set_face(&inner, &p, "ea", ea);
        inner = set_script_face(&inner, "Jpan", ea);
        block = format!("{}{}{}", &block[..g_start], inner, &block[g_end..]);
    }
    Ok(format!("{}{}{}", &xml[..start], block, &xml[end..]))
}

/// Replace the `<p:{local} …/>` face element with one naming `face`; panose
/// and charset described the old face, so they go with it.
fn set_face(xml: &str, p: &str, local: &str, face: &str) -> String {
    let new = format!("<{p}{local} typeface=\"{}\"/>", escape(face));
    match find_element(xml, local, 0) {
        Some((start, end, _)) => format!("{}{}{}", &xml[..start], new, &xml[end..]),
        None => {
            // No such element: put it after the group's start tag.
            match xml.find('>') {
                Some(at) => format!("{}{}{}", &xml[..=at], new, &xml[at + 1..]),
                None => xml.to_string(),
            }
        }
    }
}

/// Point a supplemental `<a:font script="…" typeface="…"/>` at `face`.
fn set_script_face(xml: &str, script: &str, face: &str) -> String {
    let marker = format!("script=\"{script}\"");
    let Some(at) = xml.find(&marker) else { return xml.to_string() };
    let open = xml[..at].rfind('<').unwrap_or(at);
    let close = xml[at..].find('>').map(|e| e + at).unwrap_or(xml.len());
    let tag = &xml[open..close];
    let Some(tf) = tag.find("typeface=\"") else { return xml.to_string() };
    let value_start = open + tf + 10;
    let value_end = xml[value_start..].find('"').map(|e| e + value_start).unwrap_or(value_start);
    format!("{}{}{}", &xml[..value_start], escape(face), &xml[value_end..])
}

#[cfg(test)]
mod tests {
    use super::*;

    const THEME: &str = concat!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
        r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>"#,
        r#"<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>"#,
        r#"<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>"#,
        r#"<a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>"#,
        r#"<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>"#,
        r#"<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>"#,
        r#"<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light" panose="020F0302020204030204"/><a:ea typeface=""/><a:cs typeface=""/>"#,
        r#"<a:font script="Jpan" typeface="游ゴシック Light"/><a:font script="Hang" typeface="맑은 고딕"/></a:majorFont>"#,
        r#"<a:minorFont><a:latin typeface="Calibri" panose="020F0502020204030204"/><a:ea typeface=""/><a:cs typeface=""/>"#,
        r#"<a:font script="Jpan" typeface="游ゴシック"/></a:minorFont></a:fontScheme>"#,
        r#"<a:fmtScheme name="Office"><a:fillStyleLst/></a:fmtScheme></a:themeElements>"#,
        r#"<a:extraClrSchemeLst><a:extraClrScheme><a:clrScheme name="Alt"><a:dk1><a:srgbClr val="111111"/></a:dk1></a:clrScheme></a:extraClrScheme></a:extraClrSchemeLst>"#,
        r#"</a:theme>"#
    );

    fn package(parts: &[(&str, &str)]) -> Vec<u8> {
        let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
        for (name, body) in parts {
            zip.start_file(*name, SimpleFileOptions::default()).unwrap();
            zip.write_all(body.as_bytes()).unwrap();
        }
        zip.finish().unwrap().into_inner()
    }

    fn read(data: &[u8], name: &str) -> Vec<u8> {
        let mut archive = ZipArchive::new(Cursor::new(data)).unwrap();
        let mut out = Vec::new();
        archive.by_name(name).unwrap().read_to_end(&mut out).unwrap();
        out
    }

    const MASTER_RELS: &str = concat!(
        r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>"#,
        r#"</Relationships>"#
    );

    #[test]
    fn colours_are_replaced_and_alternatives_kept() {
        let xml = replace_color_scheme(THEME, color_scheme("Green").unwrap()).unwrap();
        assert!(xml.contains(r#"<a:clrScheme name="Green"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>"#));
        assert!(xml.contains(r#"<a:accent1><a:srgbClr val="549E39"/></a:accent1>"#));
        assert!(!xml.contains("4472C4"));
        assert!(xml.contains(r#"<a:clrScheme name="Alt"><a:dk1><a:srgbClr val="111111"/>"#));
        assert!(xml.contains(r#"<a:fontScheme name="Office">"#));
    }

    #[test]
    fn fonts_are_replaced_for_latin_east_asian_and_japanese_script() {
        let xml = replace_font_scheme(THEME, font_scheme("Meiryo").unwrap()).unwrap();
        assert!(xml.contains(r#"<a:fontScheme name="Meiryo"><a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface="メイリオ"/><a:cs typeface=""/><a:font script="Jpan" typeface="メイリオ"/><a:font script="Hang" typeface="맑은 고딕"/>"#), "{xml}");
        assert!(xml.contains(r#"<a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface="メイリオ"/>"#));
        assert!(xml.contains(r#"<a:clrScheme name="Office">"#));
    }

    #[test]
    fn only_the_master_theme_changes_and_every_other_part_is_untouched() {
        let notes_theme = THEME.replace("Office Theme", "Notes Theme");
        let slide = r#"<p:sld xmlns:p="p"><p:cSld/></p:sld>"#;
        let data = package(&[
            ("ppt/slideMasters/_rels/slideMaster1.xml.rels", MASTER_RELS),
            ("ppt/theme/theme1.xml", THEME),
            ("ppt/theme/theme2.xml", &notes_theme),
            ("ppt/slides/slide1.xml", slide),
        ]);
        let choice = ThemeChoice { colors: Some("Red".into()), fonts: Some("Arial".into()) };
        let out = set_theme(&data, &choice).unwrap();
        let theme = String::from_utf8(read(&out, "ppt/theme/theme1.xml")).unwrap();
        assert!(theme.contains(r#"<a:clrScheme name="Red">"#));
        assert!(theme.contains(r#"<a:latin typeface="Arial"/>"#));
        assert_eq!(read(&out, "ppt/theme/theme2.xml"), notes_theme.as_bytes());
        assert_eq!(read(&out, "ppt/slides/slide1.xml"), slide.as_bytes());
        assert_eq!(read(&out, "ppt/slideMasters/_rels/slideMaster1.xml.rels"), MASTER_RELS.as_bytes());
    }

    #[test]
    fn nothing_chosen_gives_the_same_bytes_and_unknown_names_fail() {
        let data = package(&[("ppt/slideMasters/_rels/slideMaster1.xml.rels", MASTER_RELS), ("ppt/theme/theme1.xml", THEME)]);
        assert_eq!(set_theme(&data, &ThemeChoice::default()).unwrap(), data);
        assert!(set_theme(&data, &ThemeChoice { colors: Some("Plaid".into()), fonts: None }).is_err());
    }

    #[test]
    fn a_real_deck_reads_back_with_the_new_theme() {
        let data = include_bytes!("../../../docs/showcase.pptx");
        let before = crate::parse_pptx(data).unwrap();
        assert_eq!(before.theme_colors.get("accent1").map(String::as_str), Some("4F81BD"));
        let choice = ThemeChoice { colors: Some("Green".into()), fonts: Some("Meiryo".into()) };
        let out = set_theme(data, &choice).unwrap();
        let after = crate::parse_pptx(&out).unwrap();
        assert_eq!(after.theme_colors.get("accent1").map(String::as_str), Some("549E39"));
        assert_eq!(after.theme_colors.get("dk2").map(String::as_str), Some("455F51"));
        assert_eq!(after.slides.len(), before.slides.len());
        assert_eq!(after.minor_font, "Segoe UI");
        // A second change starts from the first one's output.
        let again = set_theme(&out, &ThemeChoice { colors: Some("Office".into()), fonts: None }).unwrap();
        assert_eq!(crate::parse_pptx(&again).unwrap().theme_colors.get("accent1").map(String::as_str), Some("156082"));
    }

    #[test]
    fn every_preset_names_schemes_that_exist() {
        for preset in THEME_PRESETS {
            assert!(color_scheme(preset.colors).is_some(), "{}", preset.name);
            assert!(font_scheme(preset.fonts).is_some(), "{}", preset.name);
        }
        for scheme in COLOR_SCHEMES {
            assert!(scheme.colors.iter().all(|c| c.len() == 6 && u32::from_str_radix(c, 16).is_ok()), "{}", scheme.name);
        }
    }
}
