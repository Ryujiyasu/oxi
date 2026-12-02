// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! A slide's transition: how it comes onto the screen in a slide show.
//!
//! The transition is a child of `p:sld`, after `p:clrMapOvr` and before
//! `p:timing`. PowerPoint 2010 and later write it twice inside
//! `mc:AlternateContent`: the `mc:Choice` (Requires="p14") carries the exact
//! duration (`p14:dur`) and, for the newer effects (Vortex, Ripple, ...), a
//! `p14:` element; the `mc:Fallback` carries a plain ECMA transition an older
//! reader can play. The Choice is read when its effect is one this module
//! knows; otherwise the Fallback is, still with the Choice's duration.
//!
//! Effects are reduced to the handful a slide show draws (`KINDS`); the rest
//! map to the nearest of them, and anything with no near one is `other`,
//! which a player draws as a fade. `source` keeps the element's own name
//! whenever it was mapped, so nothing about the file is guessed at silently.
//!
//! Writing replaces only that one element of the slide XML: everything else
//! in the part stays byte for byte as it was.

use quick_xml::events::Event;
use quick_xml::reader::Reader;
use serde::{Deserialize, Serialize};

use oxidocs_common::xml_utils::{local_name, xml_byte_position};

/// The effects a slide show draws. `none` is a transition element with no
/// effect, which still carries the advance settings.
pub const KINDS: &[&str] = &[
    "none", "cut", "fade", "push", "wipe", "split", "cover", "pull", "randomBar", "zoom", "dissolve",
];

/// PowerPoint's three speeds, in milliseconds: `fast` is the file format's
/// default when a transition states none.
const FAST_MS: u32 = 500;
const MED_MS: u32 = 750;
const SLOW_MS: u32 = 1000;

const NS_MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const NS_P14: &str = "http://schemas.microsoft.com/office/powerpoint/2010/main";

/// How a slide comes onto the screen.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SlideTransition {
    /// One of `KINDS`, or `other` for an effect with no near equivalent.
    pub kind: String,
    /// The effect option, in the file's own terms: the direction of motion
    /// (`l` `r` `u` `d`, and `lu` `ru` `ld` `rd` for Cover and Uncover) for
    /// Push, Wipe, Cover and Uncover; `in` or `out` for Zoom; `horz` or
    /// `vert` for Random Bars; `horz-out`, `horz-in`, `vert-out` or `vert-in`
    /// for Split.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub direction: Option<String>,
    /// Fade (or Cut) through black rather than straight across.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub through_black: bool,
    /// How long the effect takes.
    #[serde(default = "default_duration")]
    pub duration_ms: u32,
    /// A click (or key) moves on from this slide. PowerPoint's default.
    #[serde(default = "yes")]
    pub advance_on_click: bool,
    /// Move on by itself this long after the slide is shown.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub advance_after_ms: Option<u32>,
    /// The file's own effect name when it is not `kind` itself (`vortex`,
    /// `blinds`, `morph`, ...).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source: Option<String>,
}

fn default_duration() -> u32 {
    FAST_MS
}

fn yes() -> bool {
    true
}

impl SlideTransition {
    /// A transition of `kind` with PowerPoint's defaults.
    pub fn new(kind: &str) -> Self {
        Self {
            kind: kind.to_string(),
            direction: None,
            through_black: false,
            duration_ms: FAST_MS,
            advance_on_click: true,
            advance_after_ms: None,
            source: None,
        }
    }
}

/// The transition `slide_xml` declares, if any.
pub fn slide_transition(slide_xml: &str) -> Option<SlideTransition> {
    let (start, end) = transition_span(slide_xml)?;
    let element = &slide_xml[start..end];
    if local_name_of(element) == "AlternateContent" {
        from_alternate_content(element)
    } else {
        parse_transition(element).map(|(t, _)| t)
    }
}

/// `slide_xml` with its transition replaced by `transition`, or removed when
/// it is None. Nothing else in the part changes.
pub fn with_transition(slide_xml: &str, transition: Option<&SlideTransition>) -> String {
    let (head, tail) = match transition_span(slide_xml) {
        Some((s, e)) => (&slide_xml[..s], &slide_xml[e..]),
        None => {
            let at = insertion_point(slide_xml);
            (&slide_xml[..at], &slide_xml[at..])
        }
    };
    let prefix = root_prefix(slide_xml);
    let new = transition.map(|t| transition_xml(t, &prefix)).unwrap_or_default();
    format!("{head}{new}{tail}")
}

/// The XML a transition is written as, under the slide's own prefix for the
/// PresentationML namespace (`p` in every file PowerPoint writes).
pub fn transition_xml(t: &SlideTransition, p: &str) -> String {
    let speed = if t.duration_ms <= FAST_MS {
        "fast"
    } else if t.duration_ms <= MED_MS {
        "med"
    } else {
        "slow"
    };
    let mut attrs = String::new();
    // `fast` is the default; PowerPoint still writes it, and so does this.
    attrs.push_str(&format!(" spd=\"{speed}\""));
    if !t.advance_on_click {
        attrs.push_str(" advClick=\"0\"");
    }
    if let Some(after) = t.advance_after_ms {
        attrs.push_str(&format!(" advTm=\"{after}\""));
    }
    let effect = effect_xml(t, p);
    let element = |extra: &str| {
        if effect.is_empty() {
            format!("<{p}:transition{attrs}{extra}/>")
        } else {
            format!("<{p}:transition{attrs}{extra}>{effect}</{p}:transition>")
        }
    };
    let exact = matches!(t.duration_ms, FAST_MS | MED_MS | SLOW_MS);
    if exact {
        element("")
    } else {
        // A duration between the three speeds needs PowerPoint 2010's
        // p14:dur, which a reader without p14 skips for the Fallback.
        format!(
            "<mc:AlternateContent xmlns:mc=\"{NS_MC}\"><mc:Choice xmlns:p14=\"{NS_P14}\" Requires=\"p14\">{}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>",
            element(&format!(" p14:dur=\"{}\"", t.duration_ms)),
            element("")
        )
    }
}

fn effect_xml(t: &SlideTransition, p: &str) -> String {
    let dir = t.direction.as_deref();
    let black = if t.through_black { " thruBlk=\"1\"" } else { "" };
    let with_dir = |name: &str, default: &str| {
        let d = dir.unwrap_or(default);
        if d == default {
            format!("<{p}:{name}/>")
        } else {
            format!("<{p}:{name} dir=\"{d}\"/>")
        }
    };
    match t.kind.as_str() {
        "none" => String::new(),
        "cut" => format!("<{p}:cut{black}/>"),
        "fade" | "other" => format!("<{p}:fade{black}/>"),
        "push" => with_dir("push", "l"),
        "wipe" => with_dir("wipe", "l"),
        "cover" => with_dir("cover", "l"),
        "pull" => with_dir("pull", "l"),
        "zoom" => with_dir("zoom", "out"),
        "randomBar" => with_dir("randomBar", "horz"),
        "dissolve" => format!("<{p}:dissolve/>"),
        "split" => {
            let (orient, d) = dir.and_then(|d| d.split_once('-')).unwrap_or(("horz", "out"));
            let mut a = String::new();
            if orient != "horz" {
                a.push_str(&format!(" orient=\"{orient}\""));
            }
            if d != "out" {
                a.push_str(&format!(" dir=\"{d}\""));
            }
            format!("<{p}:split{a}/>")
        }
        _ => format!("<{p}:fade/>"),
    }
}

/// The byte span of the slide's transition: a top-level `p:transition`, or a
/// top-level `mc:AlternateContent` holding one.
fn transition_span(xml: &str) -> Option<(usize, usize)> {
    root_children(xml).into_iter().find_map(|(name, s, e)| match name.as_str() {
        "transition" => Some((s, e)),
        "AlternateContent" if xml[s..e].contains(":transition") || xml[s..e].contains("<transition") => {
            Some((s, e))
        }
        _ => None,
    })
}

/// Where a new transition goes: before `p:timing` or `p:extLst`, or at the
/// end of the slide.
fn insertion_point(xml: &str) -> usize {
    let children = root_children(xml);
    if let Some((_, s, _)) = children.iter().find(|(n, _, _)| n == "timing" || n == "extLst") {
        return *s;
    }
    // Before the root's closing tag.
    xml.rfind("</").unwrap_or(xml.len())
}

/// The root element's prefix (`p` for `<p:sld>`).
fn root_prefix(xml: &str) -> String {
    let mut reader = Reader::from_str(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                let name = String::from_utf8_lossy(e.name().as_ref()).into_owned();
                return name.split_once(':').map(|(p, _)| p.to_string()).unwrap_or_else(|| "p".into());
            }
            Ok(Event::Eof) | Err(_) => return "p".into(),
            _ => {}
        }
    }
}

/// The root element's children: local name and byte span.
fn root_children(xml: &str) -> Vec<(String, usize, usize)> {
    let mut reader = Reader::from_str(xml);
    let mut out = Vec::new();
    let mut depth = 0usize;
    let mut open: Option<(String, usize)> = None;
    loop {
        let before = xml_byte_position(xml, reader.buffer_position());
        let event = match reader.read_event() {
            Ok(e) => e,
            Err(_) => break,
        };
        let after = xml_byte_position(xml, reader.buffer_position());
        match event {
            Event::Start(e) => {
                if depth == 1 {
                    open = Some((local_name(e.name().as_ref()), before));
                }
                depth += 1;
            }
            Event::Empty(e) => {
                if depth == 1 {
                    out.push((local_name(e.name().as_ref()), before, after));
                }
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 1 {
                    if let Some((name, start)) = open.take() {
                        out.push((name, start, after));
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    out
}

fn local_name_of(element: &str) -> String {
    let mut reader = Reader::from_str(element);
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => return local_name(e.name().as_ref()),
            Ok(Event::Eof) | Err(_) => return String::new(),
            _ => {}
        }
    }
}

/// The transition an `mc:AlternateContent` stands for: the first Choice whose
/// effect is known, else the Fallback with the Choice's duration.
fn from_alternate_content(element: &str) -> Option<SlideTransition> {
    let mut choices: Vec<(SlideTransition, Option<u32>)> = Vec::new();
    let mut fallback: Option<(SlideTransition, Option<u32>)> = None;
    for (name, s, e) in root_children(element) {
        let inner = &element[s..e];
        let Some((ts, te)) = root_children(inner).into_iter().find(|(n, _, _)| n == "transition").map(|(_, s, e)| (s, e))
        else {
            continue;
        };
        let Some(parsed) = parse_transition(&inner[ts..te]) else { continue };
        match name.as_str() {
            "Choice" => choices.push(parsed),
            "Fallback" => fallback = Some(parsed),
            _ => {}
        }
    }
    let duration = choices.iter().find_map(|(_, d)| *d);
    if let Some((t, _)) = choices.iter().find(|(t, _)| t.kind != "other") {
        return Some(t.clone());
    }
    if let Some((mut t, own)) = fallback {
        if own.is_none() {
            if let Some(d) = duration {
                t.duration_ms = d;
            }
        }
        if t.source.is_none() {
            // Say which effect the file really asked for.
            t.source = choices.first().and_then(|(c, _)| c.source.clone());
        }
        return Some(t);
    }
    choices.into_iter().next().map(|(t, _)| t)
}

/// One `p:transition` element: the transition, and its `p14:dur` if stated.
fn parse_transition(element: &str) -> Option<(SlideTransition, Option<u32>)> {
    let mut reader = Reader::from_str(element);
    let mut t = SlideTransition::new("none");
    let mut dur: Option<u32> = None;
    let mut depth = 0usize;
    let mut seen_root = false;
    loop {
        let event = reader.read_event().ok()?;
        let (e, is_start) = match event {
            Event::Start(e) => (e, true),
            Event::Empty(e) => (e, false),
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let attrs: Vec<(String, String)> = e
            .attributes()
            .flatten()
            .map(|a| {
                (
                    String::from_utf8_lossy(a.key.as_ref()).into_owned(),
                    a.unescape_value().map(|v| v.into_owned()).unwrap_or_default(),
                )
            })
            .collect();
        let get = |name: &str| {
            attrs
                .iter()
                .find(|(k, _)| k == name || k.rsplit(':').next() == Some(name))
                .map(|(_, v)| v.clone())
        };
        if !seen_root {
            seen_root = true;
            let spd = get("spd");
            t.duration_ms = match spd.as_deref() {
                Some("slow") => SLOW_MS,
                Some("med") => MED_MS,
                _ => FAST_MS,
            };
            if let Some(d) = get("dur").and_then(|v| v.parse::<u32>().ok()) {
                dur = Some(d);
                t.duration_ms = d;
            }
            t.advance_on_click = !matches!(get("advClick").as_deref(), Some("0") | Some("false"));
            t.advance_after_ms = get("advTm").and_then(|v| v.parse().ok());
            if is_start {
                depth = 1;
                continue;
            }
            break;
        }
        if depth == 1 && t.kind == "none" {
            let name = local_name(e.name().as_ref());
            if !matches!(name.as_str(), "sndAc" | "extLst") {
                apply_effect(&mut t, &name, &get);
            }
        }
        if is_start {
            depth += 1;
        }
    }
    seen_root.then_some((t, dur))
}

/// Read an effect element into `t`.
fn apply_effect(t: &mut SlideTransition, name: &str, get: &dyn Fn(&str) -> Option<String>) {
    let black = matches!(get("thruBlk").as_deref(), Some("1") | Some("true"));
    let dir = get("dir");
    let mut set = |kind: &str, direction: Option<String>| {
        t.kind = kind.to_string();
        t.direction = direction;
        if kind != name {
            t.source = Some(name.to_string());
        }
    };
    match name {
        "fade" | "cut" => {
            set(name, None);
            t.through_black = black;
        }
        "push" | "wipe" | "cover" | "pull" => set(name, Some(dir.unwrap_or_else(|| "l".into()))),
        "zoom" => set("zoom", Some(dir.unwrap_or_else(|| "out".into()))),
        "randomBar" => set("randomBar", Some(dir.unwrap_or_else(|| "horz".into()))),
        "dissolve" => set("dissolve", None),
        "split" => {
            let orient = get("orient").unwrap_or_else(|| "horz".into());
            set("split", Some(format!("{orient}-{}", dir.unwrap_or_else(|| "out".into()))));
        }
        // Bars across the slide, like Random Bars.
        "blinds" => set("randomBar", Some(dir.unwrap_or_else(|| "horz".into()))),
        // Small squares or dots: a dissolve.
        "checker" | "glitter" | "shred" => set("dissolve", None),
        // A diagonal wipe: the first of its two directions.
        "strips" => set("wipe", Some(dir.unwrap_or_else(|| "lu".into())[..1].to_string())),
        // Shapes opening from the centre: a zoom out.
        "circle" | "diamond" | "plus" | "newsflash" => set("zoom", Some("out".into())),
        // Doors and windows open from the middle: a split outwards.
        "doors" | "window" => {
            let orient = if dir.as_deref() == Some("horz") { "horz" } else { "vert" };
            set("split", Some(format!("{orient}-out")));
        }
        // The slide carried along: a push.
        "pan" | "ferris" | "gallery" | "conveyor" => {
            set("push", Some(dir.map(|d| d[..1].to_string()).unwrap_or_else(|| "l".into())))
        }
        "warp" | "flythrough" => set("zoom", Some(dir.unwrap_or_else(|| "in".into()))),
        "flash" | "morph" => set("fade", None),
        "reveal" => {
            set("fade", None);
            t.through_black = black;
        }
        // Vortex, Ripple, Honeycomb and the like: drawn as a fade.
        _ => set("other", None),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const SLD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>TRANSITION<p:timing><p:tnLst/></p:timing></p:sld>"#;

    fn slide(transition: &str) -> String {
        SLD.replace("TRANSITION", transition)
    }

    #[test]
    fn reads_a_plain_transition() {
        let t = slide_transition(&slide(r#"<p:transition spd="med" advClick="0" advTm="3000"><p:push dir="u"/></p:transition>"#)).unwrap();
        assert_eq!(t.kind, "push");
        assert_eq!(t.direction.as_deref(), Some("u"));
        assert_eq!(t.duration_ms, 750);
        assert!(!t.advance_on_click);
        assert_eq!(t.advance_after_ms, Some(3000));
        assert_eq!(t.source, None);
    }

    #[test]
    fn defaults_follow_the_file_format() {
        let t = slide_transition(&slide("<p:transition><p:wipe/></p:transition>")).unwrap();
        assert_eq!((t.kind.as_str(), t.direction.as_deref(), t.duration_ms, t.advance_on_click), ("wipe", Some("l"), 500, true));
        let t = slide_transition(&slide(r#"<p:transition><p:split orient="vert" dir="in"/></p:transition>"#)).unwrap();
        assert_eq!(t.direction.as_deref(), Some("vert-in"));
        let t = slide_transition(&slide(r#"<p:transition><p:fade thruBlk="1"/></p:transition>"#)).unwrap();
        assert!(t.through_black);
        // Timing alone, no effect.
        let t = slide_transition(&slide(r#"<p:transition advTm="2000"/>"#)).unwrap();
        assert_eq!((t.kind.as_str(), t.advance_after_ms), ("none", Some(2000)));
        assert_eq!(slide_transition(&slide("")), None);
    }

    #[test]
    fn alternate_content_prefers_a_known_choice_and_keeps_its_duration() {
        let known = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition spd="slow" p14:dur="1250"><p14:pan dir="d"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>"#;
        let t = slide_transition(&slide(known)).unwrap();
        assert_eq!((t.kind.as_str(), t.direction.as_deref(), t.duration_ms, t.source.as_deref()), ("push", Some("d"), 1250, Some("pan")));

        let unknown = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition spd="slow" p14:dur="2000"><p14:vortex dir="r"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:wipe dir="r"/></p:transition></mc:Fallback></mc:AlternateContent>"#;
        let t = slide_transition(&slide(unknown)).unwrap();
        assert_eq!((t.kind.as_str(), t.direction.as_deref(), t.duration_ms, t.source.as_deref()), ("wipe", Some("r"), 2000, Some("vortex")));
    }

    #[test]
    fn writes_in_place_and_reads_back() {
        let original = slide(r#"<p:transition spd="fast"><p:fade/></p:transition>"#);
        let mut t = SlideTransition::new("cover");
        t.direction = Some("rd".into());
        t.duration_ms = 1000;
        t.advance_after_ms = Some(5000);
        let written = with_transition(&original, Some(&t));
        assert_eq!(slide_transition(&written), Some(t.clone()));
        // Only the transition changed.
        let (a, b) = (original.find("<p:transition").unwrap(), written.find("<p:transition").unwrap());
        assert_eq!(&original[..a], &written[..b]);
        assert!(written.ends_with("<p:timing><p:tnLst/></p:timing></p:sld>"));

        // A duration between the speeds goes out as p14:dur with a fallback.
        t.duration_ms = 1600;
        let written = with_transition(&original, Some(&t));
        assert!(written.contains("Requires=\"p14\""));
        assert!(written.contains("<mc:Fallback><p:transition spd=\"slow\""));
        assert_eq!(slide_transition(&written).unwrap().duration_ms, 1600);

        // Removed, and added where the schema wants it.
        let removed = with_transition(&written, None);
        assert_eq!(removed, slide(""));
        let added = with_transition(&removed, Some(&SlideTransition::new("dissolve")));
        assert!(added.contains("</p:clrMapOvr><p:transition spd=\"fast\"><p:dissolve/></p:transition><p:timing>"));
    }

    #[test]
    fn every_kind_writes_and_reads_back_as_itself() {
        for kind in KINDS {
            let mut t = SlideTransition::new(kind);
            t.direction = match *kind {
                "push" | "wipe" => Some("d".into()),
                "cover" | "pull" => Some("lu".into()),
                "zoom" => Some("in".into()),
                "randomBar" => Some("vert".into()),
                "split" => Some("vert-in".into()),
                _ => None,
            };
            let back = slide_transition(&with_transition(&slide(""), Some(&t))).unwrap();
            assert_eq!(back, t, "{kind}");
        }
    }
}
