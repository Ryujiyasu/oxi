// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

pub mod editor;
pub mod font_adv;
pub mod font_adv_local;
pub mod ir;
pub mod layout;
mod normalize;
pub mod notes;
pub mod parser;
pub mod structure;
pub mod theme;
pub mod transition;

pub use editor::PptxEditor;
pub use parser::parse_pptx;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn speaker_notes_come_with_their_slides() {
        let data = include_bytes!("../../../tests/fixtures/speaker_notes.pptx");
        let pres = parse_pptx(data).expect("parse failed");
        let notes: Vec<Option<&str>> = pres.slides.iter().map(|s| s.notes.as_deref()).collect();
        assert_eq!(notes, vec![Some("最初に挨拶\n売上は 120%\n次の行"), None, Some("A & B <C>")]);
    }

    #[test]
    fn test_parse_basic_pptx() {
        let data = include_bytes!("../../../tests/fixtures/basic_test.pptx");
        let pres = parse_pptx(data).expect("parse failed");
        assert_eq!(pres.slides.len(), 1);
        assert!((pres.slide_width - 720.0).abs() < 1.0);
        assert!((pres.slide_height - 540.0).abs() < 1.0);

        let slide = &pres.slides[0];
        assert!(slide.shapes.len() >= 2); // title + body

        // Check title shape
        let title = &slide.shapes[0];
        if let ir::ShapeContent::TextBox { paragraphs } = &title.content {
            assert!(!paragraphs.is_empty());
            let text: String = paragraphs[0].runs.iter().map(|r| r.text.as_str()).collect();
            assert_eq!(text, "Welcome to Oxi");
            assert_eq!(paragraphs[0].runs[0].bold, Some(true));
        } else {
            panic!("Expected TextBox for title");
        }

        // Check body has multiple paragraphs
        let body = &slide.shapes[1];
        if let ir::ShapeContent::TextBox { paragraphs } = &body.content {
            assert!(paragraphs.len() >= 3);
            // Check italic + colored run
            let rust_run = &paragraphs[1].runs[0];
            assert!(rust_run.italic);
            assert_eq!(rust_run.color.as_deref(), Some("4472C4"));
        } else {
            panic!("Expected TextBox for body");
        }
    }

    #[test]
    fn test_parse_multi_slide_pptx() {
        let data = include_bytes!("../../../tests/fixtures/multi_slide.pptx");
        let pres = parse_pptx(data).expect("parse failed");
        assert_eq!(pres.slides.len(), 3);

        // Slide 1 — title
        let s1 = &pres.slides[0];
        if let ir::ShapeContent::TextBox { paragraphs } = &s1.shapes[0].content {
            let text: String = paragraphs[0].runs.iter().map(|r| r.text.as_str()).collect();
            assert_eq!(text, "Oxi Project");
        } else {
            panic!("Expected TextBox");
        }

        // Slide 2 — bullet points
        let s2 = &pres.slides[1];
        assert!(s2.shapes.len() >= 2);

        // Slide 3 — Japanese text
        let s3 = &pres.slides[2];
        if let ir::ShapeContent::TextBox { paragraphs } = &s3.shapes[1].content {
            assert!(paragraphs.len() >= 3);
            // Check font family
            let first_run = &paragraphs[0].runs[0];
            assert!(first_run.text.contains('猫') || first_run.text.contains('吾'));
        } else {
            panic!("Expected TextBox");
        }
    }
}
