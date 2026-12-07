// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Each word of a line starts where the one before it ends: the place the
//! layout gives a word and the width it reports for the word before must come
//! from one measurement.
//!
//! With no installed fonts (the browser), «phi phí phi» in Arial drew «phí»
//! 2.44pt short of the next word — the word was placed as if «í» were half an
//! em, while its reported width (and the glyphs the PDF draws) used Arial's
//! own 0.278em. «Hồ Chí Minh» and «Số: 12 · Ngày 08/12» did the same.
//!
//! Fixture `tests/fixtures/vietnamese_widths/vietnamese_lines.docx`: python-docx's default
//! template (its theme names a Japanese eastAsia face), Normal set to Arial,
//! one short line per paragraph.

use oxidocs_core::layout::{LayoutContent, LayoutEngine};

fn fixture() -> Vec<u8> {
    std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/vietnamese_widths/vietnamese_lines.docx"
    ))
    .expect("fixture is in the repository")
}

#[test]
fn words_start_where_the_word_before_ends() {
    // The browser has no font directory: switch the disk lookup off before
    // any flag is read in this process.
    std::env::set_var("OXI_S1171_DISABLE", "1");

    let doc = oxidocs_core::parse_docx(&fixture()).unwrap();
    let result = LayoutEngine::for_document(&doc).layout(&doc);
    let mut words: Vec<(String, f32, f32, f32)> = Vec::new(); // text, x, end, y
    for el in &result.pages[0].elements {
        if let LayoutContent::Text { text, .. } = &el.content {
            words.push((text.clone(), el.x, el.x + el.width, el.y));
        }
    }
    let mut off = Vec::new();
    for pair in words.windows(2) {
        let ((a, _, end, ay), (b, x, _, by)) = (&pair[0], &pair[1]);
        if ay == by && (x - end).abs() > 0.05 {
            off.push(format!("«{a}» ends {end:.2}, «{b}» starts {x:.2}"));
        }
    }
    assert!(off.is_empty(), "words placed off the widths before them:\n{}", off.join("\n"));
}
