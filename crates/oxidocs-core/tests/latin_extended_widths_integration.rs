// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! A Latin face whose calibrated table lacks a glyph takes that face's
//! design advance even on a host with no installed fonts (the browser,
//! Linux), never the half-em guess.
//!
//! Arial's calibrated table holds ASCII and a few quotes only, so every
//! Vietnamese letter (Đ ư ờ ề ...) fell to 0.5em in WASM while the real
//! glyphs are wider: «Điều» measured 21.34pt for 24.68pt of ink and the
//! next word was drawn over the space («Điềukhoản»). On Windows the
//! installed arial.ttf answered, which hid the fault. Cells priced «í» off
//! the GDI pixel map instead (Arial hints it to 3px at 16ppem, narrower than
//! «i»): 2.25pt for a 3.334pt glyph. Expected advances are Arial's own hmtx
//! (arial.ttf / arialbd.ttf, 2048 units per em).

use oxidocs_core::font::FontMetricsRegistry;

fn pt(units: f32, size: f32) -> f32 {
    units / 2048.0 * size
}

#[test]
fn vietnamese_letters_take_design_advances_without_installed_fonts() {
    // The browser has no font directory: switch the disk lookup off before
    // any flag is read in this process.
    std::env::set_var("OXI_S1171_DISABLE", "1");

    let registry = FontMetricsRegistry::load();
    let cases: [(&str, char, f32); 10] = [
        ("Arial", 'Đ', 1479.0),
        ("Arial", 'í', 569.0),
        ("Arial", 'à', 1139.0),
        ("Arial", 'ề', 1139.0),
        ("Arial", 'ư', 1371.0),
        ("Arial", 'ờ', 1343.0),
        ("Arial", 'ị', 455.0),
        ("Arial Bold", 'Ạ', 1479.0),
        ("Arial Bold", 'ơ', 1456.0),
        ("Arial Bold", 'ố', 1251.0),
    ];
    for (family, c, units) in cases {
        let metrics = registry.get(family);
        let expected = pt(units, 12.0);
        let gdi = registry.get_gdi_char_widths(family, 12.0);
        let body = registry.char_width_pt_with_gdi_map(c, 12.0, &metrics, gdi);
        assert!(
            (body - expected).abs() < 0.01,
            "{family} {c:?} (line breaking) measured {body:.3}pt, Arial advances {expected:.3}pt"
        );
        let cell = registry.char_width_pt_with_fallback(c, 12.0, &metrics);
        assert!(
            (cell - expected).abs() < 0.01,
            "{family} {c:?} (cells) measured {cell:.3}pt, Arial advances {expected:.3}pt"
        );
    }
}
