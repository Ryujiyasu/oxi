// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! A picture in the .docx reaches the PDF as its own pixels. The PDF path
//! wrote the stored PNG file as if it were raw samples, sized by the frame
//! in points, so every picture came out as noise (a colour logo as a black
//! box).

use oxipdf_core::ir::{ColorSpace, ContentElement};

fn png_2x1(red_then_blue: bool) -> Vec<u8> {
    let samples: [u8; 6] = if red_then_blue { [255, 0, 0, 0, 0, 255] } else { [0; 6] };
    let mut out = Vec::new();
    {
        let mut encoder = png::Encoder::new(&mut out, 2, 1);
        encoder.set_color(png::ColorType::Rgb);
        encoder.set_depth(png::BitDepth::Eight);
        let mut writer = encoder.write_header().unwrap();
        writer.write_image_data(&samples).unwrap();
    }
    out
}

#[test]
fn a_png_picture_is_written_as_its_own_pixels() {
    let mut editor = oxidocs_core::DocxEditor::new(&oxidocs_core::create_blank_docx()).unwrap();
    editor.insert_image(0, png_2x1(true), 40.0, 20.0, "image/png");
    let docx = editor.save().unwrap();

    let pdf = oxidocs_render::pdf::docx_pages(&docx, None).unwrap();
    let images: Vec<_> = pdf
        .pages
        .iter()
        .flat_map(|p| p.contents.iter())
        .filter_map(|c| match c {
            ContentElement::Image(img) => Some(img),
            _ => None,
        })
        .collect();
    assert_eq!(images.len(), 1, "one picture on the page");
    let img = images[0];
    assert_eq!((img.pixel_width, img.pixel_height), (2, 1), "the picture's own size in pixels");
    assert!(matches!(img.color_space, ColorSpace::DeviceRgb));
    assert_eq!(img.data, vec![255, 0, 0, 0, 0, 255], "the picture's own samples");
    assert!((img.width - 40.0).abs() < 0.5 && (img.height - 20.0).abs() < 0.5, "drawn in its frame");
}
