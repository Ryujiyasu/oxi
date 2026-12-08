// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Pictures for the PDF writer. The layout hands over each picture as the
//! file stored in the .docx (PNG, JPEG, ...), while an image XObject wants
//! raw samples of a known size. Writing the file bytes as samples drew
//! every picture as noise (a colour logo came out as a black box), so the
//! file is decoded here; a format this cannot read draws nothing.

use oxipdf_core::ir::ColorSpace;

/// Raw 8-bit samples of one picture, ready for an image XObject.
pub(crate) struct PdfPixels {
    pub data: Vec<u8>,
    pub color_space: ColorSpace,
    pub width: u32,
    pub height: u32,
    /// One 8-bit alpha value per pixel, only when some pixel is not opaque.
    pub alpha: Option<Vec<u8>>,
}

/// Decode a picture file, or None for a format the PDF writer cannot draw.
pub(crate) fn decode(bytes: &[u8]) -> Option<PdfPixels> {
    if bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
        return png_pixels(bytes);
    }
    if bytes.starts_with(&[0xFF, 0xD8]) {
        return jpeg_pixels(bytes);
    }
    None
}

fn png_pixels(bytes: &[u8]) -> Option<PdfPixels> {
    let mut decoder = png::Decoder::new(std::io::Cursor::new(bytes));
    // Palettes expand to RGB(A), 16-bit samples drop to 8, low bit depths widen.
    decoder.set_transformations(png::Transformations::normalize_to_color8());
    let mut reader = decoder.read_info().ok()?;
    let mut buf = vec![0; reader.output_buffer_size()?];
    let info = reader.next_frame(&mut buf).ok()?;
    buf.truncate(info.buffer_size());
    let (width, height) = (info.width, info.height);
    let (data, color_space, alpha) = match info.color_type {
        png::ColorType::Rgb => (buf, ColorSpace::DeviceRgb, None),
        png::ColorType::Grayscale => (buf, ColorSpace::DeviceGray, None),
        png::ColorType::Rgba => {
            let (rgb, alpha) = split_alpha(&buf, 3);
            (rgb, ColorSpace::DeviceRgb, alpha)
        }
        png::ColorType::GrayscaleAlpha => {
            let (gray, alpha) = split_alpha(&buf, 1);
            (gray, ColorSpace::DeviceGray, alpha)
        }
        png::ColorType::Indexed => return None,
    };
    Some(PdfPixels { data, color_space, width, height, alpha })
}

/// Split interleaved samples into colour and alpha; an all-opaque alpha is dropped.
fn split_alpha(samples: &[u8], colours: usize) -> (Vec<u8>, Option<Vec<u8>>) {
    let stride = colours + 1;
    let mut colour = Vec::with_capacity(samples.len() / stride * colours);
    let mut alpha = Vec::with_capacity(samples.len() / stride);
    for px in samples.chunks_exact(stride) {
        colour.extend_from_slice(&px[..colours]);
        alpha.push(px[colours]);
    }
    let opaque = alpha.iter().all(|&a| a == 255);
    (colour, if opaque { None } else { Some(alpha) })
}

fn jpeg_pixels(bytes: &[u8]) -> Option<PdfPixels> {
    use zune_core::colorspace::ColorSpace as JpegColour;
    use zune_core::options::DecoderOptions;
    let options = DecoderOptions::default().jpeg_set_out_colorspace(JpegColour::RGB);
    let mut decoder = zune_jpeg::JpegDecoder::new_with_options(std::io::Cursor::new(bytes), options);
    decoder.decode_headers().ok()?;
    let (w, h) = decoder.dimensions()?;
    let data = decoder.decode().ok()?;
    if data.len() != w * h * 3 {
        return None;
    }
    Some(PdfPixels {
        data,
        color_space: ColorSpace::DeviceRgb,
        width: u32::try_from(w).ok()?,
        height: u32::try_from(h).ok()?,
        alpha: None,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn png_file(width: u32, height: u32, colour: png::ColorType, samples: &[u8], palette: Option<&[u8]>) -> Vec<u8> {
        let mut out = Vec::new();
        {
            let mut encoder = png::Encoder::new(&mut out, width, height);
            encoder.set_color(colour);
            encoder.set_depth(png::BitDepth::Eight);
            if let Some(p) = palette {
                encoder.set_palette(p.to_vec());
            }
            let mut writer = encoder.write_header().unwrap();
            writer.write_image_data(samples).unwrap();
        }
        out
    }

    #[test]
    fn an_rgb_png_gives_its_own_samples_and_size() {
        let file = png_file(2, 1, png::ColorType::Rgb, &[255, 0, 0, 0, 0, 0], None);
        let px = decode(&file).expect("an RGB PNG decodes");
        assert_eq!((px.width, px.height), (2, 1));
        assert!(matches!(px.color_space, ColorSpace::DeviceRgb));
        assert_eq!(px.data, vec![255, 0, 0, 0, 0, 0]);
        assert!(px.alpha.is_none());
    }

    #[test]
    fn an_rgba_png_keeps_its_transparency_as_alpha() {
        let file = png_file(2, 1, png::ColorType::Rgba, &[10, 20, 30, 255, 40, 50, 60, 0], None);
        let px = decode(&file).expect("an RGBA PNG decodes");
        assert_eq!(px.data, vec![10, 20, 30, 40, 50, 60]);
        assert_eq!(px.alpha, Some(vec![255, 0]));
    }

    #[test]
    fn an_opaque_rgba_png_needs_no_alpha() {
        let file = png_file(1, 1, png::ColorType::Rgba, &[1, 2, 3, 255], None);
        assert!(decode(&file).unwrap().alpha.is_none());
    }

    #[test]
    fn a_palette_png_expands_to_rgb() {
        let file = png_file(2, 1, png::ColorType::Indexed, &[1, 0], Some(&[0, 0, 0, 200, 10, 10]));
        let px = decode(&file).expect("a palette PNG decodes");
        assert!(matches!(px.color_space, ColorSpace::DeviceRgb));
        assert_eq!(px.data, vec![200, 10, 10, 0, 0, 0]);
    }

    #[test]
    fn a_jpeg_gives_its_pixels_and_size() {
        let px = decode(include_bytes!("testdata/red_4x2.jpg")).expect("a baseline JPEG decodes");
        assert_eq!((px.width, px.height), (4, 2));
        assert_eq!(px.data.len(), 4 * 2 * 3);
        for rgb in px.data.as_chunks::<3>().0 {
            assert!(rgb[0] > 200 && rgb[1] < 50 && rgb[2] < 50, "red pixel, got {rgb:?}");
        }
    }

    #[test]
    fn an_unknown_format_draws_nothing() {
        assert!(decode(b"\x01\x00\x00\x00 EMF").is_none());
        assert!(decode(b"").is_none());
    }
}
