// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! PDF file generation.
//!
//! Builds a valid PDF file from IR types. Produces PDF 1.7 output
//! with FlateDecode-compressed content streams.

use crate::ir::*;
use flate2::write::ZlibEncoder;
use flate2::Compression;
#[cfg(test)]
use std::collections::HashMap;
use std::io::Write;

/// Build a PDF file from a `PdfDocument` and return the bytes.
pub fn write_pdf(doc: &PdfDocument) -> Vec<u8> {
    write_pdf_checked(doc).expect("Invalid explicit PDF glyph encoding")
}

pub fn write_pdf_checked(
    doc: &PdfDocument,
) -> Result<Vec<u8>, crate::glyph_encoding::GlyphEncodingError> {
    let encodings = crate::glyph_encoding::font_encodings(doc)?;
    let mut writer = PdfWriter::new();
    writer.build(doc, &encodings);
    Ok(writer.finish())
}

struct PdfWriter {
    buf: Vec<u8>,
    /// Byte offsets of each object (indexed by obj number, 0 is unused).
    offsets: Vec<u64>,
    /// Next object number to assign.
    next_obj: u32,
}

impl PdfWriter {
    fn new() -> Self {
        Self {
            buf: Vec::new(),
            offsets: vec![0], // obj 0 is reserved
            next_obj: 1,
        }
    }

    fn alloc_obj(&mut self) -> u32 {
        let num = self.next_obj;
        self.next_obj += 1;
        num
    }

    fn begin_obj(&mut self, num: u32) {
        while self.offsets.len() <= num as usize {
            self.offsets.push(0);
        }
        self.offsets[num as usize] = self.buf.len() as u64;
        write!(self.buf, "{num} 0 obj\n").unwrap();
    }

    fn end_obj(&mut self) {
        write!(self.buf, "endobj\n").unwrap();
    }

    fn build(&mut self, doc: &PdfDocument, encodings: &crate::glyph_encoding::FontEncodings) {
        // Header
        write!(
            self.buf,
            "%PDF-{}.{}\n",
            doc.version.major, doc.version.minor
        )
        .unwrap();
        // Binary comment to indicate this PDF contains binary data.
        self.buf
            .extend_from_slice(&[b'%', 0xE2, 0xE3, 0xCF, 0xD3, b'\n']);

        // Pre-allocate object numbers.
        let catalog_num = self.alloc_obj(); // 1
        let pages_num = self.alloc_obj(); // 2
        let info_num = self.alloc_obj(); // 3

        // Collect all unique font names across all pages.
        let mut all_font_names: Vec<String> = Vec::new();
        for page in &doc.pages {
            for el in &page.contents {
                if let Some(span) = el.text_span() {
                    let name = escape_name(&span.font_name);
                    if !all_font_names.contains(&name) {
                        all_font_names.push(name);
                    }
                }
            }
        }

        // Allocate font objects.
        let font_objs: Vec<(String, u32)> = all_font_names
            .iter()
            .map(|name| (name.clone(), self.alloc_obj()))
            .collect();

        // Collect images per page and allocate XObject references.
        let mut page_images: Vec<Vec<(usize, u32)>> = Vec::new(); // (image_index_in_contents, obj_num)
        // an image's soft mask (its alpha), keyed by the image's object number
        let mut smask_objs: std::collections::HashMap<u32, u32> = std::collections::HashMap::new();
        for page in &doc.pages {
            let mut images = Vec::new();
            for (idx, el) in page.contents.iter().enumerate() {
                if let ContentElement::Image(img) = el {
                    let obj_num = self.alloc_obj();
                    images.push((idx, obj_num));
                    if img.alpha.is_some() {
                        let smask = self.alloc_obj();
                        smask_objs.insert(obj_num, smask);
                    }
                }
            }
            page_images.push(images);
        }

        // Allocate per-page objects: each page needs a page obj + content stream obj.
        let mut page_objs = Vec::new();
        for _ in &doc.pages {
            let page_num = self.alloc_obj();
            let stream_num = self.alloc_obj();
            page_objs.push((page_num, stream_num));
        }

        // Write catalog.
        self.begin_obj(catalog_num);
        write!(self.buf, "<< /Type /Catalog /Pages {pages_num} 0 R >>\n").unwrap();
        self.end_obj();

        // Write pages tree.
        self.begin_obj(pages_num);
        write!(self.buf, "<< /Type /Pages /Kids [").unwrap();
        for (page_num, _) in &page_objs {
            write!(self.buf, "{page_num} 0 R ").unwrap();
        }
        write!(self.buf, "] /Count {} >>\n", doc.pages.len()).unwrap();
        self.end_obj();

        // Write info dictionary.
        self.begin_obj(info_num);
        write!(self.buf, "<<").unwrap();
        if let Some(ref title) = doc.info.title {
            write!(self.buf, " /Title {}", text_string(title)).unwrap();
        }
        if let Some(ref author) = doc.info.author {
            write!(self.buf, " /Author {}", text_string(author)).unwrap();
        }
        if let Some(ref subject) = doc.info.subject {
            write!(self.buf, " /Subject {}", text_string(subject)).unwrap();
        }
        write!(
            self.buf,
            " /Producer (oxipdf-core {}) >>\n",
            env!("CARGO_PKG_VERSION")
        )
        .unwrap();
        self.end_obj();

        let cid_font_chars: std::collections::HashMap<String, std::collections::BTreeSet<u16>> =
            encodings
                .iter()
                .map(|(name, e)| (name.clone(), e.cid_to_gid.keys().copied().collect()))
                .collect();
        let cid_to_unicode: std::collections::HashMap<String, std::collections::HashMap<u16, u32>> =
            encodings
                .iter()
                .map(|(name, e)| (name.clone(), e.cid_to_unicode.clone()))
                .collect();

        let uni_fonts = unicode_fallback_fonts(doc, &cid_font_chars);

        // Write font objects.
        for (name, obj_num) in &font_objs {
            if let Some(used) = uni_fonts.get(name) {
                self.write_unicode_fallback_font(name, *obj_num, used);
                continue;
            }
            if let Some(used_chars) = cid_font_chars.get(name) {
                // Type0 composite font for CJK/Unicode text.
                let cid_font_num = self.alloc_obj();
                let tounicode_num = self.alloc_obj();
                let descriptor_num = self.alloc_obj();

                // Check for embedded font data.
                // Look up by escaped name, then try original font names from spans.
                let embedded = doc.embedded_fonts.get(name).or_else(|| {
                    // Try looking up by unescaped name
                    for page in &doc.pages {
                        for el in &page.contents {
                            if let Some(span) = el.text_span() {
                                if escape_name(&span.font_name) == *name {
                                    if let Some(ef) = doc.embedded_fonts.get(&span.font_name) {
                                        return Some(ef);
                                    }
                                }
                            }
                        }
                    }
                    None
                });

                let font_file_num = if embedded.is_some() {
                    Some(self.alloc_obj())
                } else {
                    None
                };
                // CIDToGIDMap only for TrueType-based CIDFonts (not CFF)
                let cid_to_gid_num = if embedded.map_or(false, |e| e.format == FontFormat::TrueType)
                {
                    Some(self.alloc_obj())
                } else {
                    None
                };

                let cid_subtype = if embedded
                    .as_ref()
                    .map_or(false, |e| e.format == FontFormat::OpenTypeCff)
                {
                    "CIDFontType0"
                } else {
                    "CIDFontType2"
                };

                // Type0 font dictionary
                // Use PostScript name for BaseFont if available
                let base_font_name = embedded
                    .as_ref()
                    .and_then(|e| e.ps_name.as_deref())
                    .map(|ps| escape_name(ps))
                    .unwrap_or_else(|| name.clone());

                self.begin_obj(*obj_num);
                write!(
                    self.buf,
                    "<< /Type /Font /Subtype /Type0 /BaseFont /{base_font_name} \
                     /Encoding /Identity-H \
                     /DescendantFonts [{cid_font_num} 0 R] \
                     /ToUnicode {tounicode_num} 0 R >>\n"
                )
                .unwrap();
                self.end_obj();

                // CIDFont dictionary
                self.begin_obj(cid_font_num);
                write!(
                    self.buf,
                    "<< /Type /Font /Subtype /{cid_subtype} /BaseFont /{base_font_name} \
                     /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> \
                     /FontDescriptor {descriptor_num} 0 R \
                     /DW 1000"
                )
                .unwrap();

                // Write /W array with per-glyph widths (critical for proportional Latin chars)
                if let Some(ef) = &embedded {
                    if !ef.cid_widths.is_empty() {
                        // Collect CIDs that are actually used and have non-default widths
                        let mut width_entries: Vec<(u16, u16)> = used_chars
                            .iter()
                            .filter_map(|cid| {
                                ef.cid_widths
                                    .get(&encodings[name].cid_to_gid[cid])
                                    .map(|w| (*cid, *w))
                            })
                            .filter(|(_, w)| *w != 1000) // Skip default-width glyphs
                            .collect();
                        width_entries.sort_by_key(|(cid, _)| *cid);

                        if !width_entries.is_empty() {
                            write!(self.buf, " /W [").unwrap();
                            // Use individual CID [width] format for simplicity
                            let mut i = 0;
                            while i < width_entries.len() {
                                let start_cid = width_entries[i].0;
                                // Find consecutive CIDs
                                let mut j = i;
                                while j + 1 < width_entries.len()
                                    && width_entries[j + 1].0 == width_entries[j].0 + 1
                                {
                                    j += 1;
                                }
                                // Write: startCID [w1 w2 w3 ...]
                                write!(self.buf, "{} [", start_cid).unwrap();
                                for k in i..=j {
                                    write!(self.buf, "{} ", width_entries[k].1).unwrap();
                                }
                                write!(self.buf, "]").unwrap();
                                i = j + 1;
                            }
                            write!(self.buf, "]").unwrap();
                        }
                    }
                }

                if let Some(gid_num) = cid_to_gid_num {
                    write!(self.buf, " /CIDToGIDMap {gid_num} 0 R").unwrap();
                }
                write!(self.buf, " >>\n").unwrap();
                self.end_obj();

                // Font descriptor
                self.begin_obj(descriptor_num);
                // Flags: bit2=Symbolic(4), bit5=Nonsymbolic(32). CJK fonts use Symbolic.
                let font_flags = 4; // Symbolic
                write!(
                    self.buf,
                    "<< /Type /FontDescriptor /FontName /{base_font_name} \
                     /Flags {font_flags} /ItalicAngle 0 \
                     /Ascent 880 /Descent -120 /CapHeight 740 \
                     /StemV 80 \
                     /FontBBox [-100 -250 1100 900]"
                )
                .unwrap();
                if let Some(ff_num) = font_file_num {
                    let ef = embedded.unwrap();
                    match ef.format {
                        FontFormat::OpenTypeCff => {
                            write!(self.buf, " /FontFile3 {ff_num} 0 R").unwrap();
                        }
                        FontFormat::TrueType => {
                            write!(self.buf, " /FontFile2 {ff_num} 0 R").unwrap();
                        }
                    }
                }
                write!(self.buf, " >>\n").unwrap();
                self.end_obj();

                // Font file stream (if embedded)
                if let (Some(ff_num), Some(ef)) = (font_file_num, embedded) {
                    let compressed = compress(&ef.data);
                    self.begin_obj(ff_num);
                    match ef.format {
                        FontFormat::OpenTypeCff => {
                            write!(
                                self.buf,
                                "<< /Length {} /Length1 {} /Filter /FlateDecode /Subtype /CIDFontType0C >>\nstream\n",
                                compressed.len(), ef.data.len()
                            ).unwrap();
                        }
                        FontFormat::TrueType => {
                            write!(
                                self.buf,
                                "<< /Length {} /Length1 {} /Filter /FlateDecode >>\nstream\n",
                                compressed.len(),
                                ef.data.len()
                            )
                            .unwrap();
                        }
                    }
                    self.buf.extend_from_slice(&compressed);
                    write!(self.buf, "\nendstream\n").unwrap();
                    self.end_obj();
                }

                if let Some(gid_num) = cid_to_gid_num {
                    let data = compress(&encodings[name].gid_stream());
                    self.begin_obj(gid_num);
                    write!(
                        self.buf,
                        "<< /Length {} /Filter /FlateDecode >>\nstream\n",
                        data.len()
                    )
                    .unwrap();
                    self.buf.extend_from_slice(&data);
                    write!(self.buf, "\nendstream\n").unwrap();
                    self.end_obj();
                }

                // ToUnicode CMap stream
                // If we have a CID→Unicode mapping (from embedded font), use that;
                // otherwise the CIDs ARE Unicode codepoints (identity mapping).
                let cmap_data = if let Some(tounicode_map) = cid_to_unicode.get(name) {
                    if base_font_name.to_ascii_lowercase().starts_with("symbol")
                        && std::env::var_os("OXI_PDF_SYMBOL_TOUNICODE_DISABLE").is_none()
                    {
                        let remapped = tounicode_map
                            .iter()
                            .map(|(&cid, &u)| (cid, symbol_pua_to_unicode(u)))
                            .collect();
                        build_tounicode_cmap_from_map(&remapped)
                    } else {
                        build_tounicode_cmap_from_map(tounicode_map)
                    }
                } else {
                    build_tounicode_cmap(used_chars)
                };
                let cmap_compressed = compress(&cmap_data);
                self.begin_obj(tounicode_num);
                write!(
                    self.buf,
                    "<< /Length {} /Filter /FlateDecode >>\nstream\n",
                    cmap_compressed.len()
                )
                .unwrap();
                self.buf.extend_from_slice(&cmap_compressed);
                write!(self.buf, "\nendstream\n").unwrap();
                self.end_obj();
            } else {
                // Simple Type1 base font for ASCII-only text.
                self.begin_obj(*obj_num);
                write!(
                    self.buf,
                    "<< /Type /Font /Subtype /Type1 /BaseFont /{name} >>\n"
                )
                .unwrap();
                self.end_obj();
            }
        }

        // Write image XObjects.
        for (page_idx, images) in page_images.iter().enumerate() {
            for &(content_idx, obj_num) in images {
                if let ContentElement::Image(img) = &doc.pages[page_idx].contents[content_idx] {
                    let cs_name = match img.color_space {
                        ColorSpace::DeviceGray => "DeviceGray",
                        ColorSpace::DeviceRgb => "DeviceRGB",
                        ColorSpace::DeviceCmyk => "DeviceCMYK",
                    };
                    let compressed = compress(&img.data);
                    let smask = smask_objs.get(&obj_num).copied();
                    let smask_ref = smask.map(|n| format!("/SMask {n} 0 R ")).unwrap_or_default();
                    self.begin_obj(obj_num);
                    write!(
                        self.buf,
                        "<< /Type /XObject /Subtype /Image \
                         /Width {} /Height {} \
                         /ColorSpace /{cs_name} \
                         /BitsPerComponent {} {smask_ref}\
                         /Length {} /Filter /FlateDecode >>\nstream\n",
                        img.pixel_width,
                        img.pixel_height,
                        img.bits_per_component,
                        compressed.len()
                    )
                    .unwrap();
                    self.buf.extend_from_slice(&compressed);
                    write!(self.buf, "\nendstream\n").unwrap();
                    self.end_obj();
                    // The alpha channel as a DeviceGray soft mask: transparent pixels
                    // show what lies beneath instead of their (black) colour values.
                    if let (Some(n), Some(alpha)) = (smask, img.alpha.as_ref()) {
                        let ca = compress(alpha);
                        self.begin_obj(n);
                        write!(
                            self.buf,
                            "<< /Type /XObject /Subtype /Image \
                             /Width {} /Height {} \
                             /ColorSpace /DeviceGray /BitsPerComponent 8 \
                             /Length {} /Filter /FlateDecode >>\nstream\n",
                            img.pixel_width,
                            img.pixel_height,
                            ca.len()
                        )
                        .unwrap();
                        self.buf.extend_from_slice(&ca);
                        write!(self.buf, "\nendstream\n").unwrap();
                        self.end_obj();
                    }
                }
            }
        }

        // Write each page + content stream.
        for (i, page) in doc.pages.iter().enumerate() {
            let (page_num, stream_num) = page_objs[i];

            // Build content stream data (with image references).
            let content_data =
                build_content_stream_with_images(page, &page_images[i], &cid_font_chars, encodings, &uni_fonts);
            let compressed = compress(&content_data);

            // Write content stream object.
            self.begin_obj(stream_num);
            write!(
                self.buf,
                "<< /Length {} /Filter /FlateDecode >>\nstream\n",
                compressed.len()
            )
            .unwrap();
            self.buf.extend_from_slice(&compressed);
            write!(self.buf, "\nendstream\n").unwrap();
            self.end_obj();

            // Write page object.
            self.begin_obj(page_num);
            write!(
                self.buf,
                "<< /Type /Page /Parent {pages_num} 0 R \
                 /MediaBox [{} {} {} {}] \
                 /Contents {stream_num} 0 R",
                page.media_box.llx, page.media_box.lly, page.media_box.urx, page.media_box.ury,
            )
            .unwrap();

            // Resources dictionary.
            let has_fonts = !font_objs.is_empty();
            let has_images = !page_images[i].is_empty();
            if has_fonts || has_images {
                write!(self.buf, " /Resources <<").unwrap();
                if has_fonts {
                    write!(self.buf, " /Font <<").unwrap();
                    for (name, obj_num) in &font_objs {
                        write!(self.buf, " /{name} {obj_num} 0 R").unwrap();
                    }
                    write!(self.buf, " >>").unwrap();
                }
                if has_images {
                    write!(self.buf, " /XObject <<").unwrap();
                    for (img_idx, &(_, obj_num)) in page_images[i].iter().enumerate() {
                        write!(self.buf, " /Im{img_idx} {obj_num} 0 R").unwrap();
                    }
                    write!(self.buf, " >>").unwrap();
                }
                write!(self.buf, " >>").unwrap();
            }
            if page.rotation != 0 {
                write!(self.buf, " /Rotate {}", page.rotation).unwrap();
            }
            write!(self.buf, " >>\n").unwrap();
            self.end_obj();
        }
    }

    fn finish(mut self) -> Vec<u8> {
        // Xref table.
        let xref_offset = self.buf.len();
        write!(self.buf, "xref\n").unwrap();
        write!(self.buf, "0 {}\n", self.offsets.len()).unwrap();
        // Object 0: free entry.
        // Each xref entry must be exactly 20 bytes: "oooooooooo ggggg X\r\n"
        self.buf.extend_from_slice(b"0000000000 65535 f\r\n");
        for offset in &self.offsets[1..] {
            let entry = format!("{:010} 00000 n\r\n", offset);
            self.buf.extend_from_slice(entry.as_bytes());
        }

        // Trailer.
        write!(
            self.buf,
            "trailer\n<< /Size {} /Root 1 0 R /Info 3 0 R >>\n",
            self.offsets.len()
        )
        .unwrap();
        write!(self.buf, "startxref\n{xref_offset}\n%%EOF\n").unwrap();

        self.buf
    }
}

/// Build a content stream from a page's contents, including image references.
fn build_content_stream_with_images(
    page: &Page,
    images: &[(usize, u32)],
    cid_fonts: &std::collections::HashMap<String, std::collections::BTreeSet<u16>>,
    encodings: &crate::glyph_encoding::FontEncodings,
    uni_fonts: &std::collections::HashMap<String, std::collections::BTreeSet<char>>,
) -> Vec<u8> {
    let mut buf = Vec::new();
    let mut img_counter = 0usize;

    for (idx, element) in page.contents.iter().enumerate() {
        match element {
            ContentElement::Text(_) | ContentElement::GlyphRun(_) => {
                let span = element.text_span().unwrap();
                let font_key = escape_name(&span.font_name);
                write_color_op(&mut buf, &span.fill_color, false);
                if span.stroke_width > 0.0 {
                    write_color_op(&mut buf, span.stroke_color.as_ref().unwrap_or(&span.fill_color), true);
                }
                write!(buf, "BT\n").unwrap();
                write!(buf, "/{} {} Tf\n", font_key, span.font_size).unwrap();
                if span.stroke_width > 0.0 {
                    write!(buf, "2 Tr {:.4} w\n", span.stroke_width).unwrap();
                }
                let scaled = (span.horizontal_scale - 100.0).abs() > 0.01 && span.horizontal_scale > 0.0;
                if scaled {
                    write!(buf, "{:.2} Tz\n", span.horizontal_scale).unwrap();
                }
                if span.character_spacing.abs() > 0.001 {
                    // PDF scales Tc by Tz; the layout's spacing is added unscaled
                    let tc = if scaled { span.character_spacing * 100.0 / span.horizontal_scale } else { span.character_spacing };
                    write!(buf, "{:.3} Tc\n", tc).unwrap();
                }
                let pdf_y = page.height - span.y;
                if span.skew.abs() > 1e-6 {
                    write!(buf, "1 0 {:.4} 1 {} {} Tm\n", span.skew, span.x, pdf_y).unwrap();
                } else {
                    write!(buf, "{} {} Td\n", span.x, pdf_y).unwrap();
                }
                if uni_fonts.contains_key(&font_key) {
                    write!(buf, "{} Tj\n", utf16_hex(&span.text)).unwrap();
                } else if cid_fonts.contains_key(&font_key) {
                    write!(
                        buf,
                        "<{}> Tj\n",
                        encodings[&font_key].encode(span, element.glyph_indices())
                    )
                    .unwrap();
                } else {
                    write!(buf, "({}) Tj\n", escape_pdf_string(&span.text)).unwrap();
                }
                write!(buf, "ET\n").unwrap();
                // Tc is text STATE, not part of the text object: it outlives ET and
                // spaced every later span that set none. Put it back after the span
                // that set it (blind-J ja/administrative__1fc69a4f: a ruby's 1pt and
                // 5pt spacing widened the whole table that followed, each glyph +1pt).
                if span.character_spacing.abs() > 0.001 {
                    write!(buf, "0 Tc\n").unwrap();
                }
                if span.stroke_width > 0.0 {
                    write!(buf, "0 Tr\n").unwrap();
                }
                if scaled {
                    write!(buf, "100 Tz\n").unwrap();
                }
            }
            ContentElement::Path(path) => {
                if let Some(ref fill) = path.fill {
                    write_color_op(&mut buf, fill, false);
                }
                if let Some(ref stroke) = path.stroke {
                    write_color_op(&mut buf, &stroke.color, true);
                    write!(buf, "{} w\n", stroke.width).unwrap();
                }
                for op in &path.operations {
                    match op {
                        PathOp::MoveTo(x, y) => {
                            let py = page.height - y;
                            write!(buf, "{x} {py} m\n").unwrap();
                        }
                        PathOp::LineTo(x, y) => {
                            let py = page.height - y;
                            write!(buf, "{x} {py} l\n").unwrap();
                        }
                        PathOp::CurveTo(x1, y1, x2, y2, x3, y3) => {
                            write!(
                                buf,
                                "{x1} {} {x2} {} {x3} {} c\n",
                                page.height - y1,
                                page.height - y2,
                                page.height - y3,
                            )
                            .unwrap();
                        }
                        PathOp::ClosePath => write!(buf, "h\n").unwrap(),
                    }
                }
                match (&path.fill, &path.stroke) {
                    (Some(_), Some(_)) => write!(buf, "B\n").unwrap(),
                    (Some(_), None) => write!(buf, "f\n").unwrap(),
                    (None, Some(_)) => write!(buf, "S\n").unwrap(),
                    (None, None) => write!(buf, "n\n").unwrap(),
                }
            }
            ContentElement::SaveState => {
                write!(buf, "q\n").unwrap();
            }
            ContentElement::RestoreState => {
                write!(buf, "Q\n").unwrap();
            }
            ContentElement::RotateCw { x, y } => {
                // x' = y + e, y' = -x + f with (px, py) fixed: a clockwise quarter turn.
                let (px, py) = (*x, page.height - *y);
                write!(buf, "0 -1 1 0 {} {} cm\n", px - py, px + py).unwrap();
            }
            ContentElement::RotateDeg { x, y, deg } => {
                // Clockwise on the page = negative in PDF's y-up space, (px, py) fixed.
                let (px, py) = (*x, page.height - *y);
                let (s, c) = deg.to_radians().sin_cos();
                let (a, b, cc, d) = (c, -s, s, c);
                let (e, f) = (px - (a * px + cc * py), py - (b * px + d * py));
                write!(buf, "{a} {b} {cc} {d} {e} {f} cm\n").unwrap();
            }
            ContentElement::ClipPath(clip) => {
                for op in &clip.operations {
                    match op {
                        PathOp::MoveTo(x, y) => {
                            let py = page.height - y;
                            write!(buf, "{x} {py} m\n").unwrap();
                        }
                        PathOp::LineTo(x, y) => {
                            let py = page.height - y;
                            write!(buf, "{x} {py} l\n").unwrap();
                        }
                        PathOp::CurveTo(x1, y1, x2, y2, x3, y3) => {
                            write!(
                                buf,
                                "{x1} {} {x2} {} {x3} {} c\n",
                                page.height - y1,
                                page.height - y2,
                                page.height - y3,
                            )
                            .unwrap();
                        }
                        PathOp::ClosePath => write!(buf, "h\n").unwrap(),
                    }
                }
                if clip.even_odd {
                    write!(buf, "W* n\n").unwrap();
                } else {
                    write!(buf, "W n\n").unwrap();
                }
            }
            ContentElement::Image(img) => {
                // Check if this image has an allocated XObject.
                if images.iter().any(|&(ci, _)| ci == idx) {
                    // Place image using cm (transformation matrix) + Do.
                    let pdf_y = page.height - img.y - img.height;
                    write!(buf, "q\n").unwrap();
                    write!(
                        buf,
                        "{} 0 0 {} {} {} cm\n",
                        img.width, img.height, img.x, pdf_y
                    )
                    .unwrap();
                    write!(buf, "/Im{img_counter} Do\n").unwrap();
                    write!(buf, "Q\n").unwrap();
                    img_counter += 1;
                }
            }
        }
    }

    buf
}

fn write_color_op(buf: &mut Vec<u8>, color: &Color, stroke: bool) {
    match color {
        Color::Gray(g) => {
            let op = if stroke { "G" } else { "g" };
            write!(buf, "{g} {op}\n").unwrap();
        }
        Color::Rgb(r, g, b) => {
            let op = if stroke { "RG" } else { "rg" };
            write!(buf, "{r} {g} {b} {op}\n").unwrap();
        }
        Color::Cmyk(c, m, y, k) => {
            let op = if stroke { "K" } else { "k" };
            write!(buf, "{c} {m} {y} {k} {op}\n").unwrap();
        }
    }
}

/// The fonts that carry text other than ASCII but no font program: a name the
/// caller could not find a file for. Written as a simple Type1 font, their text
/// went into the content stream as raw UTF-8 and every viewer read the bytes as
/// WinAnsi -- 知 came out as «ç\x9f¥» on screen and in the extracted text alike.
/// These go out as a composite font over the predefined Unicode CMap instead, so
/// a viewer draws them with a substitute Japanese face and extracts the real
/// characters. Keyed by the escaped font name, with every character the font
/// draws (for its ToUnicode map).
fn unicode_fallback_fonts(
    doc: &PdfDocument,
    cid_fonts: &std::collections::HashMap<String, std::collections::BTreeSet<u16>>,
) -> std::collections::HashMap<String, std::collections::BTreeSet<char>> {
    let mut out: std::collections::HashMap<String, std::collections::BTreeSet<char>> = Default::default();
    if std::env::var_os("OXI_PDF_UNI_FALLBACK_DISABLE").is_some() {
        return out;
    }
    let mut non_ascii: std::collections::HashSet<String> = Default::default();
    for page in &doc.pages {
        for el in &page.contents {
            let Some(span) = el.text_span() else { continue };
            let key = escape_name(&span.font_name);
            if cid_fonts.contains_key(&key) || doc.embedded_fonts.contains_key(&span.font_name) {
                continue;
            }
            if !span.text.is_ascii() {
                non_ascii.insert(key.clone());
            }
            out.entry(key).or_default().extend(span.text.chars());
        }
    }
    out.retain(|k, _| non_ascii.contains(k));
    out
}

/// `s` as UTF-16BE in a hex string: the codes of the `UniJIS-UTF16-H` CMap.
fn utf16_hex(s: &str) -> String {
    let mut out = String::with_capacity(2 + s.len() * 4);
    out.push('<');
    for unit in s.encode_utf16() {
        out.push_str(&format!("{unit:04X}"));
    }
    out.push('>');
    out
}

impl PdfWriter {
    /// A composite font with no font program over `UniJIS-UTF16-H` (Adobe-Japan1):
    /// the viewer supplies the outlines, the CMap names the characters.
    fn write_unicode_fallback_font(&mut self, name: &str, obj_num: u32, used: &std::collections::BTreeSet<char>) {
        let cid_num = self.alloc_obj();
        let desc_num = self.alloc_obj();
        let tu_num = self.alloc_obj();
        self.begin_obj(obj_num);
        write!(
            self.buf,
            "<< /Type /Font /Subtype /Type0 /BaseFont /{name} /Encoding /UniJIS-UTF16-H \
             /DescendantFonts [{cid_num} 0 R] /ToUnicode {tu_num} 0 R >>\n"
        )
        .unwrap();
        self.end_obj();
        // Adobe-Japan1 CIDs 1-95 are the proportional ASCII the CMap maps
        // U+0020-007E to (given Helvetica's widths: a sans is what a viewer
        // substitutes); 231-632 are the half-width forms.
        const ASCII_W: [u16; 95] = [
            278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
            556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
            1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
            667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
            333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
            556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
        ];
        let ascii_w: Vec<String> = ASCII_W.iter().map(|w| w.to_string()).collect();
        self.begin_obj(cid_num);
        write!(
            self.buf,
            "<< /Type /Font /Subtype /CIDFontType0 /BaseFont /{name} \
             /CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 6 >> \
             /FontDescriptor {desc_num} 0 R /DW 1000 /W [1 [{}] 231 632 500] >>\n",
            ascii_w.join(" ")
        )
        .unwrap();
        self.end_obj();
        self.begin_obj(desc_num);
        write!(
            self.buf,
            "<< /Type /FontDescriptor /FontName /{name} /Flags 6 /FontBBox [0 -141 1000 859] \
             /ItalicAngle 0 /Ascent 859 /Descent -141 /CapHeight 700 /StemV 80 >>\n"
        )
        .unwrap();
        self.end_obj();
        let mut cmap = String::from(
            "/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n\
             /CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n\
             /CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n\
             3 begincodespacerange\n<0000> <D7FF>\n<D800DC00> <DBFFDFFF>\n<E000> <FFFF>\nendcodespacerange\n",
        );
        let pairs: Vec<String> = used
            .iter()
            .map(|c| {
                let hex = utf16_hex(&c.to_string());
                format!("{hex} {hex}")
            })
            .collect();
        for chunk in pairs.chunks(100) {
            cmap.push_str(&format!("{} beginbfchar\n", chunk.len()));
            for p in chunk {
                cmap.push_str(p);
                cmap.push('\n');
            }
            cmap.push_str("endbfchar\n");
        }
        cmap.push_str("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
        let data = compress(cmap.as_bytes());
        self.begin_obj(tu_num);
        write!(self.buf, "<< /Length {} /Filter /FlateDecode >>\nstream\n", data.len()).unwrap();
        self.buf.extend_from_slice(&data);
        write!(self.buf, "\nendstream\n").unwrap();
        self.end_obj();
    }
}

/// A PDF text string for the info dictionary (ISO 32000-1 7.9.2.2): a literal
/// string when the text is ASCII, otherwise UTF-16BE with a byte order mark,
/// written in hex. Raw UTF-8 between parentheses reads as PDFDocEncoding, so
/// a Japanese title would come out as mojibake in every viewer.
fn text_string(s: &str) -> String {
    if s.is_ascii() {
        return format!("({})", escape_pdf_string(s));
    }
    let mut out = String::with_capacity(4 + s.len() * 4 + 2);
    out.push_str("<FEFF");
    for unit in s.encode_utf16() {
        out.push_str(&format!("{unit:04X}"));
    }
    out.push('>');
    out
}

fn escape_pdf_string(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '(' => out.push_str("\\("),
            ')' => out.push_str("\\)"),
            '\\' => out.push_str("\\\\"),
            _ => out.push(c),
        }
    }
    out
}

pub(crate) fn escape_name(s: &str) -> String {
    // PDF name escaping: strip leading '/', encode special chars with #XX.
    let s = s.strip_prefix('/').unwrap_or(s);
    let mut out = String::with_capacity(s.len());
    for b in s.bytes() {
        match b {
            // Characters that must be escaped in PDF name objects
            b' '
            | b'#'
            | b'('
            | b')'
            | b'<'
            | b'>'
            | b'['
            | b']'
            | b'{'
            | b'}'
            | b'/'
            | b'%'
            | 0..=0x20
            | 0x7F..=0xFF => {
                out.push_str(&format!("#{:02X}", b));
            }
            _ => out.push(b as char),
        }
    }
    out
}

/// Build a ToUnicode CMap that maps CIDs (= UTF-16 code units) back to Unicode.
/// This allows PDF readers to extract text when copying/searching.
fn build_tounicode_cmap(used_chars: &std::collections::BTreeSet<u16>) -> Vec<u8> {
    let mut buf = Vec::new();
    write!(buf, "/CIDInit /ProcSet findresource begin\n").unwrap();
    write!(buf, "12 dict begin\n").unwrap();
    write!(buf, "begincmap\n").unwrap();
    write!(
        buf,
        "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n"
    )
    .unwrap();
    write!(buf, "/CMapName /Adobe-Identity-UCS def\n").unwrap();
    write!(buf, "/CMapType 2 def\n").unwrap();
    write!(buf, "1 begincodespacerange\n").unwrap();
    write!(buf, "<0000> <FFFF>\n").unwrap();
    write!(buf, "endcodespacerange\n").unwrap();

    // Write bfchar entries in chunks of 100 (PDF spec limit).
    let chars: Vec<u16> = used_chars.iter().copied().collect();
    for chunk in chars.chunks(100) {
        write!(buf, "{} beginbfchar\n", chunk.len()).unwrap();
        for &code in chunk {
            write!(buf, "<{:04X}> <{:04X}>\n", code, code).unwrap();
        }
        write!(buf, "endbfchar\n").unwrap();
    }

    write!(buf, "endcmap\n").unwrap();
    write!(buf, "CMapName currentdict /CMap defineresource pop\n").unwrap();
    write!(buf, "end\nend\n").unwrap();
    buf
}

/// Encode a string as UTF-16BE hex for use with CIDFont (Identity-H encoding).
fn encode_utf16be_hex(s: &str) -> String {
    let mut hex = String::new();
    for code_unit in s.encode_utf16() {
        use std::fmt::Write;
        write!(hex, "{:04X}", code_unit).unwrap();
    }
    hex
}

/// OXI_PDF_SYMBOL_TOUNICODE (2026-11-12, default ON, opt-out _DISABLE): the text a
/// Symbol-font private-use character copies out as, as Word's PDF writes it. Word maps
/// only these eleven and leaves every other U+F0xx as it is (`_pb_symbol_tounicode_gen.py`,
/// U+F020..U+F0FF through Word's PDF export); a list bullet U+F0B7 copied out as U+F0B7
/// from the CLI's PDF, as «•» from Word's.
fn symbol_pua_to_unicode(u: u32) -> u32 {
    match u {
        0xF028 => 0x28,
        0xF029 => 0x29,
        0xF02B => 0x2B,
        0xF02D => 0x2212,
        0xF03D => 0x3D,
        0xF05E => 0x22A5,
        0xF0AE => 0x2192,
        0xF0B7 => 0x2022,
        0xF0BE => 0x23AF,
        0xF0D3 | 0xF0E3 => 0xA9,
        other => other,
    }
}

/// Build a ToUnicode CMap from an explicit CID→Unicode mapping.
/// Used when CIDs are glyph IDs (not Unicode codepoints).
fn build_tounicode_cmap_from_map(map: &std::collections::HashMap<u16, u32>) -> Vec<u8> {
    let mut buf = Vec::new();
    write!(buf, "/CIDInit /ProcSet findresource begin\n").unwrap();
    write!(buf, "12 dict begin\n").unwrap();
    write!(buf, "begincmap\n").unwrap();
    write!(
        buf,
        "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n"
    )
    .unwrap();
    write!(buf, "/CMapName /Adobe-Identity-UCS def\n").unwrap();
    write!(buf, "/CMapType 2 def\n").unwrap();
    write!(buf, "1 begincodespacerange\n").unwrap();
    write!(buf, "<0000> <FFFF>\n").unwrap();
    write!(buf, "endcodespacerange\n").unwrap();

    let mut entries: Vec<(u16, u32)> = map.iter().map(|(&k, &v)| (k, v)).collect();
    entries.sort();
    for chunk in entries.chunks(100) {
        write!(buf, "{} beginbfchar\n", chunk.len()).unwrap();
        for &(cid, unicode) in chunk {
            let ch = char::from_u32(unicode).expect("Unicode scalar from source text");
            write!(
                buf,
                "<{:04X}> <{}>\n",
                cid,
                encode_utf16be_hex(&ch.to_string())
            )
            .unwrap();
        }
        write!(buf, "endbfchar\n").unwrap();
    }

    write!(buf, "endcmap\n").unwrap();
    write!(buf, "CMapName currentdict /CMap defineresource pop\n").unwrap();
    write!(buf, "end\nend\n").unwrap();
    buf
}

fn compress(data: &[u8]) -> Vec<u8> {
    let mut encoder = ZlibEncoder::new(Vec::new(), Compression::default());
    encoder.write_all(data).unwrap();
    encoder.finish().unwrap()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn make_simple_doc() -> PdfDocument {
        PdfDocument {
            version: PdfVersion::new(1, 7),
            info: DocumentInfo {
                title: Some("Test Document".into()),
                author: Some("Oxi".into()),
                ..Default::default()
            },
            pages: vec![Page {
                width: 612.0,
                height: 792.0,
                media_box: Rectangle {
                    llx: 0.0,
                    lly: 0.0,
                    urx: 612.0,
                    ury: 792.0,
                },
                crop_box: None,
                contents: vec![ContentElement::Text(TextSpan {
                    x: 72.0,
                    y: 72.0,
                    text: "Hello, PDF!".into(),
                    font_name: "F1".into(),
                    font_size: 12.0,
                    fill_color: Color::Gray(0.0),
                    character_spacing: 0.0, stroke_width: 0.0, skew: 0.0, horizontal_scale: 100.0, stroke_color: None,
                })],
                rotation: 0,
            }],
            outline: Vec::new(),
            embedded_fonts: HashMap::new(),
        }
    }

    #[test]
    fn test_write_pdf_header() {
        let doc = make_simple_doc();
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);
        assert!(s.starts_with("%PDF-1.7"));
    }

    #[test]
    fn test_write_pdf_has_eof() {
        let doc = make_simple_doc();
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);
        assert!(s.contains("%%EOF"));
    }

    #[test]
    fn test_write_pdf_has_xref() {
        let doc = make_simple_doc();
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);
        assert!(s.contains("xref"));
        assert!(s.contains("trailer"));
        assert!(s.contains("startxref"));
    }

    #[test]
    fn test_write_pdf_has_catalog() {
        let doc = make_simple_doc();
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);
        assert!(s.contains("/Type /Catalog"));
        assert!(s.contains("/Type /Pages"));
        assert!(s.contains("/Type /Page"));
    }

    #[test]
    fn test_write_pdf_info() {
        let doc = make_simple_doc();
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);
        assert!(s.contains("/Title (Test Document)"));
        assert!(s.contains("/Author (Oxi)"));
        assert!(s.contains("/Producer (oxipdf-core"));
    }

    #[test]
    fn test_roundtrip_structure() {
        let doc = make_simple_doc();
        let bytes = write_pdf(&doc);

        // The output should be parseable by our own parser.
        let parsed = crate::parse_pdf(&bytes).unwrap();
        assert_eq!(parsed.version, PdfVersion::new(1, 7));
        assert_eq!(parsed.pages.len(), 1);
        assert!((parsed.pages[0].width - 612.0).abs() < 0.01);
        assert!((parsed.pages[0].height - 792.0).abs() < 0.01);
    }

    #[test]
    fn test_roundtrip_text() {
        let doc = make_simple_doc();
        let bytes = write_pdf(&doc);

        let parsed = crate::parse_pdf(&bytes).unwrap();
        assert!(!parsed.pages[0].contents.is_empty());
        match &parsed.pages[0].contents[0] {
            ContentElement::Text(span) => {
                assert_eq!(span.text, "Hello, PDF!");
                assert_eq!(span.font_size, 12.0);
            }
            _ => panic!("expected text element"),
        }
    }

    #[test]
    fn test_escape_string() {
        assert_eq!(escape_pdf_string("hello"), "hello");
        assert_eq!(escape_pdf_string("a(b)c"), "a\\(b\\)c");
        assert_eq!(escape_pdf_string("a\\b"), "a\\\\b");
        assert_eq!(text_string("a(b)"), "(a\\(b\\))");
        assert_eq!(text_string("見積書"), "<FEFF898B7A4D66F8>");
        assert_eq!(text_string("𠀋"), "<FEFFD840DC0B>");
    }

    #[test]
    fn test_multi_page() {
        let doc = PdfDocument {
            version: PdfVersion::new(1, 7),
            info: DocumentInfo::default(),
            pages: vec![
                Page {
                    width: 612.0,
                    height: 792.0,
                    media_box: Rectangle {
                        llx: 0.0,
                        lly: 0.0,
                        urx: 612.0,
                        ury: 792.0,
                    },
                    crop_box: None,
                    contents: vec![],
                    rotation: 0,
                },
                Page {
                    width: 595.0,
                    height: 842.0,
                    media_box: Rectangle {
                        llx: 0.0,
                        lly: 0.0,
                        urx: 595.0,
                        ury: 842.0,
                    },
                    crop_box: None,
                    contents: vec![],
                    rotation: 0,
                },
            ],
            outline: Vec::new(),
            embedded_fonts: HashMap::new(),
        };
        let bytes = write_pdf(&doc);
        let parsed = crate::parse_pdf(&bytes).unwrap();
        assert_eq!(parsed.pages.len(), 2);
        assert!((parsed.pages[1].width - 595.0).abs() < 0.01);
    }

    #[test]
    fn test_write_pdf_with_image() {
        // 2x2 red pixel image (RGB, 8bpc).
        let pixel_data = vec![
            255, 0, 0, 255, 0, 0, // row 1: red, red
            255, 0, 0, 255, 0, 0, // row 2: red, red
        ];
        let doc = PdfDocument {
            version: PdfVersion::new(1, 7),
            info: DocumentInfo::default(),
            pages: vec![Page {
                width: 612.0,
                height: 792.0,
                media_box: Rectangle {
                    llx: 0.0,
                    lly: 0.0,
                    urx: 612.0,
                    ury: 792.0,
                },
                crop_box: None,
                contents: vec![ContentElement::Image(ImageData {
                    x: 100.0,
                    y: 100.0,
                    width: 200.0,
                    height: 200.0,
                    data: pixel_data,
                    color_space: ColorSpace::DeviceRgb,
                    bits_per_component: 8,
                    pixel_width: 200,
                    pixel_height: 200,
                    alpha: None,
                })],
                rotation: 0,
            }],
            outline: Vec::new(),
            embedded_fonts: HashMap::new(),
        };
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);
        assert!(s.contains("/Type /XObject"));
        assert!(s.contains("/Subtype /Image"));
        assert!(s.contains("/ColorSpace /DeviceRGB"));
        assert!(s.contains("/Im0"));

        // Should be parseable.
        let parsed = crate::parse_pdf(&bytes).unwrap();
        assert_eq!(parsed.pages.len(), 1);
    }

    #[test]
    fn test_write_pdf_japanese_cidfont() {
        let doc = PdfDocument {
            version: PdfVersion::new(1, 7),
            info: DocumentInfo {
                title: Some("日本語テスト".into()),
                ..Default::default()
            },
            pages: vec![Page {
                width: 595.0,
                height: 842.0,
                media_box: Rectangle {
                    llx: 0.0,
                    lly: 0.0,
                    urx: 595.0,
                    ury: 842.0,
                },
                crop_box: None,
                contents: vec![ContentElement::Text(TextSpan {
                    x: 72.0,
                    y: 72.0,
                    text: "こんにちは世界".into(),
                    font_name: "MSGothic".into(),
                    font_size: 12.0,
                    fill_color: Color::Gray(0.0),
                    character_spacing: 0.0, stroke_width: 0.0, skew: 0.0, horizontal_scale: 100.0, stroke_color: None,
                })],
                rotation: 0,
            }],
            outline: Vec::new(),
            // Japanese text alone is not what makes a composite font; holding
            // the face's data is. The test used to pass an empty map, which
            // produced an /Identity-H font with no program behind it — every
            // glyph id in the content stream pointing at nothing.
            embedded_fonts: {
                let mut unicode_to_gid = HashMap::new();
                let mut cid_widths = HashMap::new();
                for (i, ch) in "こんにちは世界".chars().enumerate() {
                    unicode_to_gid.insert(ch as u32, (i + 1) as u16);
                    cid_widths.insert((i + 1) as u16, 1000u16);
                }
                let mut map = HashMap::new();
                map.insert(
                    "MSGothic".to_string(),
                    EmbeddedFont {
                        data: b"not-a-real-font".to_vec(),
                        format: FontFormat::TrueType,
                        unicode_to_gid,
                        cid_widths,
                        ps_name: Some("MS-Gothic".to_string()),
                    },
                );
                map
            },
        };
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);
        // Should use Type0/CIDFont, not Type1
        assert!(s.contains("/Subtype /Type0"), "expected Type0 font");
        assert!(
            s.contains("/FontFile2"),
            "a composite font must carry its program"
        );
        assert!(
            s.contains("/Encoding /Identity-H"),
            "expected Identity-H encoding"
        );
        assert!(
            s.contains("/Subtype /CIDFontType2"),
            "expected CIDFontType2"
        );
        assert!(s.contains("/ToUnicode"), "expected ToUnicode reference");
        // Content stream should have hex string, not parenthesized string
        // Verify the PDF is structurally valid by parsing
        let parsed = crate::parse_pdf(&bytes).unwrap();
        assert_eq!(parsed.pages.len(), 1);
    }

    #[test]
    fn test_write_pdf_mixed_ascii_and_japanese() {
        let doc = PdfDocument {
            version: PdfVersion::new(1, 7),
            info: DocumentInfo::default(),
            pages: vec![Page {
                width: 612.0,
                height: 792.0,
                media_box: Rectangle {
                    llx: 0.0,
                    lly: 0.0,
                    urx: 612.0,
                    ury: 792.0,
                },
                crop_box: None,
                contents: vec![
                    ContentElement::Text(TextSpan {
                        x: 72.0,
                        y: 72.0,
                        text: "Hello".into(),
                        font_name: "Helvetica".into(),
                        font_size: 12.0,
                        fill_color: Color::Gray(0.0),
                        character_spacing: 0.0, stroke_width: 0.0, skew: 0.0, horizontal_scale: 100.0, stroke_color: None,
                    }),
                    ContentElement::Text(TextSpan {
                        x: 72.0,
                        y: 100.0,
                        text: "日本語テキスト".into(),
                        font_name: "MSGothic".into(),
                        font_size: 12.0,
                        fill_color: Color::Gray(0.0),
                        character_spacing: 0.0, stroke_width: 0.0, skew: 0.0, horizontal_scale: 100.0, stroke_color: None,
                    }),
                ],
                rotation: 0,
            }],
            outline: Vec::new(),
            embedded_fonts: HashMap::new(),
        };
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);
        // Neither face has font data here, so neither may claim to be a
        // composite font. This used to assert Type0 for the Japanese run, on
        // the reasoning that non-ASCII text needs Identity-H — but Identity-H
        // writes raw glyph numbers, and with no font in the file to read them
        // the page is undecodable. A /Type1 naming "MSGothic" at least gives
        // the viewer something to substitute.
        assert!(
            s.contains("/Subtype /Type1"),
            "expected Type1 for ASCII font"
        );
        // The Japanese run's face has no data: it goes out over the predefined
        // Unicode CMap (UniJIS-UTF16-H), which a viewer can resolve without a
        // font file -- never over Identity-H, whose raw glyph ids it cannot.
        assert!(
            s.contains("/BaseFont /MSGothic /Encoding /UniJIS-UTF16-H"),
            "a face with no font data and Japanese text goes out over the Unicode CMap"
        );
        assert!(
            !s.contains("/Encoding /Identity-H"),
            "Identity-H without a font file leaves raw glyph ids nothing to resolve against"
        );
    }

    /// Every composite font in the output must carry its font program. The
    /// pair of rules that decide this are easy to get half-right, so assert
    /// the invariant itself rather than either half.
    #[test]
    fn every_composite_font_carries_its_font_file() {
        let mut unicode_to_gid = HashMap::new();
        let mut cid_widths = HashMap::new();
        unicode_to_gid.insert('あ' as u32, 5u16);
        cid_widths.insert(5u16, 1000u16);
        let mut embedded_fonts = HashMap::new();
        embedded_fonts.insert(
            "HasData".to_string(),
            EmbeddedFont {
                data: b"not-a-real-font".to_vec(),
                format: FontFormat::TrueType,
                unicode_to_gid,
                cid_widths,
                ps_name: None,
            },
        );

        let span = |text: &str, font: &str, y: f64| {
            ContentElement::Text(TextSpan {
                x: 72.0,
                y,
                text: text.into(),
                font_name: font.into(),
                font_size: 12.0,
                fill_color: Color::Gray(0.0),
                character_spacing: 0.0, stroke_width: 0.0, skew: 0.0, horizontal_scale: 100.0, stroke_color: None,
            })
        };
        let doc = PdfDocument {
            version: PdfVersion::new(1, 7),
            info: DocumentInfo::default(),
            pages: vec![Page {
                width: 612.0,
                height: 792.0,
                media_box: Rectangle {
                    llx: 0.0,
                    lly: 0.0,
                    urx: 612.0,
                    ury: 792.0,
                },
                crop_box: None,
                contents: vec![
                    span("あ", "HasData", 72.0),
                    // Non-ASCII text in a face we hold nothing for — a symbol
                    // font whose file could not be read, say.
                    span("\u{F0B7}", "NoData", 100.0),
                ],
                rotation: 0,
            }],
            outline: Vec::new(),
            embedded_fonts,
        };
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);

        let composites = s.matches("/Subtype /CIDFontType2").count();
        let font_files = s.matches("/FontFile2").count();
        assert_eq!(composites, 1, "only the face with data may be composite");
        assert_eq!(
            font_files, composites,
            "every composite font must carry its font program"
        );
        assert!(
            s.contains("/BaseFont /NoData /Encoding /UniJIS-UTF16-H"),
            "the face with no data falls back to the Unicode CMap, not raw bytes"
        );
    }

    /// A face with no font program and Japanese text: the text must not go out
    /// as raw UTF-8 under a bare Type1 font (every viewer read those bytes as
    /// WinAnsi), but as UTF-16 codes of a composite font over UniJIS-UTF16-H
    /// with a ToUnicode map, so it draws in a substitute face and extracts.
    #[test]
    fn test_missing_face_japanese_is_unicode_composite() {
        let doc = PdfDocument {
            version: PdfVersion::new(1, 7),
            info: DocumentInfo::default(),
            pages: vec![Page {
                width: 612.0,
                height: 792.0,
                media_box: Rectangle { llx: 0.0, lly: 0.0, urx: 612.0, ury: 792.0 },
                crop_box: None,
                contents: vec![
                    ContentElement::Text(TextSpan {
                        x: 72.0, y: 72.0, text: "知恵 abc".into(), font_name: "NoSuchMincho".into(),
                        font_size: 12.0, fill_color: Color::Gray(0.0),
                        character_spacing: 0.0, stroke_width: 0.0, skew: 0.0, horizontal_scale: 100.0, stroke_color: None,
                    }),
                    ContentElement::Text(TextSpan {
                        x: 72.0, y: 90.0, text: "plain".into(), font_name: "NoSuchMincho".into(),
                        font_size: 12.0, fill_color: Color::Gray(0.0),
                        character_spacing: 0.0, stroke_width: 0.0, skew: 0.0, horizontal_scale: 100.0, stroke_color: None,
                    }),
                    ContentElement::Text(TextSpan {
                        x: 72.0, y: 108.0, text: "ascii only".into(), font_name: "Helvetica".into(),
                        font_size: 12.0, fill_color: Color::Gray(0.0),
                        character_spacing: 0.0, stroke_width: 0.0, skew: 0.0, horizontal_scale: 100.0, stroke_color: None,
                    }),
                ],
                rotation: 0,
            }],
            outline: Vec::new(),
            embedded_fonts: HashMap::new(),
        };
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);
        if let Some(path) = std::env::var_os("OXI_DUMP_TEST_PDF") {
            std::fs::write(path, &bytes).unwrap();
        }
        assert!(s.contains("/BaseFont /NoSuchMincho /Encoding /UniJIS-UTF16-H"), "missing face must be a Unicode composite");
        assert!(s.contains("/Ordering (Japan1)"));
        // the content streams, inflated
        let mut text = String::new();
        let mut rest = &bytes[..];
        while let Some(at) = rest.windows(7).position(|w| w == b"stream
") {
            let body = &rest[at + 7..];
            let end = body.windows(9).position(|w| w == b"endstream").unwrap_or(body.len());
            let mut out = Vec::new();
            use std::io::Read;
            if flate2::read::ZlibDecoder::new(&body[..end]).read_to_end(&mut out).is_ok() {
                text.push_str(&String::from_utf8_lossy(&out));
            } else {
                text.push_str(&String::from_utf8_lossy(&body[..end]));
            }
            rest = &body[(end + 9).min(body.len())..];
        }
        // the ASCII span in the same font uses the same 2-byte codes
        assert!(text.contains("<77E560750020006100620063> Tj"), "知恵 abc as UTF-16BE");
        assert!(text.contains("<0070006C00610069006E> Tj"), "plain as UTF-16BE");
        assert!(text.contains("<77E5> <77E5>"), "ToUnicode maps 知 to itself");
        // the raw UTF-8 of 知 (E7 9F A5) never appears
        assert!(!bytes.windows(3).any(|w| w == [0xE7, 0x9F, 0xA5]));
        // an ASCII-only missing face stays the simple base-14 font
        assert!(s.contains("/Subtype /Type1 /BaseFont /Helvetica"));
        assert!(text.contains("(ascii only) Tj"));
    }

    /// A face we hold font data for must be embedded even when its text is
    /// pure ASCII. Writing it as a bare /Type1 leaves the viewer to pick the
    /// outlines *and* the advances, which is how English documents used to
    /// come out spaced by whatever font the reader happened to substitute.
    #[test]
    fn test_ascii_run_with_embedded_font_is_composite() {
        let mut unicode_to_gid = HashMap::new();
        let mut cid_widths = HashMap::new();
        for (i, ch) in "Hello".chars().enumerate() {
            let gid = (i + 1) as u16;
            unicode_to_gid.insert(ch as u32, gid);
            // Anything but the 1000 default, so it must reach the /W array.
            cid_widths.insert(gid, 500 + gid);
        }
        let mut embedded_fonts = HashMap::new();
        embedded_fonts.insert(
            "FArial".to_string(),
            EmbeddedFont {
                data: b"not-a-real-font".to_vec(),
                format: FontFormat::TrueType,
                unicode_to_gid,
                cid_widths,
                ps_name: Some("ArialMT".to_string()),
            },
        );

        let doc = PdfDocument {
            version: PdfVersion::new(1, 7),
            info: DocumentInfo::default(),
            pages: vec![Page {
                width: 612.0,
                height: 792.0,
                media_box: Rectangle {
                    llx: 0.0,
                    lly: 0.0,
                    urx: 612.0,
                    ury: 792.0,
                },
                crop_box: None,
                contents: vec![ContentElement::Text(TextSpan {
                    x: 72.0,
                    y: 72.0,
                    text: "Hello".into(),
                    font_name: "FArial".into(),
                    font_size: 12.0,
                    fill_color: Color::Gray(0.0),
                    character_spacing: 0.0, stroke_width: 0.0, skew: 0.0, horizontal_scale: 100.0, stroke_color: None,
                })],
                rotation: 0,
            }],
            outline: Vec::new(),
            embedded_fonts,
        };
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);
        assert!(
            s.contains("/Subtype /Type0"),
            "embedded ASCII face must be composite"
        );
        assert!(
            s.contains("/Subtype /CIDFontType2"),
            "expected a CIDFont descendant"
        );
        assert!(
            s.contains("/BaseFont /ArialMT"),
            "expected the face's PostScript name"
        );
        assert!(s.contains("/W ["), "expected a per-glyph width array");
        assert!(
            !s.contains("/Subtype /Type1"),
            "an embedded face must not also go out as a bare Type1"
        );
    }

    #[test]
    fn test_encode_utf16be_hex() {
        // ASCII
        assert_eq!(encode_utf16be_hex("A"), "0041");
        // Japanese
        assert_eq!(encode_utf16be_hex("あ"), "3042");
        // Mixed
        assert_eq!(encode_utf16be_hex("Aあ"), "00413042");
    }

    #[test]
    fn test_write_pdf_font_resources() {
        let doc = make_simple_doc();
        let bytes = write_pdf(&doc);
        let s = String::from_utf8_lossy(&bytes);
        assert!(s.contains("/Font <<"));
        assert!(s.contains("/F1"));
        assert!(s.contains("/BaseFont /F1"));
    }
}
