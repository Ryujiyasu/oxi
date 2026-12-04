// SPDX-License-Identifier: MIT OR Apache-2.0

//! Slides as PDF in the browser; the pages come from `oxidocs_render::pptx`,
//! shared with `oxidocs pptx-to-pdf`. The browser has no font files to read,
//! so the slides are drawn with the faces Oxidocs ships and the programs
//! registered at run time, as the phone app draws them.

use wasm_bindgen::prelude::*;

/// Convert a presentation (.pptx) to PDF bytes, one page per slide. What the
/// pages do not draw as PowerPoint does (charts, some effects) is left out.
/// `title` becomes the PDF's title when it is not empty.
#[wasm_bindgen]
pub fn pptx_to_pdf(data: &[u8], title: &str) -> Result<Vec<u8>, JsError> {
    let pres = oxislides_core::parse_pptx(data).map_err(|e| JsError::new(&e.to_string()))?;
    let (mut doc, _unsupported) = oxidocs_render::pptx::pages(&pres, &oxidocs_render::pptx::BundledFonts);
    let title = title.trim();
    if !title.is_empty() {
        doc.info.title = Some(title.to_string());
    }
    oxipdf_core::write_pdf_checked(&doc).map_err(|e| JsError::new(&format!("PDF glyph encoding: {e:?}")))
}
