// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

// Diagnostic tool: emits a textual line-by-line layout dump. Some scratch
// counters (para_y, para_line_count) are kept for ad-hoc instrumentation.
#![allow(unused_variables, unused_assignments)]

use oxidocs_core::{parse_docx, layout};
use std::io::Write;

fn main() {
    let args: Vec<String> = std::env::args().collect();
    if args.len() < 2 {
        eprintln!("Usage: layout_json <docx_file> [--structure]");
        std::process::exit(1);
    }
    let structure_mode = args.iter().any(|a| a == "--structure");

    let data = std::fs::read(&args[1]).expect("failed to read file");
    let doc = parse_docx(&data).expect("parse failed");
    let engine = layout::LayoutEngine::for_document(&doc);
    let result = engine.layout(&doc);

    let stdout = std::io::stdout();
    let mut out = stdout.lock();

    if structure_mode {
        // Structural output: paragraphs with line info, table rows
        output_structure(&result, &mut out);
    } else {
        // Legacy flat output for backward compatibility
        output_flat(&result, &mut out);
    }
}

fn output_flat(result: &layout::LayoutResult, out: &mut impl Write) {
    for (pi, page) in result.pages.iter().enumerate() {
        writeln!(out, "PAGE\t{}\t{}\t{}", pi, page.width, page.height).unwrap();
        for elem in &page.elements {
            match &elem.content {
                layout::LayoutContent::Text { text, font_size, font_family, bold, italic, underline, strikethrough, color, highlight, .. } => {
                    let ff = font_family.as_deref().unwrap_or("Calibri");
                    let col = color.as_deref().unwrap_or("#000000");
                    let hl = highlight.as_deref().unwrap_or("");
                    writeln!(out, "TEXT\t{:.3}\t{:.3}\t{:.1}\t{:.3}\t{}\t{}\t{}\t{}\t{}\t{}\t{}\t{}",
                        elem.x, elem.y, elem.width, elem.height,
                        font_size, ff, *bold as u8, *italic as u8, *underline as u8, *strikethrough as u8,
                        col, hl
                    ).unwrap();
                    writeln!(out, "T\t{}", text).unwrap();
                }
                layout::LayoutContent::TableBorder { x1, y1, x2, y2, ref color, width, style: _ } => {
                    let col = color.as_deref().unwrap_or("#000000");
                    writeln!(out, "BORDER\t{:.3}\t{:.3}\t{:.3}\t{:.3}\t{}\t{}", x1, y1, x2, y2, col, width).unwrap();
                }
                layout::LayoutContent::CellShading { ref color } => {
                    writeln!(out, "BG\t{:.3}\t{:.3}\t{:.1}\t{:.3}\t{}", elem.x, elem.y, elem.width, elem.height, color).unwrap();
                }
                layout::LayoutContent::Image { .. } => {
                    writeln!(out, "IMG\t{:.3}\t{:.3}\t{:.1}\t{:.3}", elem.x, elem.y, elem.width, elem.height).unwrap();
                }
                layout::LayoutContent::AlphaRect { ref fill, alpha } => {
                    writeln!(out, "ALPHA\t{:.3}\t{:.3}\t{:.1}\t{:.3}\t{}\t{:.3}", elem.x, elem.y, elem.width, elem.height, fill, alpha).unwrap();
                }
                layout::LayoutContent::BoxRect { ref fill, ref stroke_color, stroke_width, corner_radius } => {
                    let f = fill.as_deref().unwrap_or("");
                    let s = stroke_color.as_deref().unwrap_or("");
                    writeln!(out, "BOX\t{:.3}\t{:.3}\t{:.1}\t{:.3}\t{}\t{}\t{}\t{}", elem.x, elem.y, elem.width, elem.height, f, s, stroke_width, corner_radius).unwrap();
                }
                layout::LayoutContent::ClipStart | layout::LayoutContent::ClipEnd => {}
                layout::LayoutContent::PresetShape { .. } => {}
                layout::LayoutContent::WatermarkText { .. } => {}
                layout::LayoutContent::Balloon { comment_id, author, resolved, .. } => {
                    writeln!(out, "BALLOON\t{:.3}\t{:.3}\t{:.1}\t{:.3}\t{}\t{}\t{}", elem.x, elem.y, elem.width, elem.height, comment_id, author, *resolved as u8).unwrap();
                }
                layout::LayoutContent::BalloonConnector { from_x, from_y, to_x, to_y, color_hex } => {
                    writeln!(out, "CONNECTOR\t{:.3}\t{:.3}\t{:.3}\t{:.3}\t{}", from_x, from_y, to_x, to_y, color_hex).unwrap();
                }
                layout::LayoutContent::VectorPath { segs, .. } => {
                    writeln!(out, "VECTORPATH\t{:.3}\t{:.3}\t{:.1}\t{:.3}\t{}", elem.x, elem.y, elem.width, elem.height, segs.len()).unwrap();
                }
            }
        }
    }
}

fn output_structure(result: &layout::LayoutResult, out: &mut impl Write) {
    // Reconstruct paragraph/table structure from layout elements.
    // Uses paragraph_index metadata + Y positions to identify:
    //  - Paragraph boundaries (paragraph_index changes)
    //  - Lines within paragraphs (Y position changes within same paragraph_index)
    //  - Table regions (elements without paragraph_index, bounded by TableBorder elements)
    for (pi, page) in result.pages.iter().enumerate() {
        writeln!(out, "PAGE\t{}\t{}\t{}", pi, page.width, page.height).unwrap();

        // Group text elements by paragraph_index
        let mut current_para: Option<usize> = None;
        let mut current_line_y: Option<f32> = None;
        let mut line_chars: usize = 0;
        let mut para_y: f32 = 0.0;
        let mut para_line_count: usize = 0;
        let mut in_table = false;
        let mut table_rows: Vec<f32> = Vec::new(); // unique Y positions of table row borders
        // Track min Y of the first line for mixed-font baseline alignment.
        // Word COM reports paragraph Y as the top of the line (= min Y across fragments),
        // not the Y of any individual fragment which may be shifted by baseline_adjust.
        let mut first_line_min_y: f32 = 0.0;
        let mut current_line_min_y: f32 = f32::MAX; // min Y across fragments of current line
        let mut pending_para_emit: Option<usize> = None; // para index to emit once first line scanned

        for elem in &page.elements {
            match &elem.content {
                layout::LayoutContent::Text { ref text, .. } => {
                    let para_idx = elem.paragraph_index;
                    let ey = (elem.y * 2.0).round() / 2.0; // round to 0.5pt

                    // Detect paragraph boundary
                    if para_idx != current_para {
                        // Emit deferred PARA if still pending (single-line paragraph)
                        if let Some(idx) = pending_para_emit.take() {
                            writeln!(out, "PARA\t{}\ty={:.2}", idx, first_line_min_y).unwrap();
                        }
                        // Flush previous paragraph
                        if current_para.is_some() && line_chars > 0 {
                            writeln!(out, "  LINE\ty={:.2}\tchars={}", current_line_y.unwrap_or(0.0), line_chars).unwrap();
                        }
                        // End table if a body paragraph appears after table content
                        if in_table && para_idx.is_some() && elem.paragraph_index != current_para {
                            // Emit collected table rows
                            if table_rows.len() >= 2 {
                                table_rows.sort_by(|a, b| a.partial_cmp(b).unwrap());
                                table_rows.dedup();
                                writeln!(out, "TABLE_ROWS\t{}", table_rows.len() - 1).unwrap();
                                for i in 0..table_rows.len() - 1 {
                                    writeln!(out, "  ROW\t{}\ty={:.2}\th={:.2}", i, table_rows[i], table_rows[i + 1] - table_rows[i]).unwrap();
                                }
                            }
                            in_table = false;
                            table_rows.clear();
                        }
                        // Start new paragraph: defer PARA emit until we've scanned
                        // all fragments on the first line to find the min Y (handles
                        // baseline alignment where individual fragments are shifted down).
                        first_line_min_y = elem.y;
                        current_line_min_y = elem.y;
                        pending_para_emit = if !in_table { para_idx } else { None };
                        current_para = para_idx;
                        current_line_y = Some(ey);
                        line_chars = 0;
                        para_y = elem.y;
                        para_line_count = 0;
                    }

                    // Track min Y for the current line (baseline alignment correction).
                    // Mixed fonts on same line have different Y due to baseline_adjust;
                    // the min Y corresponds to the tallest font (= line top, matching Word COM).
                    // Apply to ALL lines (including subsequent), not just the first.
                    if pending_para_emit.is_some() {
                        if elem.y < first_line_min_y {
                            first_line_min_y = elem.y;
                        }
                        // Update current_line_y to use min (for first LINE output)
                        let min_ey = (first_line_min_y * 2.0).round() / 2.0;
                        current_line_y = Some(min_ey);
                    }

                    // Detect line boundary within paragraph
                    // Use threshold > text_y_offset variation (different fonts on same line
                    // can have ~2pt Y difference), but < smallest line height (~8pt).
                    if let Some(ly) = current_line_y {
                        if (ey - ly).abs() > 4.0 {
                            // Emit deferred PARA with corrected min Y
                            if let Some(idx) = pending_para_emit.take() {
                                writeln!(out, "PARA\t{}\ty={:.2}", idx, first_line_min_y).unwrap();
                            }
                            writeln!(out, "  LINE\ty={:.2}\tchars={}", ly, line_chars).unwrap();
                            line_chars = 0;
                            para_line_count += 1;
                            // Start tracking min Y for the new line
                            current_line_y = Some(ey);
                            current_line_min_y = elem.y;
                        } else {
                            // Same line: track min Y across fragments
                            if elem.y < current_line_min_y {
                                current_line_min_y = elem.y;
                                let min_ey = (current_line_min_y * 2.0).round() / 2.0;
                                current_line_y = Some(min_ey);
                            }
                        }
                    } else {
                        current_line_y = Some(ey);
                        current_line_min_y = elem.y;
                    }

                    line_chars += text.chars().count();
                }

                layout::LayoutContent::TableBorder { y1, y2, x1, x2, .. } => {
                    // Horizontal border = table row boundary
                    if (y1 - y2).abs() < 0.1 {
                        let by = (*y1 * 2.0).round() / 2.0;
                        if !table_rows.contains(&by) {
                            table_rows.push(by);
                        }
                    }
                    if !in_table {
                        // Emit deferred PARA if still pending
                        if let Some(idx) = pending_para_emit.take() {
                            writeln!(out, "PARA\t{}\ty={:.2}", idx, first_line_min_y).unwrap();
                        }
                        // Flush any pending paragraph
                        if current_para.is_some() && line_chars > 0 {
                            writeln!(out, "  LINE\ty={:.2}\tchars={}", current_line_y.unwrap_or(0.0), line_chars).unwrap();
                            line_chars = 0;
                        }
                        in_table = true;
                        table_rows.clear();
                        let by = (*y1 * 2.0).round() / 2.0;
                        table_rows.push(by);
                        writeln!(out, "TABLE_START\ty={:.2}", y1).unwrap();
                        current_para = None;
                    }
                }

                _ => {
                    // Non-text, non-border: if we were in a table and now see
                    // a paragraph_index text element, the table ended.
                }
            }
        }

        // Emit deferred PARA if still pending (last paragraph on page)
        if let Some(idx) = pending_para_emit.take() {
            writeln!(out, "PARA\t{}\ty={:.2}", idx, first_line_min_y).unwrap();
        }
        // Flush last paragraph
        if line_chars > 0 {
            writeln!(out, "  LINE\ty={:.2}\tchars={}", current_line_y.unwrap_or(0.0), line_chars).unwrap();
        }

        // Output table rows from collected border Ys
        if in_table && table_rows.len() >= 2 {
            table_rows.sort_by(|a, b| a.partial_cmp(b).unwrap());
            table_rows.dedup();
            writeln!(out, "TABLE_ROWS\t{}", table_rows.len() - 1).unwrap();
            for i in 0..table_rows.len() - 1 {
                let row_y = table_rows[i];
                let row_h = table_rows[i + 1] - table_rows[i];
                writeln!(out, "  ROW\t{}\ty={:.2}\th={:.2}", i, row_y, row_h).unwrap();
            }
        }
    }
}
