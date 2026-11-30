// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Shared formulas: Excel writes a formula filled down a column once, on the
//! top cell, and every cell below it says only "the formula of group 0,
//! moved here" (`<f t="shared" si="0"/>`). Those cells were read as having no
//! formula, so a recalculation left them stale and a save wrote them out as
//! a bare "=".

use oxicells_core::{parse_xlsx, XlsxEditor};

const FIXTURE: &[u8] = include_bytes!("fixtures/frozen.xlsx");

/// A1:A3 hold 1, 2, 3; B1 holds `A1*10` shared down to B3; C1 holds `SUM(B1:B3)`.
const SHEET_DATA: &str = concat!(
    r#"<sheetData>"#,
    r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*10</f><v>10</v></c><c r="C1"><f>SUM(B1:B3)</f><v>60</v></c></row>"#,
    r#"<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>20</v></c></row>"#,
    r#"<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>30</v></c></row>"#,
    r#"</sheetData>"#,
);

fn with_sheet_data(source: &[u8], data: &str) -> Vec<u8> {
    let mut out = Vec::new();
    {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(source)).expect("a zip");
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut out));
        for at in 0..archive.len() {
            let mut part = archive.by_index(at).expect("a part");
            let name = part.name().to_string();
            let mut bytes = Vec::new();
            std::io::copy(&mut part, &mut bytes).expect("reads");
            if name == "xl/worksheets/sheet1.xml" {
                let xml = String::from_utf8_lossy(&bytes).into_owned();
                let (start, end) = (xml.find("<sheetData>").unwrap(), xml.find("</sheetData>").unwrap() + "</sheetData>".len());
                bytes = format!("{}{data}{}", &xml[..start], &xml[end..]).into_bytes();
            }
            writer.start_file(name, zip::write::SimpleFileOptions::default()).expect("starts");
            use std::io::Write;
            writer.write_all(&bytes).expect("writes");
        }
        writer.finish().expect("finishes");
    }
    out
}

fn formula(book: &oxicells_core::ir::Workbook, row: u32, col: u32) -> Option<String> {
    let row = book.sheets[0].rows.iter().find(|r| r.index == row)?;
    row.cells.iter().find(|c| c.col == col)?.formula.clone()
}

fn number(book: &oxicells_core::ir::Workbook, row: u32, col: u32) -> Option<f64> {
    let row = book.sheets[0].rows.iter().find(|r| r.index == row)?;
    match row.cells.iter().find(|c| c.col == col)?.value {
        oxicells_core::ir::CellValue::Number(n) => Some(n),
        _ => None,
    }
}

#[test]
fn every_cell_of_a_shared_formula_reads_as_its_own_formula() {
    let book = parse_xlsx(&with_sheet_data(FIXTURE, SHEET_DATA)).expect("parses");
    assert_eq!(formula(&book, 1, 1).as_deref(), Some("A1*10"));
    assert_eq!(formula(&book, 2, 1).as_deref(), Some("A2*10"));
    assert_eq!(formula(&book, 3, 1).as_deref(), Some("A3*10"));
}

#[test]
fn a_shared_formula_recalculates_and_saves_whole() {
    let source = with_sheet_data(FIXTURE, SHEET_DATA);
    let mut editor = XlsxEditor::new(&source).expect("opens");
    let mut book = editor.workbook().clone();
    // A3 changes from 3 to 5: B3 follows it and so does the total.
    let a3 = book.sheets[0].rows.iter_mut().find(|r| r.index == 3).unwrap().cells.iter_mut().find(|c| c.col == 0).unwrap();
    a3.value = oxicells_core::ir::CellValue::Number(5.0);
    oxicells_core::formula::evaluate_workbook_formulas(&mut book);
    assert_eq!(number(&book, 3, 1), Some(50.0));
    assert_eq!(number(&book, 1, 2), Some(80.0));
    editor.apply_workbook(&book).expect("applies");
    let saved = editor.save().expect("saves");
    let reread = parse_xlsx(&saved).expect("reparses");
    for (row, text) in [(1, "A1*10"), (2, "A2*10"), (3, "A3*10")] {
        assert_eq!(formula(&reread, row, 1).as_deref(), Some(text), "B{row}");
    }
    assert_eq!(number(&reread, 3, 1), Some(50.0));
    assert_eq!(number(&reread, 1, 2), Some(80.0));
}

#[test]
fn the_rest_of_the_group_survives_its_first_cell_being_written_again() {
    let source = with_sheet_data(FIXTURE, SHEET_DATA);
    let mut editor = XlsxEditor::new(&source).expect("opens");
    let mut book = editor.workbook().clone();
    // A1 changes, so B1 -- the cell the shared formula is written on -- is
    // written again, while B2 still points at it.
    let a1 = book.sheets[0].rows.iter_mut().find(|r| r.index == 1).unwrap().cells.iter_mut().find(|c| c.col == 0).unwrap();
    a1.value = oxicells_core::ir::CellValue::Number(4.0);
    oxicells_core::formula::evaluate_workbook_formulas(&mut book);
    editor.apply_workbook(&book).expect("applies");
    let reread = parse_xlsx(&editor.save().expect("saves")).expect("reparses");
    for (row, text) in [(1, "A1*10"), (2, "A2*10"), (3, "A3*10")] {
        assert_eq!(formula(&reread, row, 1).as_deref(), Some(text), "B{row}");
    }
    assert_eq!(number(&reread, 1, 1), Some(40.0));
    assert_eq!(number(&reread, 1, 2), Some(90.0));
}

#[test]
fn absolute_references_and_ranges_stay_put_and_relative_ones_move() {
    let data = concat!(
        r#"<sheetData>"#,
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:C2" si="3">$A$1+A$1+$A1+SUM(A1:A2)+Sheet1!A1</f></c></row>"#,
        r#"<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="3"/></c><c r="C2"><f t="shared" si="3"/></c></row>"#,
        r#"</sheetData>"#,
    );
    let book = parse_xlsx(&with_sheet_data(FIXTURE, data)).expect("parses");
    assert_eq!(formula(&book, 2, 1).as_deref(), Some("$A$1+A$1+$A2+SUM(A2:A3)+Sheet1!A2"));
    assert_eq!(formula(&book, 2, 2).as_deref(), Some("$A$1+B$1+$A2+SUM(B2:B3)+Sheet1!B2"));
}
