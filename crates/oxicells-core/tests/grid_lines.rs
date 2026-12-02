// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Reading whether a sheet shows its grid.
//!
//! A form that rules its own lines turns Excel's grid off with
//! `<sheetView showGridLines="0">`, and a viewer that draws the grid anyway
//! strikes through every label that runs on over its neighbours. The fixture
//! holds one sheet with the grid off and one left as Excel opens it:
//!
//! ```text
//! <sheetView showGridLines="0" workbookViewId="0">
//! <sheetView workbookViewId="0">
//! ```

use oxicells_core::parse_xlsx;

const FIXTURE: &[u8] = include_bytes!("fixtures/grid_lines.xlsx");

#[test]
fn a_sheet_that_turns_the_grid_off_says_so() {
    let workbook = parse_xlsx(FIXTURE).expect("the fixture parses");
    let hidden: Vec<bool> = workbook.sheets.iter().map(|sheet| sheet.hide_grid_lines).collect();
    assert_eq!(hidden, vec![true, false]);
}

#[test]
fn the_setting_reaches_the_page_only_when_it_is_off() {
    let workbook = parse_xlsx(FIXTURE).expect("the fixture parses");
    let json = serde_json::to_value(&workbook.sheets).expect("serializes");
    assert_eq!(json[0]["hide_grid_lines"], serde_json::Value::Bool(true));
    assert!(json[1].get("hide_grid_lines").is_none(), "{:.200}", json[1]);
}

#[test]
fn the_setting_survives_being_written_back() {
    let mut editor = oxicells_core::XlsxEditor::new(FIXTURE).expect("opens");
    editor.set_cell_value(
        0,
        2,
        0,
        oxicells_core::editor::CellEditValue::String("changed".to_string()),
    );
    let written = editor.save().expect("saves");
    let after = parse_xlsx(&written).expect("the written file parses");
    assert!(after.sheets[0].hide_grid_lines);
    assert!(!after.sheets[1].hide_grid_lines);
}
