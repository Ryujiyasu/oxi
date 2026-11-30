// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Reshaping a table as Word's Layout tab does: insert rows and columns
//! beside the selected cells, delete their rows, columns or the table, and
//! merge them, keeping the grid lined up through merged cells.

use oxidocs_model::edit::{self, apply_all, Pos, Story, TableChange};
use oxidocs_model::xml::Element;
use oxidocs_model::{Block, CellItem, DocxModel, Inline, Paragraph, Props, RowItem, Run, RunItem};

/// A document with a `rows` by `cols` table (cells "r0c0", "r0c1", ...)
/// and a paragraph "after" below it, on a page 9360 twips of text wide.
fn doc(rows: usize, cols: usize) -> DocxModel {
    let mut sect = Element::new("w:sectPr");
    sect.children.push(oxidocs_model::xml::Node::Element(Element::new("w:pgSz").with_attr("w:w", "12240").with_attr("w:h", "15840")));
    sect.children.push(oxidocs_model::xml::Node::Element(Element::new("w:pgMar").with_attr("w:left", "1440").with_attr("w:right", "1440")));
    let after = Block::Paragraph(Paragraph {
        content: vec![Inline::Run(Run { props: None, content: vec![RunItem::Text("after".into())] })],
        ..Default::default()
    });
    let mut m = DocxModel { body: vec![after], section: Some(Props::read("w:body", &sect).unwrap()), ..Default::default() };
    let (edits, _) = edit::table_edits(&m, &Pos::body(0, 0), rows, cols).unwrap();
    apply_all(&mut m, &edits).unwrap();
    let fill: Vec<_> = (0..rows * cols)
        .map(|k| edit::Edit::InsertText { at: Pos::body(k, 0), text: format!("r{}c{}", k / cols, k % cols) })
        .collect();
    apply_all(&mut m, &fill).unwrap();
    m
}

/// The table as text: each cell's paragraphs joined by "/", with "+n" for
/// a cell spanning n columns, "^" for one starting a vertical merge and
/// "|" for one carrying it on.
fn shape(m: &DocxModel) -> Vec<Vec<String>> {
    let Some(Block::Table(t)) = m.body.iter().find(|b| matches!(b, Block::Table(_))) else { return Vec::new() };
    t.rows
        .iter()
        .filter_map(|r| match r {
            RowItem::Row(r) => Some(r),
            _ => None,
        })
        .map(|r| {
            r.cells
                .iter()
                .filter_map(|c| match c {
                    CellItem::Cell(c) => Some(c),
                    _ => None,
                })
                .map(|c| {
                    let text: Vec<String> = c
                        .content
                        .iter()
                        .filter_map(|b| match b {
                            Block::Paragraph(p) => Some(edit::paragraph_text(p)),
                            _ => None,
                        })
                        .collect();
                    let mut s = text.join("/");
                    let tc = c.props.as_ref();
                    if let Some(n) = tc.and_then(|p| p.get("w:gridSpan")).and_then(|e| e.attr("w:val")) {
                        s += &format!("+{n}");
                    }
                    match tc.and_then(|p| p.get("w:vMerge")).map(|e| e.attr("w:val")) {
                        Some(Some("restart")) => s += "^",
                        Some(_) => s += "|",
                        None => {}
                    }
                    s
                })
                .collect()
        })
        .collect()
}

fn rows(v: &[&[&str]]) -> Vec<Vec<String>> {
    v.iter().map(|r| r.iter().map(|s| s.to_string()).collect()).collect()
}

/// Apply a change from the cell paragraph `a` to `b`; the cursor's paragraph.
fn change(m: &mut DocxModel, a: usize, b: usize, c: TableChange) -> usize {
    let (edits, cursor) = edit::table_change_edits(m, &Pos::body(a, 0), &Pos::body(b, 0), c).unwrap();
    apply_all(m, &edits).unwrap();
    cursor.para
}

fn widths(m: &DocxModel) -> Vec<i64> {
    let Some(Block::Table(t)) = m.body.iter().find(|b| matches!(b, Block::Table(_))) else { return Vec::new() };
    t.grid.as_ref().unwrap().elements().map(|g| g.attr("w:w").unwrap().parse().unwrap()).collect()
}

/// Every cell given in twips is as wide as the grid columns it spans.
fn cells_match_grid(m: &DocxModel) {
    let w = widths(m);
    let Some(Block::Table(t)) = m.body.iter().find(|b| matches!(b, Block::Table(_))) else { return };
    for r in &t.rows {
        let RowItem::Row(r) = r else { continue };
        let mut col = 0;
        for c in &r.cells {
            let CellItem::Cell(c) = c else { continue };
            let p = c.props.as_ref().unwrap();
            let span: usize = p.get("w:gridSpan").and_then(|e| e.attr("w:val")).map_or(1, |v| v.parse().unwrap());
            let tcw: i64 = p.get("w:tcW").unwrap().attr("w:w").unwrap().parse().unwrap();
            assert_eq!(tcw, w[col..col + span].iter().sum::<i64>(), "cell at column {col}");
            col += span;
        }
        assert_eq!(col, w.len());
    }
}

fn round_trips(m: &DocxModel) {
    let back = DocxModel::read(&m.write(None).unwrap()).unwrap();
    assert_eq!(shape(&back), shape(m));
}

#[test]
fn insert_rows_above_and_below_the_selected_ones() {
    let mut m = doc(2, 3);
    // Below row 0, from its middle cell: the cursor goes to the new row, same column.
    let at = change(&mut m, 1, 1, TableChange::InsertRowsBelow);
    assert_eq!(shape(&m), rows(&[&["r0c0", "r0c1", "r0c2"], &["", "", ""], &["r1c0", "r1c1", "r1c2"]]));
    assert_eq!(at, 4);
    // Two rows selected, two rows above them.
    let mut m = doc(2, 2);
    change(&mut m, 0, 2, TableChange::InsertRowsAbove);
    assert_eq!(shape(&m), rows(&[&["", ""], &["", ""], &["r0c0", "r0c1"], &["r1c0", "r1c1"]]));
    cells_match_grid(&m);
    round_trips(&m);
}

#[test]
fn insert_columns_keep_the_table_within_the_text_width() {
    let mut m = doc(2, 3);
    assert_eq!(widths(&m), [3116, 3116, 3118]);
    let at = change(&mut m, 1, 1, TableChange::InsertColumnsRight);
    assert_eq!(shape(&m), rows(&[&["r0c0", "r0c1", "", "r0c2"], &["r1c0", "r1c1", "", "r1c2"]]));
    // The cursor is in the new column's first cell.
    assert_eq!(at, 2);
    // The table was as wide as the text; the columns narrow in proportion.
    assert_eq!(widths(&m).iter().sum::<i64>(), 9350);
    cells_match_grid(&m);
    // A narrow table grows by the new column instead.
    let mut m = doc(1, 2);
    let (edits, _) = edit::table_change_edits(&m, &Pos::body(0, 0), &Pos::body(0, 0), TableChange::DeleteColumns).unwrap();
    apply_all(&mut m, &edits).unwrap();
    let w = widths(&m)[0];
    change(&mut m, 0, 0, TableChange::InsertColumnsLeft);
    assert_eq!(shape(&m), rows(&[&["", "r0c1"]]));
    assert_eq!(widths(&m), [w, w]);
    cells_match_grid(&m);
    round_trips(&m);
}

#[test]
fn delete_rows_columns_and_the_table() {
    let mut m = doc(3, 3);
    let at = change(&mut m, 4, 4, TableChange::DeleteColumns);
    assert_eq!(shape(&m), rows(&[&["r0c0", "r0c2"], &["r1c0", "r1c2"], &["r2c0", "r2c2"]]));
    assert_eq!(widths(&m).len(), 2);
    assert_eq!(at, 3, "the cursor goes to the column that took its place");
    cells_match_grid(&m);
    let at = change(&mut m, 0, 2, TableChange::DeleteRows);
    assert_eq!(shape(&m), rows(&[&["r2c0", "r2c2"]]));
    assert_eq!(at, 0);
    // The last row goes, and the table with it; the cursor is where it was.
    let at = change(&mut m, 1, 1, TableChange::DeleteRows);
    assert!(shape(&m).is_empty());
    assert_eq!(at, 0);
    assert_eq!(edit::paragraph_texts(&m, &Story::Body).unwrap(), ["after"]);
    let mut m = doc(2, 2);
    change(&mut m, 3, 3, TableChange::DeleteTable);
    assert_eq!(edit::paragraph_texts(&m, &Story::Body).unwrap(), ["after"]);
}

#[test]
fn merge_cells_across_and_down() {
    let mut m = doc(2, 3);
    let at = change(&mut m, 0, 1, TableChange::MergeCells);
    assert_eq!(shape(&m), rows(&[&["r0c0/r0c1+2", "r0c2"], &["r1c0", "r1c1", "r1c2"]]));
    assert_eq!(at, 0);
    cells_match_grid(&m);
    // Down column 2: the first cell starts the merge and takes the text.
    change(&mut m, 2, 5, TableChange::MergeCells);
    assert_eq!(shape(&m), rows(&[&["r0c0/r0c1+2", "r0c2/r1c2^"], &["r1c0", "r1c1", "|"]]));
    round_trips(&m);
    // A selection taking part of a merged cell takes all of it: from the
    // wide cell down to r1c0 covers columns 0 and 1 of both rows. The
    // paragraphs number 0-1 (wide cell), 2-3 (merged), 4, 5, 6 (row 1).
    change(&mut m, 0, 4, TableChange::MergeCells);
    assert_eq!(shape(&m), rows(&[&["r0c0/r0c1/r1c0/r1c1+2^", "r0c2/r1c2^"], &["+2|", "|"]]));
    cells_match_grid(&m);
    round_trips(&m);
}

#[test]
fn merged_cells_stay_lined_up_when_rows_and_columns_change() {
    // Column 2 merged down rows 0 and 1.
    let mut m = doc(3, 3);
    change(&mut m, 2, 5, TableChange::MergeCells);
    // A row inserted inside the merge carries it on; one below its end does not.
    change(&mut m, 0, 0, TableChange::InsertRowsBelow);
    assert_eq!(shape(&m)[1], ["", "", "|"]);
    let mut n = m.clone();
    // Rows now: 0 (paras 0-3, the merged cell holding two), new (4-6),
    // 1 (7-9), 2 (10-12).
    change(&mut n, 7, 7, TableChange::InsertRowsBelow);
    assert_eq!(shape(&n)[3], ["", "", ""]);
    // Deleting the merge's first row makes the next one start it.
    change(&mut m, 0, 0, TableChange::DeleteRows);
    assert_eq!(shape(&m)[0], ["", "", "^"]);
    // A column inserted inside a wide cell widens it.
    let mut m = doc(2, 3);
    change(&mut m, 0, 1, TableChange::MergeCells);
    // Row 1's first cell is paragraph 3 (the wide cell holds 0 and 1, r0c2 2).
    change(&mut m, 3, 3, TableChange::InsertColumnsRight);
    assert_eq!(shape(&m), rows(&[&["r0c0/r0c1+3", "r0c2"], &["r1c0", "", "r1c1", "r1c2"]]));
    cells_match_grid(&m);
    round_trips(&m);
}

#[test]
fn table_changes_refuse_what_is_not_a_table_or_a_rectangle() {
    let m = doc(2, 2);
    // "after" is paragraph 4.
    assert!(edit::table_change_edits(&m, &Pos::body(4, 0), &Pos::body(4, 0), TableChange::DeleteRows).is_err());
    // One cell does not merge.
    assert!(edit::table_change_edits(&m, &Pos::body(0, 0), &Pos::body(0, 0), TableChange::MergeCells).is_err());
    // It goes through JSON as the editor sends it.
    let json = r#"[{"op":"edit_table","from":{"para":0,"offset":0},"to":{"para":1,"offset":0},"change":"merge_cells"}]"#;
    let mut m = m;
    apply_all(&mut m, &edit::from_json(json).unwrap()).unwrap();
    assert_eq!(shape(&m)[0], ["r0c0/r0c1+2"]);
}
