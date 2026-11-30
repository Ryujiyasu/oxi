// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Changing a table's shape: Word's Insert Rows Above and Below, Insert
//! Columns Left and Right, Delete Rows, Columns and Table, and Merge Cells.
//!
//! A table is a grid. Each row holds cells after the grid columns it skips
//! (w:gridBefore); each cell spans one or more grid columns (w:gridSpan);
//! a cell whose w:vMerge has no value (or "continue") carries on the cell
//! above it. Every change works on that grid, so rows with merged cells
//! still line up afterwards.

use serde::{Deserialize, Serialize};

use super::{collect, err, lacks_final_paragraph, nav, story_blocks, story_list_mut, text_width, val, Edit, EditError, Pos, Story};
use crate::content::{Block, Cell, CellItem, Paragraph, Row, RowItem, Table};
use crate::package::DocxModel;
use crate::props::Props;
use crate::xml::{Element, Node};

/// A change to the shape of the table that holds a selection. Rows and
/// columns are those the selection's cells cover; Insert makes as many as
/// are selected, as Word does.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum TableChange {
    InsertRowsAbove,
    InsertRowsBelow,
    InsertColumnsLeft,
    InsertColumnsRight,
    DeleteRows,
    DeleteColumns,
    DeleteTable,
    MergeCells,
}

/// The innermost table holding a paragraph: the path to it (indexes
/// through blocks, rows and cells, as `nav` takes them, the last into the
/// list holding the table), the number of its first paragraph in the
/// story, and the row (index into `rows`) and cell (index into the row's
/// `cells`) holding the paragraph.
struct Found {
    path: Vec<usize>,
    first: usize,
    row: usize,
    cell: usize,
}

enum Hit {
    Missing,
    /// The paragraph is not in a table (at this level).
    Plain,
    Table(Found),
}

fn paras_in(blocks: &[Block]) -> usize {
    let mut v = Vec::new();
    collect(blocks, &mut v);
    v.len()
}

/// A cell's paragraphs as positions number them, the one Word implies at
/// the end of a cell that does not end in a paragraph included.
fn cell_len(c: &Cell) -> usize {
    paras_in(&c.content) + lacks_final_paragraph(&c.content) as usize
}

fn find(blocks: &[Block], n: usize, seen: &mut usize, path: &mut Vec<usize>) -> Result<Hit, EditError> {
    for (i, b) in blocks.iter().enumerate() {
        path.push(i);
        let hit = match b {
            Block::Paragraph(_) => {
                if *seen == n {
                    Hit::Plain
                } else {
                    *seen += 1;
                    Hit::Missing
                }
            }
            Block::Table(t) => {
                let total = paras_in(std::slice::from_ref(b));
                if n >= *seen + total {
                    *seen += total;
                    Hit::Missing
                } else {
                    in_table(t, n, seen, path)?
                }
            }
            Block::Sdt(s) => find(&s.content, n, seen, path)?,
            Block::CustomXml(w) => find(&w.content, n, seen, path)?,
            Block::Revision(r) => find(&r.content, n, seen, path)?,
            Block::Marker(_) | Block::AltChunk(_) => Hit::Missing,
        };
        if !matches!(hit, Hit::Missing) {
            return Ok(hit);
        }
        path.pop();
    }
    Ok(Hit::Missing)
}

fn in_table(t: &Table, n: usize, seen: &mut usize, path: &mut Vec<usize>) -> Result<Hit, EditError> {
    let first = *seen;
    let here = path.clone();
    for (ri, r) in t.rows.iter().enumerate() {
        let row = match r {
            RowItem::Row(row) => row,
            RowItem::Marker(_) => continue,
            _ => return err("a table with rows inside a content control, custom XML or a tracked change is not reshaped yet"),
        };
        for (ci, c) in row.cells.iter().enumerate() {
            let cell = match c {
                CellItem::Cell(c) => c,
                CellItem::Marker(_) => continue,
                _ => return err("a table with cells inside a content control, custom XML or a tracked change is not reshaped yet"),
            };
            let k = cell_len(cell);
            if n < *seen + k {
                path.extend([ri, ci]);
                let mut s = *seen;
                if let Hit::Table(f) = find(&cell.content, n, &mut s, path)? {
                    return Ok(Hit::Table(f));
                }
                return Ok(Hit::Table(Found { path: here, first, row: ri, cell: ci }));
            }
            *seen += k;
        }
    }
    Ok(Hit::Missing)
}

fn locate_table(model: &DocxModel, at: &Pos) -> Result<Found, EditError> {
    match find(story_blocks(model, &at.story)?, at.para, &mut 0, &mut Vec::new())? {
        Hit::Table(f) => Ok(f),
        _ => err(format!("paragraph {} is not in a table", at.para)),
    }
}

fn table_ref<'a>(blocks: &'a [Block], path: &[usize]) -> &'a Table {
    match &blocks[path[0]] {
        Block::Table(t) if path.len() == 1 => t,
        Block::Table(t) => match &t.rows[path[1]] {
            RowItem::Row(r) => match &r.cells[path[2]] {
                CellItem::Cell(c) => table_ref(&c.content, &path[3..]),
                _ => unreachable!("path through a cell that is not one"),
            },
            _ => unreachable!("path through a row that is not one"),
        },
        Block::Sdt(s) => table_ref(&s.content, &path[1..]),
        Block::CustomXml(w) => table_ref(&w.content, &path[1..]),
        Block::Revision(r) => table_ref(&r.content, &path[1..]),
        _ => unreachable!("path through a block without blocks"),
    }
}

// ---------------------------------------------------------------------------
// The grid
// ---------------------------------------------------------------------------

#[derive(Debug, Clone, Copy)]
struct Slot {
    /// Index into the row's `cells`.
    item: usize,
    col: usize,
    span: usize,
    /// Carries on the cell above (w:vMerge continue).
    cont: bool,
    /// In a vertical merge at all (restart or continue).
    merged: bool,
}

impl Slot {
    fn end(&self) -> usize {
        self.col + self.span
    }
    fn overlaps(&self, c0: usize, c1: usize) -> bool {
        self.col <= c1 && self.end() > c0
    }
}

struct GridRow {
    /// Index into the table's `rows`.
    item: usize,
    slots: Vec<Slot>,
}

fn num(p: Option<&Props>, name: &str) -> Option<usize> {
    p?.get(name)?.attr("w:val")?.parse().ok()
}

fn grid(t: &Table) -> Vec<GridRow> {
    let mut out = Vec::new();
    for (i, r) in t.rows.iter().enumerate() {
        let RowItem::Row(row) = r else { continue };
        let mut col = num(row.props.as_ref(), "w:gridBefore").unwrap_or(0);
        let mut slots = Vec::new();
        for (k, c) in row.cells.iter().enumerate() {
            let CellItem::Cell(c) = c else { continue };
            let span = num(c.props.as_ref(), "w:gridSpan").unwrap_or(1).max(1);
            let vm = c.props.as_ref().and_then(|p| p.get("w:vMerge"));
            let cont = vm.is_some_and(|v| v.attr("w:val").is_none_or(|v| v == "continue"));
            slots.push(Slot { item: k, col, span, cont, merged: vm.is_some() });
            col += span;
        }
        out.push(GridRow { item: i, slots });
    }
    out
}

fn row_mut(t: &mut Table, item: usize) -> &mut Row {
    match &mut t.rows[item] {
        RowItem::Row(r) => r,
        _ => unreachable!("grid row that is not a row"),
    }
}

fn cell_mut(row: &mut Row, item: usize) -> &mut Cell {
    match &mut row.cells[item] {
        CellItem::Cell(c) => c,
        _ => unreachable!("grid cell that is not a cell"),
    }
}

fn tc(c: &mut Cell) -> &mut Props {
    c.props.get_or_insert_with(|| Props::new("w:tcPr"))
}

fn set_span(c: &mut Cell, span: usize) {
    if span > 1 {
        let _ = tc(c).set(val("w:gridSpan", &span.to_string()));
    } else if let Some(p) = c.props.as_mut() {
        p.remove("w:gridSpan");
    }
}

/// `Some(true)` starts a vertical merge, `Some(false)` carries one on,
/// `None` takes the cell out of any.
fn set_vmerge(c: &mut Cell, m: Option<bool>) {
    match m {
        Some(true) => {
            let _ = tc(c).set(val("w:vMerge", "restart"));
        }
        Some(false) => {
            let _ = tc(c).set(Element::new("w:vMerge"));
        }
        None => {
            if let Some(p) = c.props.as_mut() {
                p.remove("w:vMerge");
            }
        }
    }
}

fn set_row_count(row: &mut Row, name: &str, n: usize) {
    if n > 0 {
        let _ = row.props.get_or_insert_with(|| Props::new("w:trPr")).set(val(name, &n.to_string()));
    } else if let Some(p) = row.props.as_mut() {
        p.remove(name);
    }
}

fn first_para(blocks: &[Block]) -> Option<&Paragraph> {
    blocks.iter().find_map(|b| match b {
        Block::Paragraph(p) => Some(p),
        Block::Sdt(s) => first_para(&s.content),
        Block::CustomXml(w) => first_para(&w.content),
        Block::Revision(r) => first_para(&r.content),
        _ => None,
    })
}

/// One empty paragraph formatted as the first of `blocks`.
fn blank_content(blocks: &[Block]) -> Vec<Block> {
    let para = first_para(blocks).map(|p| Paragraph { props: p.props.clone(), ..Default::default() }).unwrap_or_default();
    vec![Block::Paragraph(para)]
}

/// Whether a cell holds nothing but empty paragraphs.
fn is_blank(blocks: &[Block]) -> bool {
    blocks.iter().all(|b| matches!(b, Block::Paragraph(p) if p.content.is_empty()))
}

/// A cell formatted like `c` with nothing in it and in no vertical merge;
/// with `keep_span` it spans as many columns.
fn blank_like(c: &Cell, keep_span: bool) -> Cell {
    let mut props = c.props.clone();
    if let Some(p) = props.as_mut() {
        p.remove("w:vMerge");
        p.remove("w:hMerge");
        if !keep_span {
            p.remove("w:gridSpan");
        }
    }
    Cell { props, content: blank_content(&c.content), attrs: Vec::new() }
}

fn widths(t: &Table) -> Vec<i64> {
    t.grid
        .as_ref()
        .map(|g| g.elements().filter(|e| e.name == "w:gridCol").map(|e| e.attr("w:w").and_then(|v| v.parse().ok()).unwrap_or(0)).collect())
        .unwrap_or_default()
}

fn tcw_dxa(c: &Cell) -> Option<i64> {
    let w = c.props.as_ref()?.get("w:tcW")?;
    if w.attr("w:type").is_some_and(|t| t != "dxa") {
        return None;
    }
    w.attr("w:w")?.parse().ok()
}

fn set_tcw(c: &mut Cell, w: i64) {
    if let Some(e) = c.props.as_mut().and_then(|p| p.get_mut("w:tcW")) {
        if e.attr("w:type").is_none_or(|t| t == "dxa") {
            e.set_attr("w:w", w.to_string());
        }
    }
}

/// Write the grid's column widths and make every cell given in twips as
/// wide as the columns it spans (and a table given in twips as wide as
/// them all).
fn set_widths(t: &mut Table, w: &[i64]) {
    if let Some(g) = t.grid.as_mut() {
        let rest: Vec<Node> = std::mem::take(&mut g.children)
            .into_iter()
            .filter(|n| !matches!(n, Node::Element(e) if e.name == "w:gridCol"))
            .collect();
        g.children = w.iter().map(|x| Node::Element(Element::new("w:gridCol").with_attr("w:w", x.to_string()))).collect();
        g.children.extend(rest);
    } else {
        return;
    }
    for gr in grid(t) {
        let row = row_mut(t, gr.item);
        for s in gr.slots {
            if s.end() <= w.len() {
                set_tcw(cell_mut(row, s.item), w[s.col..s.end()].iter().sum());
            }
        }
    }
    if let Some(e) = t.props.get_mut("w:tblW") {
        if e.attr("w:type") == Some("dxa") {
            e.set_attr("w:w", w.iter().sum::<i64>().to_string());
        }
    }
}

/// Scale widths to add up to `total`; the last column takes what rounding
/// leaves over.
fn scale(w: &[i64], total: i64) -> Vec<i64> {
    let sum: i64 = w.iter().sum();
    if sum <= 0 || w.is_empty() {
        return w.to_vec();
    }
    let mut out: Vec<i64> = w.iter().map(|x| x * total / sum).collect();
    let used: i64 = out[..out.len() - 1].iter().sum();
    *out.last_mut().unwrap() = total - used;
    out
}

// ---------------------------------------------------------------------------
// Changes
// ---------------------------------------------------------------------------

#[derive(Debug, Clone, Copy)]
struct Rect {
    r0: usize,
    r1: usize,
    c0: usize,
    c1: usize,
}

fn insert_rows(t: &mut Table, g: &[GridRow], rect: Rect, below: bool) -> (usize, usize) {
    let n = rect.r1 - rect.r0 + 1;
    let src_at = if below { rect.r1 } else { rect.r0 };
    let src = &g[src_at];
    // The row after the new ones: a new row carries on a vertical merge it
    // lands inside, and is a header row only among header rows.
    let next = if below { g.get(rect.r1 + 1) } else { Some(src) };
    let RowItem::Row(row) = &t.rows[src.item] else { unreachable!() };
    let header = |r: &Row| r.props.as_ref().is_some_and(|p| p.get("w:tblHeader").is_some());
    let next_header = next.is_some_and(|gr| matches!(&t.rows[gr.item], RowItem::Row(r) if header(r)));
    let mut fresh = Row {
        props_ex: row.props_ex.clone(),
        props: row.props.clone(),
        cells: Vec::new(),
        attrs: Vec::new(),
        props_after_cells: row.props_after_cells,
    };
    if !next_header {
        if let Some(p) = fresh.props.as_mut() {
            p.remove("w:tblHeader");
        }
    }
    for s in &src.slots {
        let CellItem::Cell(c) = &row.cells[s.item] else { continue };
        let mut cell = blank_like(c, true);
        let inside = if below {
            s.merged && next.is_some_and(|gr| gr.slots.iter().any(|x| x.col == s.col && x.cont))
        } else {
            s.cont
        };
        if inside {
            set_vmerge(&mut cell, Some(false));
        }
        fresh.cells.push(CellItem::Cell(cell));
    }
    let at = if below { src.item + 1 } else { src.item };
    for _ in 0..n {
        t.rows.insert(at, RowItem::Row(fresh.clone()));
    }
    (if below { rect.r1 + 1 } else { rect.r0 }, rect.c0)
}

fn delete_rows(t: &mut Table, g: &[GridRow], rect: Rect) -> Option<(usize, usize)> {
    for r in (rect.r0..=rect.r1).rev() {
        t.rows.remove(g[r].item);
    }
    let g = grid(t);
    if g.is_empty() {
        return None;
    }
    // A cell that carried on a merge whose start went with the rows starts
    // it now.
    if let Some(gr) = g.get(rect.r0) {
        let above = rect.r0.checked_sub(1).map(|r| &g[r]);
        let starts: Vec<usize> = gr
            .slots
            .iter()
            .filter(|s| s.cont && !above.is_some_and(|a| a.slots.iter().any(|x| x.col == s.col && x.merged)))
            .map(|s| s.item)
            .collect();
        let row = row_mut(t, gr.item);
        for k in starts {
            set_vmerge(cell_mut(row, k), Some(true));
        }
    }
    Some((rect.r0.min(g.len() - 1), rect.c0))
}

fn insert_columns(t: &mut Table, g: &[GridRow], rect: Rect, right: bool, limit: Option<i64>) -> (usize, usize) {
    let n = rect.c1 - rect.c0 + 1;
    let at = if right { rect.c1 + 1 } else { rect.c0 };
    let old = widths(t);
    for gr in g {
        let before = gr.slots.first().map_or(0, |s| s.col);
        let end = gr.slots.last().map_or(before, |s| s.end());
        let row = row_mut(t, gr.item);
        if at < before {
            set_row_count(row, "w:gridBefore", before + n);
            continue;
        }
        if let Some(s) = gr.slots.iter().find(|s| s.col < at && at < s.end()) {
            set_span(cell_mut(row, s.item), s.span + n);
            continue;
        }
        if at > end {
            let after = num(row.props.as_ref(), "w:gridAfter").unwrap_or(0);
            set_row_count(row, "w:gridAfter", after + n);
            continue;
        }
        // The cell beside the new ones gives them their formatting.
        let model = if right {
            gr.slots.iter().rev().find(|s| s.end() <= at).or(gr.slots.first())
        } else {
            gr.slots.iter().find(|s| s.col >= at).or(gr.slots.last())
        };
        let Some(model) = model.copied() else { continue };
        let template = match &row.cells[model.item] {
            CellItem::Cell(c) => blank_like(c, false),
            _ => unreachable!(),
        };
        let index = gr.slots.iter().find(|s| s.col >= at).map_or_else(|| gr.slots.last().map_or(0, |s| s.item + 1), |s| s.item);
        for k in 0..n {
            let mut cell = template.clone();
            if let Some(w) = old.get(rect.c0 + k) {
                set_tcw(&mut cell, *w);
            }
            row.cells.insert(index, CellItem::Cell(cell));
        }
    }
    if !old.is_empty() && rect.c1 < old.len() {
        let mut w = old.clone();
        for k in (0..n).rev() {
            w.insert(at, old[rect.c0 + k]);
        }
        // The table grows by the new columns, up to the width it may take
        // (the text width less 10 twips, as Insert Table leaves it, or what it
        // had if that was wider); past that the
        // columns narrow in proportion.
        let was: i64 = old.iter().sum();
        let now: i64 = w.iter().sum();
        let room = limit.map_or(was, |l| (l - 10).max(was));
        if now > room {
            w = scale(&w, room);
        }
        set_widths(t, &w);
    }
    (rect.r0, at)
}

fn delete_columns(t: &mut Table, g: &[GridRow], rect: Rect) -> Option<(usize, usize)> {
    let (c0, c1) = (rect.c0, rect.c1);
    let gone = |a: usize, b: usize| b.min(c1 + 1).saturating_sub(a.max(c0));
    let mut empty_rows = Vec::new();
    for gr in g {
        let before = gr.slots.first().map_or(0, |s| s.col);
        let end = gr.slots.last().map_or(before, |s| s.end());
        let row = row_mut(t, gr.item);
        let mut drop = Vec::new();
        for s in &gr.slots {
            let k = gone(s.col, s.end());
            if k == s.span {
                drop.push(s.item);
            } else if k > 0 {
                set_span(cell_mut(row, s.item), s.span - k);
            }
        }
        let b = gone(0, before);
        if b > 0 {
            set_row_count(row, "w:gridBefore", before - b);
        }
        let after = num(row.props.as_ref(), "w:gridAfter").unwrap_or(0);
        let a = gone(end, end + after);
        if a > 0 {
            set_row_count(row, "w:gridAfter", after - a);
        }
        for k in drop.iter().rev() {
            row.cells.remove(*k);
        }
        if !row.cells.iter().any(|c| matches!(c, CellItem::Cell(_))) {
            empty_rows.push(gr.item);
        }
    }
    for i in empty_rows.iter().rev() {
        t.rows.remove(*i);
    }
    let mut w = widths(t);
    if !w.is_empty() {
        let hi = (c1 + 1).min(w.len());
        if c0 < hi {
            w.drain(c0..hi);
        }
        if w.is_empty() {
            return None;
        }
        set_widths(t, &w);
    }
    let g = grid(t);
    if g.is_empty() {
        return None;
    }
    let cols = g.iter().filter_map(|gr| gr.slots.last().map(|s| s.end())).max().unwrap_or(1);
    Some((rect.r0.min(g.len() - 1), c0.min(cols.saturating_sub(1))))
}

/// Grow a selection to whole cells: a cell it takes part of comes in
/// whole, across and down.
fn whole_cells(g: &[GridRow], mut rect: Rect) -> Rect {
    loop {
        let before = (rect.r0, rect.r1, rect.c0, rect.c1);
        for gr in &g[rect.r0..=rect.r1] {
            let (c0, c1) = (rect.c0, rect.c1);
            for s in gr.slots.iter().filter(|s| s.overlaps(c0, c1)) {
                rect.c0 = rect.c0.min(s.col);
                rect.c1 = rect.c1.max(s.end() - 1);
            }
        }
        while rect.r0 > 0 && g[rect.r0].slots.iter().any(|s| s.cont && s.overlaps(rect.c0, rect.c1)) {
            rect.r0 -= 1;
        }
        while g.get(rect.r1 + 1).is_some_and(|gr| gr.slots.iter().any(|s| s.cont && s.overlaps(rect.c0, rect.c1))) {
            rect.r1 += 1;
        }
        if before == (rect.r0, rect.r1, rect.c0, rect.c1) {
            return rect;
        }
    }
}

fn merge_cells(t: &mut Table, g: &[GridRow], rect: Rect) -> Result<(usize, usize), EditError> {
    let rect = whole_cells(g, rect);
    let span = rect.c1 - rect.c0 + 1;
    let rows = &g[rect.r0..=rect.r1];
    for gr in rows {
        let covered: usize = gr.slots.iter().filter(|s| s.overlaps(rect.c0, rect.c1)).map(|s| s.span).sum();
        if covered != span {
            return err("the selected cells do not make a rectangle");
        }
    }
    if rows.len() == 1 && rows[0].slots.iter().filter(|s| s.overlaps(rect.c0, rect.c1)).count() == 1 {
        return err("select two or more cells to merge");
    }
    // What the cells hold goes into the merged one, in reading order;
    // cells with nothing in them add nothing.
    let mut gathered = Vec::new();
    for gr in rows {
        let RowItem::Row(row) = &t.rows[gr.item] else { unreachable!() };
        for s in gr.slots.iter().filter(|s| s.overlaps(rect.c0, rect.c1)) {
            let CellItem::Cell(c) = &row.cells[s.item] else { unreachable!() };
            if !is_blank(&c.content) {
                gathered.extend(c.content.iter().cloned());
            }
        }
    }
    let old = widths(t);
    for (k, gr) in rows.iter().enumerate() {
        let inside: Vec<Slot> = gr.slots.iter().filter(|s| s.overlaps(rect.c0, rect.c1)).copied().collect();
        let row = row_mut(t, gr.item);
        let width: Option<i64> = inside.iter().map(|s| match &row.cells[s.item] {
            CellItem::Cell(c) => tcw_dxa(c),
            _ => None,
        }).sum();
        let keep = inside[0].item;
        let cell = cell_mut(row, keep);
        set_span(cell, span);
        set_vmerge(cell, if rows.len() > 1 { Some(k == 0) } else { None });
        if k == 0 {
            if !gathered.is_empty() {
                cell.content = std::mem::take(&mut gathered);
            }
        } else {
            cell.content = blank_content(&cell.content);
        }
        if let (true, Some(w)) = (old.is_empty(), width) {
            set_tcw(cell, w);
        }
        for s in inside[1..].iter().rev() {
            row.cells.remove(s.item);
        }
    }
    if !old.is_empty() {
        set_widths(t, &old);
    }
    Ok((rect.r0, rect.c0))
}

/// The number of the first paragraph of the cell at grid row `r`, column
/// `col` (or the nearest before it), in a table whose first paragraph is
/// `first`. A cell that carries on a merge gives the merge's first cell.
fn cell_para(t: &Table, first: usize, r: usize, col: usize) -> usize {
    let g = grid(t);
    let Some(mut r) = (!g.is_empty()).then(|| r.min(g.len() - 1)) else { return first };
    let pick = |gr: &GridRow| gr.slots.iter().rev().find(|s| s.col <= col).or(gr.slots.first()).copied();
    while r > 0 && pick(&g[r]).is_some_and(|s| s.cont) {
        r -= 1;
    }
    let target = (g[r].item, pick(&g[r]).map(|s| s.item));
    let mut n = first;
    for (i, item) in t.rows.iter().enumerate() {
        let RowItem::Row(row) = item else { continue };
        for (k, c) in row.cells.iter().enumerate() {
            if (i, Some(k)) == target {
                return n;
            }
            if let CellItem::Cell(c) = c {
                n += cell_len(c);
            }
        }
    }
    first
}

/// The table `change` makes of the one holding `from` and `to` (None when
/// it goes), where it is, and the position to put the cursor at after.
fn plan(model: &DocxModel, from: &Pos, to: &Pos, change: TableChange) -> Result<(Found, Option<Table>, Pos), EditError> {
    if from.story != to.story {
        return err("a table change takes cells of one table");
    }
    let a = locate_table(model, from)?;
    let b = locate_table(model, to)?;
    if a.path != b.path {
        return err("the cells are not in one table");
    }
    let table = table_ref(story_blocks(model, &from.story)?, &a.path);
    let g = grid(table);
    let cell = |f: &Found| -> Result<(usize, Slot), EditError> {
        let r = g.iter().position(|gr| gr.item == f.row).ok_or_else(|| EditError("no such row".into()))?;
        let s = g[r].slots.iter().find(|s| s.item == f.cell).copied().ok_or_else(|| EditError("no such cell".into()))?;
        Ok((r, s))
    };
    let (ra, sa) = cell(&a)?;
    let (rb, sb) = cell(&b)?;
    let rect = Rect { r0: ra.min(rb), r1: ra.max(rb), c0: sa.col.min(sb.col), c1: sa.end().max(sb.end()) - 1 };
    let mut t = table.clone();
    let at = match change {
        TableChange::InsertRowsAbove => Some(insert_rows(&mut t, &g, rect, false)),
        TableChange::InsertRowsBelow => Some(insert_rows(&mut t, &g, rect, true)),
        TableChange::InsertColumnsLeft | TableChange::InsertColumnsRight => {
            // A table in the body may grow to the text width; one in a cell
            // keeps its width.
            let limit = if a.path.len() == 1 { Some(text_width(model, &from.story, from.para)?) } else { None };
            Some(insert_columns(&mut t, &g, rect, change == TableChange::InsertColumnsRight, limit))
        }
        TableChange::DeleteRows => delete_rows(&mut t, &g, rect),
        TableChange::DeleteColumns => delete_columns(&mut t, &g, rect),
        TableChange::DeleteTable => None,
        TableChange::MergeCells => Some(merge_cells(&mut t, &g, rect)?),
    };
    let para = match at {
        Some((r, c)) => cell_para(&t, a.first, r, c),
        None => a.first,
    };
    let cursor = Pos { story: from.story.clone(), para, offset: 0 };
    Ok((a, at.map(|_| t), cursor))
}

/// Apply a table change (the `edit_table` edit).
pub(super) fn edit_table(model: &mut DocxModel, from: &Pos, to: &Pos, change: TableChange) -> Result<(), EditError> {
    let (found, table, _) = plan(model, from, to, change)?;
    let i = *found.path.last().unwrap();
    let top = found.path.len() == 1 && from.story == Story::Body;
    let list = nav(story_list_mut(model, &from.story)?, &found.path);
    match table {
        Some(t) => list[i] = Block::Table(t),
        None => {
            list.remove(i);
            if list.is_empty() {
                list.push(Block::Paragraph(Paragraph::default()));
            } else if top {
                // The body's section sits among its blocks by index.
                if let Some(s) = model.section_at.as_mut() {
                    if *s > i {
                        *s -= 1;
                    }
                }
            }
        }
    }
    Ok(())
}

/// The edit Word's table commands make (Layout › Insert Above, Insert Below,
/// Insert Left, Insert Right, Delete, Merge Cells) on the table holding the
/// cells from `from` to `to`, with the position for the cursor afterwards:
/// the first new row or column, the cell after those deleted, the merged
/// cell, or where the table was.
pub fn table_change_edits(model: &DocxModel, from: &Pos, to: &Pos, change: TableChange) -> Result<(Vec<Edit>, Pos), EditError> {
    let (_, _, cursor) = plan(model, from, to, change)?;
    Ok((vec![Edit::EditTable { from: from.clone(), to: to.clone(), change }], cursor))
}
