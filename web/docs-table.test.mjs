// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! The Table Layout tab of the docx editor, through the engine the page
//! uses: rows and columns inserted beside the caret's cell, rows, columns
//! and the table deleted, and cells merged, each saved as a document the
//! engine lays out with the new shape.
//!
//! Run with `node web/docs-table.test.mjs [path/to/pkg]` (default: web/).

import assert from 'node:assert/strict';
import test from 'node:test';
import { readFile } from 'node:fs/promises';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { dirname, join, resolve } from 'node:path';

const here = dirname(fileURLToPath(import.meta.url));
const pkg = resolve(process.argv[2] || here);
const wasm = await import(pathToFileURL(join(pkg, 'oxidocs_wasm.js')).href);
await wasm.default({ module_or_path: await readFile(join(pkg, 'oxidocs_wasm_bg.wasm')) });
const { layout_document, DocxDocument, create_blank_docx } = wasm;

/** A blank document holding a rows x cols table, cells "r0c0", "r0c1", ... */
function tableDoc(rows, cols) {
  const doc = new DocxDocument(new Uint8Array(create_blank_docx()));
  const plan = JSON.parse(doc.table_edits(JSON.stringify({ para: 0, offset: 0 }), rows, cols));
  doc.apply(JSON.stringify(plan.edits));
  const fill = [];
  for (let k = 0; k < rows * cols; k++) fill.push({ op: 'insert_text', at: { para: k, offset: 0 }, text: `r${Math.floor(k / cols)}c${k % cols}` });
  doc.apply(JSON.stringify(fill));
  return doc;
}

/** Run a Table Layout command from cell paragraph `a` to `b`, as the page
    does; the cursor it gives. */
function change(doc, a, b, what) {
  const plan = JSON.parse(doc.table_change_edits(JSON.stringify({ para: a, offset: 0 }), JSON.stringify({ para: b, offset: 0 }), what));
  doc.apply(JSON.stringify(plan.edits));
  return plan.cursor;
}

/** The laid-out table: for each row, the text of each cell left to right. */
function laidOut(doc) {
  const els = layout_document(new Uint8Array(doc.save())).pages[0].elements
    .filter(e => e.kind === 'text' && e.cell_row_index != null && e.paragraph_index != null);
  const rows = new Map();
  for (const e of els) {
    if (!rows.has(e.cell_row_index)) rows.set(e.cell_row_index, new Map());
    const cells = rows.get(e.cell_row_index);
    const key = e.cell_col_index;
    cells.set(key, (cells.get(key) || '') + (e.text || ''));
  }
  return [...rows.keys()].sort((a, b) => a - b)
    .map(r => [...rows.get(r).entries()].sort((a, b) => a[0] - b[0]).map(([, t]) => t.trim()));
}

test('Insert Below and Insert Right add a row and a column beside the caret', () => {
  const doc = tableDoc(2, 2);
  let at = change(doc, 0, 0, 'insert_rows_below');
  assert.deepEqual(at, { story: 'body', para: 2, offset: 0 }, 'the caret goes to the new row');
  assert.deepEqual(laidOut(doc), [['r0c0', 'r0c1'], ['', ''], ['r1c0', 'r1c1']]);
  at = change(doc, 0, 0, 'insert_columns_right');
  assert.deepEqual(at, { story: 'body', para: 1, offset: 0 }, 'the caret goes to the new column');
  assert.deepEqual(laidOut(doc), [['r0c0', '', 'r0c1'], ['', '', ''], ['r1c0', '', 'r1c1']]);
});

test('Delete Rows, Delete Columns and Delete Table', () => {
  const doc = tableDoc(3, 3);
  change(doc, 4, 4, 'delete_columns');
  assert.deepEqual(laidOut(doc), [['r0c0', 'r0c2'], ['r1c0', 'r1c2'], ['r2c0', 'r2c2']]);
  change(doc, 0, 2, 'delete_rows');
  assert.deepEqual(laidOut(doc), [['r2c0', 'r2c2']]);
  const at = change(doc, 0, 0, 'delete_table');
  assert.deepEqual(at, { story: 'body', para: 0, offset: 0 });
  assert.deepEqual(laidOut(doc), []);
});

test('Merge Cells joins the selected cells and what they hold', () => {
  const doc = tableDoc(2, 3);
  change(doc, 0, 1, 'merge_cells');
  const rows = laidOut(doc);
  assert.equal(rows[0].length, 2, 'the first row has two cells now');
  assert.deepEqual(rows[0][0].replace(/\s+/g, ''), 'r0c0r0c1');
  assert.deepEqual(rows[1], ['r1c0', 'r1c1', 'r1c2']);
  // The merged cell spans the first two columns' width.
  const els = layout_document(new Uint8Array(doc.save())).pages[0].elements;
  const x = text => els.find(e => e.kind === 'text' && e.text === text).x;
  assert.ok(Math.abs(x('r0c2') - x('r1c2')) < 0.5, 'r0c2 is not over r1c2');
});

test('a command outside a table, or a merge of one cell, is refused', () => {
  const doc = tableDoc(1, 2);
  // The paragraph after the table is paragraph 2.
  assert.throws(() => doc.table_change_edits('{"para":2,"offset":0}', '{"para":2,"offset":0}', 'delete_rows'));
  assert.throws(() => doc.table_change_edits('{"para":0,"offset":0}', '{"para":0,"offset":0}', 'merge_cells'));
  assert.throws(() => doc.table_change_edits('{"para":0,"offset":0}', '{"para":0,"offset":0}', 'explode'));
});
