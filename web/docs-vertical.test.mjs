// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Clicking and typing in vertical text (縦書き) in the docx editor.
//!
//! A form's row label set top to bottom in its cell (tcPr textDirection
//! tbRlV, 「プロダクトの優位性」) is laid out as one element as high as one
//! character, while the page draws every character down the column. A click
//! below the first character missed the element and put the caret in some
//! other cell, and the caret and the selection were measured sideways.
//!
//! This runs the page's own hit testing, caret and arrow movement against the
//! real engine's layout of tests/fixtures/vertical_cell_label.docx (a 2-cell
//! table, 「製品の優位性」 vertical in the first cell) and
//! tests/fixtures/vertical_text.docx (a tbRl section, a character per element).
//!
//! Run with `node --test web/docs-vertical.test.mjs [path/to/pkg]` (default: web/).

import assert from 'node:assert/strict';
import test from 'node:test';
import { readFile } from 'node:fs/promises';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { dirname, join, resolve } from 'node:path';

const here = dirname(fileURLToPath(import.meta.url));
const pkg = resolve(process.argv[2] || here);
const wasm = await import(pathToFileURL(join(pkg, 'oxidocs_wasm.js')).href);
await wasm.default({ module_or_path: await readFile(join(pkg, 'oxidocs_wasm_bg.wasm')) });
const { layout_document, DocxDocument } = wasm;

const html = await readFile(join(here, 'docs.html'), 'utf8');
function fn(name) {
  const start = html.indexOf(`function ${name}(`);
  assert.ok(start >= 0, `docs.html has no ${name}()`);
  return html.slice(start, html.indexOf('\n}', start) + 2);
}

// The page's functions over a stand-in canvas: 5pt per character.
function editor(layoutResult, modelDoc) {
  const document = { createElement: () => ({ getContext: () => ({ measureText: t => ({ width: t.length * 5 }) }) }) };
  const body = ['caretStop', 'vertAdvance', 'vertSpan', 'elemSpan', 'vertUnits', 'vertIndex', 'hitTestText',
    'getCharOffset', 'getCursorXY', 'moveCursor', 'elCells', 'modelPosAt']
    .map(fn).join('\n') + `
    return {
      hit: (x, y) => hitTestText({ clientX: x, clientY: y, target: canvas }, 0),
      xy: pos => getCursorXY(pos),
      move(pos, dir) { cursorPos = { ...pos }; moveCursor(dir); return cursorPos; },
      modelPos: pos => modelPosAt(layoutResult.pages[pos.pageIndex].elements[pos.elemIndex], pos.charOffset),
    };`;
  const canvas = { width: 1000, height: 1000, getBoundingClientRect: () => ({ left: 0, top: 0, width: 1000, height: 1000 }) };
  return new Function('layoutResult', 'modelDoc', 'document', 'canvas', 'currentScale', 'startCursorBlink',
    `let cursorPos = null;\n${body}`)(layoutResult, modelDoc, document, canvas, 1, () => {});
}

const cellBytes = new Uint8Array(await readFile(join(here, '../tests/fixtures/vertical_cell_label.docx')));
const LABEL = '製品の優位性';
const label = list => list.find(e => e.kind === 'text' && e.is_vertical && e.text === LABEL);

test('the cell label is one vertical element', () => {
  const el = label(layout_document(cellBytes).pages[0].elements);
  assert.ok(el, 'no vertical label');
  assert.equal(el.cell_row_index, 0);
  assert.equal(el.cell_col_index, 0);
});

test('a click on any character of the label puts the caret beside it', () => {
  const layout = layout_document(cellBytes);
  const ed = editor(layout, null);
  const el = label(layout.pages[0].elements);
  const adv = el.font_size;
  for (let k = 0; k < LABEL.length; k++) {
    // The upper half of character k: before it; the lower half: after it.
    const upper = ed.hit(el.x + el.width / 2, el.y + k * adv + adv * 0.3);
    assert.equal(layout.pages[0].elements[upper.elemIndex], el, `character ${k} missed`);
    assert.equal(upper.charOffset, k);
    const lower = ed.hit(el.x + el.width / 2, el.y + k * adv + adv * 0.7);
    assert.equal(lower.charOffset, k + 1);
  }
});

test('the caret lies across the column under the character before it', () => {
  const layout = layout_document(cellBytes);
  const ed = editor(layout, null);
  const el = label(layout.pages[0].elements);
  const elemIndex = layout.pages[0].elements.indexOf(el);
  const xy = ed.xy({ pageIndex: 0, elemIndex, charOffset: 3 });
  assert.ok(xy.vertical);
  assert.equal(xy.y, el.y + 3 * el.font_size);
  assert.equal(xy.x, el.x);
  assert.ok(xy.w > 0);
});

test('typing at a click in the label lands at that character', () => {
  const layout = layout_document(cellBytes);
  const model = new DocxDocument(cellBytes);
  const ed = editor(layout, model);
  const el = label(layout.pages[0].elements);
  // Between 品 and の: the lower half of the second character.
  const hit = ed.hit(el.x + el.width / 2, el.y + 1.7 * el.font_size);
  const at = ed.modelPos(hit);
  assert.ok(at, 'the caret has no document position');
  model.apply(JSON.stringify([{ op: 'insert_text', at, text: 'X' }]));
  const after = layout_document(new Uint8Array(model.save())).pages[0].elements;
  assert.ok(after.some(e => e.is_vertical && e.text === '製品Xの優位性'), 'the text went elsewhere');
});

test('the horizontal cell beside it still takes clicks', () => {
  const layout = layout_document(cellBytes);
  const ed = editor(layout, null);
  const h = layout.pages[0].elements.find(e => e.kind === 'text' && e.text?.startsWith('Horizontal'));
  const hit = ed.hit(h.x + 11, h.y + h.height / 2);
  assert.equal(layout.pages[0].elements[hit.elemIndex], h);
  assert.equal(hit.charOffset, 2);
});

test('in a tbRl section a click picks the character, and up and down walk the column', () => {
  return readFile(join(here, '../tests/fixtures/vertical_text.docx')).then(raw => {
    const layout = layout_document(new Uint8Array(raw));
    const list = layout.pages[0].elements;
    const ed = editor(layout, null);
    const tate = list.find(e => e.text === '縦');
    const hit = ed.hit(tate.x + tate.width / 2, tate.y + tate.font_size * 0.3);
    assert.equal(list[hit.elemIndex], tate);
    assert.equal(hit.charOffset, 0);
    const down = ed.move(hit, 1);
    assert.equal(list[down.elemIndex], tate);
    assert.equal(down.charOffset, 1);
  });
});
