// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Home › Styles, superscript and subscript, Clear All Formatting and
//! paragraph spacing in the docx editor, through the engine the page uses.
//!
//! The heading buttons used to write a fixed style id ("Heading1"): a new
//! document has no such style and a Japanese one calls it "1", so the
//! heading did not take. Styles now go by name and Word's built-in ones are
//! defined when a document lacks them.
//!
//! Run with `node web/docs-format.test.mjs [path/to/pkg]` (default: web/).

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

const at = (para, offset = 0) => JSON.stringify({ para, offset });

function blank(...paras) {
  const doc = new DocxDocument(new Uint8Array(create_blank_docx()));
  const edits = [];
  paras.forEach((p, i) => {
    if (i) edits.push({ op: 'split_paragraph', at: { para: i - 1, offset: paras[i - 1].length } });
    edits.push({ op: 'insert_text', at: { para: i, offset: 0 }, text: p });
  });
  doc.apply(JSON.stringify(edits));
  return doc;
}
const els = doc => layout_document(new Uint8Array(doc.save())).pages[0].elements.filter(e => e.kind === 'text' && e.text && e.text.trim());
const word = (doc, w) => els(doc).find(e => e.text.trim() === w);

test('Heading 1 takes in a new document, which lacks the style', () => {
  const doc = blank('Title', 'Body');
  const before = JSON.parse(doc.paragraph_styles()).find(s => s.name === 'heading 1');
  assert.equal(before.id, null, 'a blank document has no Heading 1');
  doc.apply(doc.style_edits(at(0), at(0), 'heading 1'));
  assert.equal(JSON.parse(doc.paragraph_format(at(0))).style, 'heading 1');
  assert.equal(word(doc, 'Title').font_size, 16);
  assert.equal(word(doc, 'Body').font_size, 11);
  assert.equal(JSON.parse(doc.paragraph_styles()).find(s => s.name === 'heading 1').id, 'Heading1');
  // Normal takes it off again.
  doc.apply(doc.style_edits(at(0), at(0), 'Normal'));
  assert.equal(word(doc, 'Title').font_size, 11);
});

test('superscript and subscript toggle', () => {
  const doc = blank('E=mc2 H2O');
  doc.apply(JSON.stringify([{ op: 'format_text', from: { para: 0, offset: 4 }, to: { para: 0, offset: 5 }, patch: { set: [{ name: 'w:vertAlign', attrs: [['w:val', 'superscript']] }] } }]));
  assert.equal(doc.vert_align(at(0, 4), at(0, 5)), 'superscript');
  assert.equal(doc.vert_align(at(0, 0), at(0, 5)), undefined, 'mixed');
  const two = els(doc).find(e => e.text === '2');
  assert.ok(two && two.font_size < 11, 'the superscript is not set smaller');
});

test('Clear All Formatting makes the paragraph plain Normal text', () => {
  const doc = blank('Plain please');
  doc.apply(doc.style_edits(at(0), at(0), 'heading 1'));
  doc.apply(JSON.stringify([{ op: 'format_text', from: { para: 0, offset: 0 }, to: { para: 0, offset: 5 }, patch: { set: [{ name: 'w:b' }, { name: 'w:color', attrs: [['w:val', 'FF0000']] }] } }]));
  doc.apply(doc.clear_formatting_edits(at(0, 0), at(0, 12)));
  const e = word(doc, 'Plain');
  assert.equal(e.font_size, 11);
  assert.ok(!e.bold);
  assert.equal(JSON.parse(doc.paragraph_format(at(0))).style, 'Normal');
});

test('space before a paragraph moves it down', () => {
  const doc = blank('One', 'Two');
  const y0 = word(doc, 'Two').y;
  doc.apply(doc.spacing_edits(at(1), at(1), 240, -1));
  assert.equal(JSON.parse(doc.paragraph_format(at(1))).before, 240);
  // The gap is the larger of the space after "One" (Normal's 8pt) and
  // the space before "Two", so "Two" moves down by 12 - 8 = 4pt.
  assert.ok(Math.abs(word(doc, 'Two').y - y0 - 4) < 0.5, `moved ${word(doc, 'Two').y - y0}pt, not 4`);
});
