// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Track Changes in the docx editor, through the engine the page uses:
//! with Track Changes on, typing and deleting are recorded (and drawn as
//! Word draws them: inserted text underlined, deleted text struck through,
//! both in the author's colour), and Accept and Reject settle them.
//!
//! Run with `node web/docs-track.test.mjs [path/to/pkg]` (default: web/).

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

const WHO = 'Ann', WHEN = '2026-11-30T10:00:00Z';

function blank(text) {
  const doc = new DocxDocument(new Uint8Array(create_blank_docx()));
  doc.apply(JSON.stringify([{ op: 'insert_text', at: { para: 0, offset: 0 }, text }]));
  return doc;
}

/** Apply editor edits as the page does with Track Changes on. */
function tracked(doc, edits, cursor) {
  const plan = JSON.parse(doc.track_edits(JSON.stringify(edits), WHO, WHEN, cursor ? JSON.stringify(cursor) : ''));
  doc.apply(JSON.stringify(plan.edits));
  return plan.cursor;
}

const words = doc => layout_document(new Uint8Array(doc.save())).pages[0].elements
  .filter(e => e.kind === 'text' && e.text && e.text.trim());

test('Track Changes is a setting of the document', () => {
  const doc = blank('x');
  assert.equal(doc.tracking(), false);
  doc.apply(JSON.stringify([{ op: 'set_track_revisions', on: true }]));
  assert.equal(doc.tracking(), true);
  assert.equal(new DocxDocument(new Uint8Array(doc.save())).tracking(), true, 'not saved');
});

test('typed and deleted text is recorded and drawn as Word draws it', () => {
  const doc = blank('Hello world');
  tracked(doc, [{ op: 'insert_text', at: { para: 0, offset: 0 }, text: 'Oh ' }]);
  tracked(doc, [{ op: 'delete', from: { para: 0, offset: 9 }, to: { para: 0, offset: 14 } }]);
  assert.equal(doc.paragraph_text(0), 'Oh Hello world', 'deleted text stays');
  const marks = JSON.parse(doc.revision_marks());
  assert.deepEqual(marks.map(m => [m.kind, m.author, m.at.offset]), [['insert', WHO, 0], ['delete', WHO, 9]]);
  const els = words(doc);
  const oh = els.find(e => e.text.startsWith('Oh'));
  const world = els.find(e => e.text.startsWith('world'));
  assert.ok(oh.underline, 'inserted text is not underlined');
  assert.ok(world.strikethrough, 'deleted text is not struck through');
  assert.notEqual(oh.color, els.find(e => e.text.startsWith('Hello')).color, 'inserted text is not coloured');
});

test('Accept and Reject at the caret, then all', () => {
  const doc = blank('Hello world');
  tracked(doc, [{ op: 'insert_text', at: { para: 0, offset: 0 }, text: 'Oh ' }]);
  tracked(doc, [{ op: 'delete', from: { para: 0, offset: 9 }, to: { para: 0, offset: 14 } }]);
  const ids = JSON.parse(doc.revisions_in('{"para":0,"offset":11}', '{"para":0,"offset":11}'));
  assert.equal(ids.length, 1, 'the caret in "world" touches its deletion only');
  doc.apply(JSON.stringify([{ op: 'review', accept: true, ids }]));
  assert.equal(doc.paragraph_text(0), 'Oh Hello ');
  doc.apply(JSON.stringify([{ op: 'review', accept: false }]));
  assert.equal(doc.paragraph_text(0), 'Hello ');
  assert.deepEqual(JSON.parse(doc.revision_marks()), []);
});

test('typing over a selection, and Enter, while tracking', () => {
  const doc = blank('Hello world');
  const at = tracked(doc, [{ op: 'replace', from: { para: 0, offset: 6 }, to: { para: 0, offset: 11 }, text: 'earth' }], { para: 0, offset: 11 });
  assert.deepEqual([at.para, at.offset], [0, 16], 'the caret goes after the new text, past the deleted');
  tracked(doc, [{ op: 'split_paragraph', at: { para: 0, offset: 5 } }]);
  assert.deepEqual(JSON.parse(doc.paragraphs()), ['Hello', ' worldearth']);
  assert.deepEqual(JSON.parse(doc.revision_marks()).map(m => m.kind), ['paragraph', 'delete', 'insert']);
  doc.apply(JSON.stringify([{ op: 'review', accept: false }]));
  assert.deepEqual(JSON.parse(doc.paragraphs()), ['Hello world']);
});
