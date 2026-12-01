// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Does the spreadsheet page draw the charts it inserts?
//!
//! Each kind the Chart menu offers is made the way the page makes it (the
//! macro engine's Shapes.AddChart2 and SetSourceData over the sample's sales
//! table), written into the file and read back, and the page's own painter
//! draws it on a canvas that records what it is asked to draw. The kinds
//! differ in what they draw, so each is checked for its own marks: a column
//! chart a bar per series per category, a pie a slice per category, a line
//! a stroke per series.
//!
//! Run with `node web/chart.test.mjs`.

import { readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const page = await readFile(join(here, 'xlsx-demo.html'), 'utf8');
const engine = await import(pathToFileURL(join(here, 'oxidocs_wasm.js')).href);
await engine.default({ module_or_path: await readFile(join(here, 'oxidocs_wasm_bg.wasm')) });

/** The source of one top-level function declaration, braces balanced. */
function lift(name) {
  const at = page.indexOf(`function ${name}(`);
  if (at < 0) throw new Error(`the page no longer has ${name}()`);
  let depth = 0;
  let open = false;
  for (let i = page.indexOf('{', at); i < page.length; i++) {
    if (page[i] === '{') { depth += 1; open = true; }
    else if (page[i] === '}') depth -= 1;
    if (open && depth === 0) return page.slice(at, i + 1);
  }
  throw new Error(`${name}() is never closed`);
}

/** The source of one top-level `const NAME = ...;`, brackets balanced. */
function liftBinding(name) {
  const at = page.indexOf(`const ${name} = `);
  if (at < 0) throw new Error(`the page no longer has ${name}`);
  let depth = 0;
  for (let i = at; i < page.length; i++) {
    const ch = page[i];
    if ('([{'.includes(ch)) depth += 1;
    else if (')]}'.includes(ch)) depth -= 1;
    else if (ch === ';' && depth === 0) return page.slice(at, i + 1);
  }
  throw new Error(`${name} is never closed`);
}

const source = [
  'let book = null;',
  'const format_cell_number = (value) => String(value);',
  liftBinding('CHART_ACCENTS'),
  liftBinding('CHART_KINDS'),
  ...['chartColour', 'niceStep', 'chartNumber', 'chartCategory', 'chartX', 'chartFont', 'paintChart'].map(lift),
  'export { paintChart, CHART_KINDS, niceStep };',
  'export function useBook(next) { book = next; }',
].join('\n');
const lifted = await import('data:text/javascript;base64,' + Buffer.from(source).toString('base64'));

/** A 2D context that keeps a tally of what it was asked to draw. */
function recorder() {
  const tally = { fillRect: 0, arc: 0, stroke: 0, fill: 0, fillText: [] };
  const ink = new Proxy({}, {
    get(target, key) {
      if (key in target) return target[key];
      if (key === 'measureText') return (text) => ({ width: String(text).length * 6 });
      if (key === 'fillText') return (text) => tally.fillText.push(String(text));
      if (key in tally) return () => { tally[key] += 1; };
      return () => {};
    },
    set(target, key, value) { target[key] = value; return true; },
  });
  return { ink, tally };
}

const sample = await readFile(join(here, 'samples', 'quarterly-sales.xlsx'));
let failed = 0;
function check(what, ok, detail = '') {
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${what}${detail ? ' — ' + detail : ''}`);
  if (!ok) failed += 1;
}

for (const [kind, [style, type]] of Object.entries(lifted.CHART_KINDS)) {
  const book = engine.parse_spreadsheet(sample);
  const macro = ['Public Sub OxiUi()',
    'Dim src As Object, at As Object, ch As Object',
    'Set src = Worksheets(1).Range("A3:E8")',
    'Set at = Worksheets(1).Cells(src.Row, src.Column + src.Columns.Count + 1)',
    `Set ch = Worksheets(1).Shapes.AddChart2(${style}, ${type}, at.Left, at.Top, 360, 216).Chart`,
    'ch.SetSourceData Source:=src',
    'End Sub'].join('\n');
  const run = engine.run_spreadsheet_vba_with_outcome(book, macro, 'OxiUi', [], 0, 'sample.xlsx', undefined);
  check(`${kind}: the macro engine makes it`, !run.error, run.error?.message);
  // Through the file and back, as a saved and reopened workbook would be.
  const saved = engine.edit_xlsx_from_workbook(sample, run.workbook);
  const reopened = engine.parse_spreadsheet(saved);
  lifted.useBook(reopened);
  const chart = (reopened.sheets[0].drawings || []).map((one) => one.kind?.Chart).find(Boolean);
  check(`${kind}: it survives the save`, !!chart);
  if (!chart) continue;
  const { ink, tally } = recorder();
  lifted.paintChart(ink, chart, { left: 0, top: 0, right: 480, bottom: 288 });
  const series = chart.series.length;
  const categories = chart.series[0].values.length;
  if (kind === 'column' || kind === 'bar') {
    // A background, then one bar per series per category (legend keys too).
    check(`${kind}: a bar for every value`, tally.fillRect >= 1 + series * categories,
      `${tally.fillRect} rectangles for ${series}×${categories}`);
  } else if (kind === 'pie') {
    check('pie: a slice for every category', tally.arc === categories, `${tally.arc} arcs`);
  } else if (kind === 'line') {
    check('line: a stroke for every series', tally.stroke >= series, `${tally.stroke} strokes`);
  } else if (kind === 'area') {
    check('area: a filled band for every series', tally.fill >= series, `${tally.fill} fills`);
  } else if (kind === 'scatter') {
    check('scatter: a marker for every point', tally.arc >= series * categories, `${tally.arc} markers`);
  }
  const legend = chart.legend
    ? (kind === 'pie' ? ['ノートPC', 'ドック'] : ['第1四半期', '第4四半期'])
    : [];
  check(`${kind}: the legend names what is plotted`, legend.every((name) => tally.fillText.includes(name)));
}

check('a tick step is 1, 2 or 5 times a power of ten',
  lifted.niceStep(1_560_000, 5) === 500_000 && lifted.niceStep(9, 5) === 2 && lifted.niceStep(0.7, 5) === 0.2);

if (failed) {
  console.log(`\n${failed} failed`);
  process.exit(1);
}
console.log('\ncharts are drawn');
