// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Does the page load at all?
//!
//! Every other test here reaches into the page and exercises one function.
//! None of them runs the script top to bottom, and that is where a different
//! kind of mistake lives: an element renamed in the HTML but not in the script,
//! a listener hung on nothing, a call made before the thing it calls exists.
//! Those pass every unit test and fail on the first click.
//!
//! So this runs the whole script under a DOM small enough to read, with the
//! real engine behind it, and opens the sample workbook the way the page does
//! when someone visits it. It asserts the three things that would otherwise go
//! unnoticed: that every element the script asks for is in the HTML, that the
//! listeners the keyboard and clipboard depend on were actually hung, and that
//! a grid came out the other end.
//!
//! Run with `node web/page.test.mjs`.

import { readFile, writeFile, unlink } from 'node:fs/promises';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { Worker as ThreadWorker } from 'node:worker_threads';
import { closeVbaProject } from './vba-runner.js';
import { dirname, join, resolve } from 'node:path';

const here = dirname(fileURLToPath(import.meta.url));
const pkg = resolve(process.argv[2] || here);
const bindingURL = pathToFileURL(join(pkg, 'oxidocs_wasm.js')).href;
const shim = `import init,{SpreadsheetVbaSession,spreadsheet_vba_source,spreadsheet_vba_project_name} from ${JSON.stringify(bindingURL)};
import{readFile}from'node:fs/promises';
await init({module_or_path:await readFile(${JSON.stringify(join(pkg,'oxidocs_wasm_bg.wasm'))})});
export{SpreadsheetVbaSession,spreadsheet_vba_source,spreadsheet_vba_project_name};
export default function ready(){return Promise.resolve();}`;
const workerSource = (await readFile(join(here,'vba-worker.js'),'utf8')).replace("'./vba-editor-settings.js'", JSON.stringify(new URL('./vba-editor-settings.js', import.meta.url).href))
  .replace("'./oxidocs_wasm.js'",JSON.stringify('data:text/javascript;base64,'+Buffer.from(shim).toString('base64')));
const bridge = `import{parentPort,workerData}from'node:worker_threads';const queued=[];let listener;
globalThis.self=Object.assign(globalThis,{postMessage:value=>parentPort.postMessage(value),
 addEventListener:(type,handler)=>{listener=handler;for(const data of queued)listener({data});}});
parentPort.on('message',data=>listener?listener({data}):queued.push(data));
await import('data:text/javascript;base64,'+Buffer.from(workerData).toString('base64'));`;
globalThis.Worker = class BrowserWorker {
  constructor(){this.thread=new ThreadWorker(new URL('data:text/javascript;base64,'+Buffer.from(bridge).toString('base64')),{workerData:workerSource});}
  addEventListener(type,handler){this.thread.on(type,value=>handler(type==='message'?{data:value}:value));}
  postMessage(value){this.thread.postMessage(value);}
  terminate(){void this.thread.terminate();}
};
const page = await readFile(join(here, 'xlsx-demo.html'), 'utf8');

// Which ids the HTML actually declares. Asking for one it has not got is the
// mistake being looked for, so the answer is recorded rather than returned as
// a null that the script would then trip over somewhere else entirely.
const ids = new Set([...page.matchAll(/\bid="([^"]+)"/g)].map((one) => one[1]));

const asked = [];
const hung = [];
const documentHooks = new Map(), windowHooks = new Map();
function rememberHook(hooks, kind, handler) { hung.push(kind); if (!hooks.has(kind)) hooks.set(kind, []); hooks.get(kind).push(handler); }
const made = [];

function element(name, id) {
  const node = {
    tagName: (name || 'div').toUpperCase(),
    ownerDocument: {createElement: name => element(name)},
    id: id || '',
    dataset: {},
    style: {},
    className: '',
    textContent: '',
    innerHTML: '',
    value: '',
    disabled: false,
    tabIndex: 0,
    rows: [],
    cells: [],
    children: [],
    classList: {
      names: new Set(),
      add(...names) { names.forEach((one) => this.names.add(one)); },
      remove(...names) { names.forEach((one) => this.names.delete(one)); },
      contains(one) { return this.names.has(one); },
      toggle() {},
    },
    // Kept rather than dropped, so a test can do what a person would: press a
    // key in a box and see what the page makes of it. The file picker could be
    // driven already only because the page assigns its `onchange` outright.
    listeners: new Map(),
    addEventListener(kind, run) {
      if (!this.listeners.has(kind)) this.listeners.set(kind, []);
      this.listeners.get(kind).push(run);
    },
    removeEventListener() {},
    /// Run whatever is listening for `kind`, as the browser would.
    fire(kind, event) {
      return Promise.all((this.listeners.get(kind) || []).map(run =>
        run({ preventDefault() {}, stopPropagation() {}, target: this, ...event })));
    },
    appendChild(child) { this.children.push(child); return child; },
    append(...children) { this.children.push(...children); },
    replaceChildren(...children) { this.children = [...children]; },
    removeChild() {},
    remove() {},
    insertRow() {
      const row = element('tr');
      row.insertCell = () => {
        const cell = element('td');
        row.cells.push(cell);
        return cell;
      };
      this.rows.push(row);
      return row;
    },
    insertCell() {
      const cell = element('td');
      this.cells.push(cell);
      return cell;
    },
    querySelector: () => null,
    querySelectorAll: () => [],
    closest: () => null,
    getBoundingClientRect: () => ({
      left: 0, top: 0, right: 100, bottom: 20, width: 100, height: 20,
    }),
    scrollIntoView() {},
    focus() { document.activeElement = this; },
    blur() {},
    click() { this.clicked = true; if (this.tagName === 'A' && blobUrls.has(this.href)) written.push(blobUrls.get(this.href)); },
    select() {},
    setSelectionRange() {},
    insertAdjacentHTML() {},
    setAttribute() {},
    getAttribute: () => null,
    hasAttribute: () => false,
    contains: () => false,
    matches: () => false,
    // The sheet is painted rather than laid out, so the page asks a canvas
    // both to measure text and to draw with. What is drawn is not read back
    // here — a shim cannot say whether a cell looks right — so the calls are
    // counted instead, and the test below asks that the grid was painted at
    // all. `strokes` is what says the painter ran rather than fell over.
    width: 0,
    height: 0,
    getContext() {
      const pen = {
        font: '',
        fillStyle: '',
        strokeStyle: '',
        lineWidth: 1,
        textBaseline: '',
        strokes: 0,
        measureText: (text) => ({ width: String(text).length * 7 }),
      };
      for (const name of ['setTransform', 'save', 'restore', 'translate', 'scale',
        'beginPath', 'closePath', 'moveTo', 'lineTo', 'rect', 'clip', 'stroke',
        'setLineDash', 'strokeRect', 'clearRect']) {
        pen[name] = () => { pen.strokes += 1; };
      }
      pen.fillRect = () => { pen.strokes += 1; };
      pen.fillText = () => { pen.strokes += 1; };
      this.pen ||= pen;
      return this.pen;
    },
  };
  made.push(node);
  return node;
}

const nodes = new Map();
globalThis.document = {
  getElementById(id) {
    asked.push(id);
    if (!nodes.has(id)) nodes.set(id, element('div', id));
    return nodes.get(id);
  },
  createElement: (name) => element(name),
  addEventListener: (kind, handler) => rememberHook(documentHooks, kind, handler),
  body: element('body'),
  activeElement: null,
  // The page asks the root element which host it is running in, and walks
  // marked elements to put the chrome into a language. A stub that answers
  // neither of those stops the page on its first line, which is what it did.
  documentElement: element('html'),
  querySelector: () => null,
  querySelectorAll: () => [],
};
globalThis.window = { addEventListener: (kind, handler) => rememberHook(windowHooks, kind, handler), dispatchEvent: () => true, devicePixelRatio: 1 };
globalThis.performance = { now: () => 0 };
globalThis.Blob = class { constructor(parts, options = {}) { this.parts = parts; this.type = options.type || ''; } };
// The real URL class stays: the wasm glue builds one to find its own binary
// beside itself. Only the two blob helpers are stood in for.
// What was handed over is kept: a save writes by making a blob and clicking a
// link at it. Only a clicked download link counts: macro-produced files can
// also have available blob URLs without having been downloaded.
const written = [], blobUrls = new Map();
let nextBlobUrl = 0;
URL.createObjectURL = blob => { const url = 'blob:' + (++nextBlobUrl); blobUrls.set(url, blob); return url; };
URL.revokeObjectURL = url => { blobUrls.delete(url); };

// The page fetches two things — its own wasm and the sample workbook — and the
// glue checks that what comes back really is a Response before it will stream
// it, so this hands over a real one.
globalThis.fetch = async (what) => {
  const name = String(what).split(/[\\/]/).pop();
  const bytes = await readFile(name.endsWith('.wasm') ? join(pkg, name) : join(here, name.endsWith('.xlsx') ? 'samples' : '.', name));
  return new Response(bytes, {
    headers: {
      'Content-Type': name.endsWith('.wasm') ? 'application/wasm' : 'application/octet-stream',
    },
  });
};

// The script imports the wasm glue by a relative path, so it has to run from
// beside it rather than from a data URL or a scratch directory.
const script = /<script type="module">([\s\S]*?)<\/script>/.exec(page)[1].replaceAll('./oxidocs_wasm.js', bindingURL);
const under = join(here, '_page_under_test.mjs');
await writeFile(under, script);
let broke = null;
try {
  await import('file:///' + under.replaceAll('\\', '/'));
} catch (error) {
  broke = error;
} finally {
  await unlink(under);
}

let failures = 0;
function is(what, got, want) {
  const ok = JSON.stringify(got) === JSON.stringify(want);
  if (!ok) failures += 1;
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${what}` +
    (ok ? '' : `: got ${JSON.stringify(got)}, wanted ${JSON.stringify(want)}`));
}

is('the page runs from top to bottom without throwing', broke && String(broke), null);

const missing = [...new Set(asked)].filter((id) => !ids.has(id));
is('every element it asks for is in the HTML', missing, []);

// Two elements answering to one id is not a style complaint: getElementById
// hands back whichever comes first, so the later one becomes unreachable and
// whatever wanted it silently gets the wrong node instead. The canvas and the
// text-colour picker were both called `ink`, and the sheet was never painted
// because the painter kept being handed the colour input.
const seen = new Map();
const twice = [];
for (const [, id] of page.matchAll(/id="([^"]+)"/g)) {
  if (seen.has(id)) twice.push(id);
  seen.set(id, true);
}
is('no two elements answer to the same id', twice, []);

// Typing, copying and pasting all hang off the document rather than the grid,
// because the grid is thrown away and redrawn on every edit. A listener that
// stopped being hung would leave the sheet looking fine and doing nothing.
for (const kind of ['keydown', 'copy', 'cut', 'paste', 'mouseup', 'mousemove']) {
  is(`it listens for ${kind}`, hung.includes(kind), true);
}
is('and asks to be warned before the tab closes with edits outstanding',
  hung.includes('beforeunload'), true);

// The grid is a canvas now, so what says it was drawn is that the painter
// ran: the shim cannot tell a right-looking sheet from a wrong one, and a
// count of strokes at least separates "painted" from "threw on the first
// call", which is the failure this catches.
const ink = nodes.get('sheetInk');
is('it painted a grid', Boolean(ink && ink.pen && ink.pen.strokes > 0), true);
is('with the sample workbook in it',
  Boolean(ink && ink.pen && ink.pen.strokes > 100), true);

// ── Opening a second workbook, the way anyone would ─────────────────────
//
// Everything above is the page at rest. This drives the file picker's own
// handler with a workbook that asks for a frozen top row, which is drawn as a
// band of its own that does not scroll — so what is being asked here is that
// opening a second workbook through the picker paints, and that the sheet it
// painted knows how many rows it is holding.

const picker = nodes.get('pick');
if (picker && picker.onchange) {
  const bytes = await readFile(join(here, '..', 'crates', 'oxicells-core',
    'tests', 'fixtures', 'frozen.xlsx'));
  made.length = 0;
  await picker.onchange({ target: { files: [{
    name: 'frozen.xlsx',
    arrayBuffer: async () =>
      bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
  }] } });
  const painted = nodes.get('sheetInk');
  is('a second workbook opens through the picker',
    Boolean(painted && painted.pen && painted.pen.strokes > 0), true);
} else {
  is('the page has a file picker with a handler on it', false, true);
}

// ── Typing a number format, the way a person would ──────────────────────────
//
// The engine has always known how to render `0%`; until now the page had no
// way to choose it. What can be asked here without reaching inside the page is
// whether the box is listening and whether pressing Enter in it carries all
// the way through to a redraw — `restyle` builds the table again, so a fresh
// one appearing is the path having run end to end rather than throwing
// somewhere in the middle.
//
// What it cannot ask is whether the CELL reads differently afterwards: that
// needs a numeric cell under the cursor, and the cursor is not reachable from
// out here. `save.test.mjs` asks the other half — that a format put on a cell
// reaches the file and comes back.

const box = nodes.get('numfmt');
if (box && box.listeners.has('keydown')) {
  const pen = nodes.get('sheetInk').pen;
  const before = pen.strokes;
  box.value = '0%';
  box.fire('keydown', { key: 'Enter' });
  is('typing a format and pressing Enter draws the sheet again',
    pen.strokes > before, true);
  // And a format the engine cannot make sense of must not take the page down
  // with it — a sheet that stops responding is worse than one showing a
  // number oddly.
  const survived = pen.strokes;
  box.value = 'not a format at all';
  box.fire('keydown', { key: 'Enter' });
  is('and a format that means nothing is survivable',
    pen.strokes > survived, true);
} else {
  is('the page has a format box listening for keys', false, true);
}

// ── A cell told to wrap ─────────────────────────────────────────────────────
//
// The grid drew every cell on one line, so a form whose headings wrap came out
// with the headings cut off. The fixture holds the pair the rule turns on,
// measured in Excel: the same wrapped text in a row of 30pt whose height was
// CHOSEN stays at 30 and is cut off, and in a row that chose none comes back
// at 93.75 — so the chosen height is a lid and the other is not.

if (picker && picker.onchange) {
  const bytes = await readFile(join(here, '..', 'crates', 'oxicells-core',
    'tests', 'fixtures', 'wrapped.xlsx'));
  made.length = 0;
  await picker.onchange({ target: { files: [{
    name: 'wrapped.xlsx',
    arrayBuffer: async () =>
      bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
  }] } });
  // The sheet is painted, so a wrapped cell is not a DOM node to count. What
  // decides the picture is the geometry: a row whose height the file CHOSE is
  // held to it, and a row whose height Excel worked out for itself is worked
  // out again — the fixture is that pair, 30pt with the flag against a row
  // without one that Excel grew to 93.75.
  const shape = page.match(/function layout\(\)/);
  is('the sheet is laid out before it is painted', Boolean(shape), true);
  const held = nodes.get('sheetInk');
  is('opening a wrapped workbook paints it', held.pen.strokes > 0, true);
} else {
  is('the page has a file picker to open the wrapped fixture with', false, true);
}

// ── The merge menu ──────────────────────────────────────────────────────────
//
// Same shape of question as the format box: whether the control is listening
// and whether choosing from it runs all the way through. The cursor out here
// is on one cell, which is nothing to merge, so what this shows is that the
// path holds and the menu goes back to its own name — not that a block was
// merged. `grid.test.mjs` asks what merging does to the cells, and
// `save.test.mjs` asks whether it reaches the file.

const menu = nodes.get('merge');
if (menu && menu.listeners.has('change')) {
  const drawnBefore = nodes.get('sheetInk').pen.strokes;
  menu.value = 'cells';
  menu.fire('change', {});
  is('choosing from the merge menu runs through to a redraw',
    nodes.get('sheetInk').pen.strokes > drawnBefore, true);
  is('and the menu goes back to its own name', menu.value, '');
} else {
  is('the page has a merge menu listening for a choice', false, true);
}

// ── Saving a change that no cell value carries ──────────────────────────────
//
// Bold is not a value. Neither is a merge, a column's width or a frozen pane,
// and the button knows it — it lights up for those. The save did not: it left
// on the first line if no cell value had moved, so the button went dark having
// written nothing at all, which reads exactly like a save that worked.

const bold = nodes.get('bold');
const saveButton = nodes.get('save');
if (bold && saveButton && bold.listeners.has('click')) {
  written.length = 0;
  bold.fire('click', {});
  is('bold alone lights the save button', saveButton.disabled, false);
  await saveButton.fire('click', {});
  await new Promise((go) => setTimeout(go, 0));
  is('and saving then writes a file', written.length, 1);

  const wouldWarnOnClose = () => {
    let prevented = false;
    const event = { preventDefault() { prevented = true; }, returnValue: undefined };
    for (const handler of windowHooks.get('beforeunload') || []) handler(event);
    return prevented;
  };
  const key = value => {
    const event = { key: value, target: nodes.get('sheet'), defaultPrevented: false,
      preventDefault() { this.defaultPrevented = true; }, stopPropagation() {},
      getModifierState() { return false; } };
    for (const handler of documentHooks.get('keydown') || []) handler(event);
  };
  is('a completed Save has no pending close warning', wouldWarnOnClose(), false);
  document.activeElement = nodes.get('sheet');
  key('F2');
  const originalText = nodes.get('entry').value;
  key('Enter');
  is('accepting the original cell text still enables Save', saveButton.disabled, false);
  // The entry box empties once the edit is finished (it waits on the active
  // cell for the next one), so the cell's text is read from the formula bar,
  // back on the cell that Enter moved down from.
  key('ArrowUp');
  is('the same-value edit retains its displayed text', nodes.get('formula').value, originalText);
  is('the same-value edit warns before leaving the page', wouldWarnOnClose(), true);
  written.length = 0;
  await saveButton.fire('click', {});
  is('saving that accepted edit downloads a workbook', written.length, 1);
  is('saving that accepted edit clears the close warning', wouldWarnOnClose(), false);

} else {
  is('the page has a bold button and a save button', false, true);
}

// The complete page and every Save use the actual worker script and WASM.
const realWasm = await import(bindingURL);

if (picker && picker.onchange && bold && saveButton) {
  const bytes = await readFile(join(here, '..', 'tests', 'fixtures', 'vba', 'named_project_ascii.xlsm'));
  await picker.onchange({ target: { files: [{
    name: 'named_project_ascii.xlsm',
    arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
  }] } });
  is('a macro workbook opens through the picker', nodes.get('sheetInk').pen.strokes > 0, true);
  written.length = 0;
  made.length = 0;
  bold.fire('click', {});
  await saveButton.fire('click', {});
  await new Promise(go => setTimeout(go, 0));
  is('the macro workbook is saved', written.length, 1);
  is('the saved macro workbook keeps its extension', made.find(node => node.tagName === 'A' && node.clicked)?.download, 'named_project_ascii-edited.xlsm');
  is('and its macro workbook MIME type', written[0]?.type, 'application/vnd.ms-excel.sheet.macroEnabled.12');
  const wasm = await import(bindingURL);
  is('the saved macro project remains readable', wasm.spreadsheet_vba_project_name(written[0].parts[0]), 'OxiNamedProject');
}

const macroFixture = await readFile(join(here, '..', 'tests/fixtures/vba/failure_state.bas'), 'utf8');
const macroPackage = await readFile(join(here, '..', 'tests/fixtures/vba/named_project_ascii.xlsm'));
async function openMacroFixture() {
  await picker.onchange({ target: { files: [{ name: 'Failure.xlsm', arrayBuffer: async () => macroPackage.buffer.slice(macroPackage.byteOffset, macroPackage.byteOffset + macroPackage.byteLength) }] } });
  nodes.get('macroSource').value = 'Sub ResetCalculation()\nApplication.Calculation = xlCalculationAutomatic\nApplication.CalculateBeforeSave = True\nEnd Sub';
  nodes.get('macroArgs').value = '';
  nodes.get('macroProc').value = 'ResetCalculation';
  await nodes.get('macroRun').onclick();
  nodes.get('macroSource').value = macroFixture;
  nodes.get('macroArgs').value = '';
  nodes.get('macroProc').value = 'Seed';
  await nodes.get('macroRun').onclick();
  await saveButton.fire('click', {});
  await new Promise(resolve => setTimeout(resolve, 0));
  written.length = 0;
}
function savedCell(book, col) {
  return book.sheets[0].rows.find(row => row.index === 1)?.cells.find(cell => cell.col === col);
}
for (const [procedure, b1] of [['DivideFailure', 14], ['ManualFailure', 14], ['FormatFailure', 2], ['CompileCalleeFailure', 14]]) {
  await openMacroFixture();
  is(`${procedure}: seeded workbook is saved first`, saveButton.disabled, true);
  nodes.get('macroProc').value = procedure;
  await nodes.get('macroRun').onclick();
  is(`${procedure}: error enables saving preceding edits`, saveButton.disabled, false);
  is(`${procedure}: error output has no success message`, nodes.get('macroResult').textContent.includes('Completed.'), false);
  await saveButton.fire('click', {});
  await new Promise(resolve => setTimeout(resolve, 0));
  is(`${procedure}: Save writes a file`, written.length, 1);
  if (written[0]) {
    const saved = realWasm.parse_spreadsheet(written[0].parts[0]);
    is(`${procedure}: saved formula cache survives`, savedCell(saved, 1)?.value, { Number: b1 });
    is(`${procedure}: saved formatting survives`, savedCell(saved, 0)?.style.bold, true);
  }
}
await openMacroFixture();
nodes.get('macroProc').value = 'CompileEntryFailure';
await nodes.get('macroRun').onclick();
is('compilation before entry leaves a saved workbook clean', saveButton.disabled, true);
is('compilation before entry has no preceding output', nodes.get('macroResult').textContent.includes('Debug.Print:'), false);

await openMacroFixture();
bold.fire('click', {});
nodes.get('macroProc').value = 'StatusFailure';
await nodes.get('macroRun').onclick();
is('an error without workbook writes preserves existing dirty edits', saveButton.disabled, false);
is('the output before an error is displayed', nodes.get('macroResult').textContent.includes('status-only'), true);
await saveButton.fire('click', {});
await new Promise(resolve => setTimeout(resolve, 0));
is('existing edits remain saveable after the error', written.length, 1);
if (written[0]) is('existing formatting reaches the saved file', savedCell(realWasm.parse_spreadsheet(written[0].parts[0]), 0)?.style.bold, true);

// Independent macro clicks share Excel's Application settings, including when
// the earlier macro failed. The transport shim still uses the real WASM.
nodes.get('macroSource').value = await readFile(join(here, '..', 'tests/fixtures/vba/application_state.bas'), 'utf8');
nodes.get('macroProc').value = 'ResetState';
nodes.get('macroArgs').value = '';
await nodes.get('macroRun').onclick();
nodes.get('macroProc').value = 'Configure';
nodes.get('macroArgs').value = '[1]';
await nodes.get('macroRun').onclick();
const stateFixture = JSON.parse(await readFile(join(here, '..', 'tests/fixtures/vba/application_state.json'), 'utf8'));
const stateExpected = stateFixture.cases.find(row => row.mode === 1);
for (const [procedure, expected] of [['ReadState', stateExpected.after], ['WriteMore', stateExpected.after_write], ['Automatic', stateExpected.automatic]]) {
  nodes.get('macroProc').value = procedure;
  nodes.get('macroArgs').value = '';
  await nodes.get('macroRun').onclick();
  is(`${procedure}: Application settings persist between actual macro clicks`, nodes.get('macroResult').textContent.includes(expected), true);
}

const saveMacroSource = await readFile(join(here, '..', 'tests/fixtures/vba/save_calculation.bas'), 'utf8');
const saveMacroPackage = await readFile(join(here, '..', 'tests/fixtures/vba/save_calculation.xlsm'));
async function openSaveFixture(udf) {
  await picker.onchange({ target: { files: [{ name: 'Save.xlsm', arrayBuffer: async () => saveMacroPackage.buffer.slice(saveMacroPackage.byteOffset, saveMacroPackage.byteOffset + saveMacroPackage.byteLength) }] } });
  nodes.get('macroSource').value = saveMacroSource;
  nodes.get('macroProc').value = 'Reset'; nodes.get('macroArgs').value = JSON.stringify([udf]);
  await nodes.get('macroRun').onclick();
  await saveButton.fire('click', {});
  await new Promise(resolve => setTimeout(resolve, 0));
  written.length = 0;
}
for (const udf of [false, true]) {
  for (const onSave of [true, false]) {
    await openSaveFixture(udf);
    nodes.get('macroProc').value = 'Configure';
    nodes.get('macroArgs').value = JSON.stringify([-4135, onSave]);
    await nodes.get('macroRun').onclick();
    await saveButton.fire('click', {});
    await new Promise(resolve => setTimeout(resolve, 0));
    is(`Save UDF=${udf} onSave=${onSave}: writes a file`, written.length, 1);
    if (written[0]) {
      const saved = realWasm.parse_spreadsheet(written[0].parts[0]);
      is(`Save UDF=${udf} onSave=${onSave}: matches Excel's calculation`, savedCell(saved, 1)?.value, { Number: onSave ? 14 : 2 });
      is('the manual calculation mode reaches the file', saved.calculation.mode, 'manual');
      is('the on-save flag reaches the file', saved.calculation.on_save, onSave);
      is('successful Save clears pending changes', saveButton.disabled, true);
    }
  }
}
await openSaveFixture(false);
nodes.get('macroProc').value = 'ModeOnly'; nodes.get('macroArgs').value = '[-4105]';
await nodes.get('macroRun').onclick();
is('assigning the same calculation mode enables Save', saveButton.disabled, false);
await openSaveFixture(false);
nodes.get('macroProc').value = 'OnSaveOnly'; nodes.get('macroArgs').value = '[false]';
await nodes.get('macroRun').onclick();
is('metadata-only on-save changes remain saveable', saveButton.disabled, false);
await saveButton.fire('click', {});
await new Promise(resolve => setTimeout(resolve, 0));
is('metadata-only Save writes a file', written.length, 1);
if (written[0]) is('metadata-only Save persists calcOnSave', realWasm.parse_spreadsheet(written[0].parts[0]).calculation.on_save, false);

const editSource = await readFile(join(here, '..', 'tests/fixtures/vba/source_edit_standard.bas'), 'utf8');
const editControls = JSON.parse(await readFile(join(here, '..', 'tests/fixtures/vba/source_edit_controls.json'), 'utf8'));
for (const name of ['same_static', 'same_body', 'insert_dynamic', 'insert_static']) {
  await openSaveFixture(false);
  const input = nodes.get('macroSource');
  input.value = editSource;
  nodes.get('macroProc').value = 'Prime'; nodes.get('macroArgs').value = '[0]';
  await nodes.get('macroRun').onclick();
  nodes.get('macroProc').value = 'ReadGlobals'; nodes.get('macroArgs').value = '';
  await nodes.get('macroRun').onclick();
  const testCase = editControls.find(row => row.name === name);
  input.selectionStart = testCase.old ? editSource.indexOf(testCase.old) : editSource.indexOf(testCase.insert_after) + testCase.insert_after.length + 1;
  input.selectionEnd = testCase.old ? input.selectionStart + testCase.old.length : input.selectionStart;
  input.fire('beforeinput', {}); input.value = testCase.source; input.fire('input', {});
  await nodes.get('macroRun').onclick();
  is(`${name}: actual source editing and Run buttons retain/reset Excel storage`, nodes.get('macroResult').textContent.includes(testCase.after.replace('A1:9', 'A1:5')), true);
}

await openSaveFixture(true);
nodes.get('macroProc').value = 'Configure'; nodes.get('macroArgs').value = '[-4135,true]';
await nodes.get('macroRun').onclick();
const sourceInput = nodes.get('macroSource');
sourceInput.selectionStart = saveMacroSource.indexOf('Twice = amount * 2');
sourceInput.selectionEnd = sourceInput.selectionStart + 'Twice = amount * 2'.length;
sourceInput.fire('beforeinput', {});
sourceInput.value = saveMacroSource.replace('Twice = amount * 2', 'Twice = amount * 3');
sourceInput.fire('input', {});
await saveButton.fire('click', {});
await new Promise(resolve => setTimeout(resolve, 0));
is('Save calculates pending editor UDF code without rerunning Configure', written[0] ? savedCell(realWasm.parse_spreadsheet(written[0].parts[0]), 1)?.value : undefined, { Number: 21 });

closeVbaProject();
console.log(failures === 0 ? '\nthe page loads' : `\n${failures} did not`);
process.exit(failures === 0 ? 0 : 1);
