#!/usr/bin/env node
// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

// Run the VBA macros of an Excel workbook without Excel, from the command line.
// It drives the same WebAssembly engine as the browser editor (oxidocs-wasm,
// built with `--features suite`), so a macro behaves here as it does there.

import { readFileSync, writeFileSync, existsSync } from 'node:fs';
import { pathToFileURL, fileURLToPath } from 'node:url';
import path from 'node:path';

const USAGE = `usage:
  oxi-vba list BOOK                      list the procedures of the workbook's VBA project
  oxi-vba run BOOK PROCEDURE [options]   run a procedure

options of run:
  --source FILE.bas    run this VBA source instead of the workbook's own project
                       (the saved workbook keeps its own project)
  --args JSON          arguments as a JSON array, e.g. '[42, "text", true]'
  --out FILE           save the workbook after the macro to FILE (.xlsx or .xlsm)
  --sheet N            the active sheet, counted from 0 (default 0)
  --code-page 932|1252 the Windows character set the macro sees (default: none)
  --json               print the whole result as JSON

common options:
  --wasm DIR           folder holding oxidocs_wasm.js and oxidocs_wasm_bg.wasm
                       (default: $OXI_WASM_DIR, else the repository's web/)`;

function fail(message, code = 2) {
    process.stderr.write(`${message}\n`);
    process.exit(code);
}

function parseArgs(argv) {
    const positional = [];
    const options = {};
    const takesValue = new Set(['source', 'args', 'out', 'sheet', 'code-page', 'wasm']);
    for (let i = 0; i < argv.length; i++) {
        const arg = argv[i];
        if (arg === '-h' || arg === '--help') { options.help = true; continue; }
        if (arg.startsWith('--')) {
            const name = arg.slice(2);
            if (takesValue.has(name)) {
                if (i + 1 >= argv.length) fail(`--${name} needs a value`);
                options[name] = argv[++i];
            } else if (name === 'json') {
                options.json = true;
            } else {
                fail(`unknown option --${name}\n\n${USAGE}`);
            }
        } else {
            positional.push(arg);
        }
    }
    return { positional, options };
}

async function loadEngine(dir) {
    const here = path.dirname(fileURLToPath(import.meta.url));
    const wasmDir = dir ?? process.env.OXI_WASM_DIR ?? path.resolve(here, '../../web');
    const glue = path.join(wasmDir, 'oxidocs_wasm.js');
    const binary = path.join(wasmDir, 'oxidocs_wasm_bg.wasm');
    if (!existsSync(glue) || !existsSync(binary)) {
        fail(`no engine in ${wasmDir}: build crates/oxidocs-wasm with --features suite (see README.md)`);
    }
    const engine = await import(pathToFileURL(glue).href);
    await engine.default({ module_or_path: readFileSync(binary) });
    if (typeof engine.SpreadsheetVbaSession !== 'function') {
        fail(`the engine in ${wasmDir} has no VBA: build it with --features suite`);
    }
    return engine;
}

// The VBA error the engine reports, as one line.
function describeError(error) {
    if (!error) return '';
    if (typeof error === 'string') return error;
    const number = error.number != null ? ` ${error.number}` : '';
    return `VBA error${number}: ${error.message ?? JSON.stringify(error)}`;
}

function list(engine, bytes) {
    const source = engine.spreadsheet_vba_source(bytes) || '';
    if (!source.trim()) {
        console.log('(the workbook holds no VBA project)');
        return;
    }
    for (const p of engine.list_spreadsheet_vba_project_procedures(source, bytes)) {
        const params = p.parameter_count === p.required_parameter_count
            ? `${p.parameter_count}` : `${p.required_parameter_count}-${p.parameter_count}`;
        console.log(`${p.name}\t${p.visibility} ${p.kind}\tparameters ${params}`);
    }
}

function run(engine, bytes, book, procedure, options) {
    const ownSource = engine.spreadsheet_vba_source(bytes) || '';
    const source = options.source ? readFileSync(options.source, 'utf8') : ownSource;
    if (!source.trim()) fail('the workbook holds no VBA project; give one with --source FILE.bas');
    let args = [];
    if (options.args) {
        try { args = JSON.parse(options.args); } catch { fail('--args is not valid JSON'); }
        if (!Array.isArray(args)) fail('--args must be a JSON array');
    }
    const sheet = options.sheet ? Number.parseInt(options.sheet, 10) : 0;
    const runtime = {};
    if (options['code-page']) {
        const cp = Number.parseInt(options['code-page'], 10);
        if (![932, 1252].includes(cp)) fail('--code-page must be 932 or 1252');
        runtime.hostAnsiCodePage = cp;
    }

    const session = new engine.SpreadsheetVbaSession();
    const workbook = engine.parse_spreadsheet(bytes);
    runtime.documentModules = session.document_modules(bytes);
    runtime.fileContext = { packageBytes: bytes };
    runtime.projectName = engine.spreadsheet_vba_project_name(bytes);
    const fileName = path.basename(book);

    const execution = session.run(workbook, source, procedure, args, sheet, fileName, runtime);

    if (options.json) {
        console.log(JSON.stringify(execution, null, 2));
    } else {
        for (const line of execution.debug_output ?? []) console.log(line);
        for (const message of execution.messages ?? []) console.log(`[MsgBox] ${message.prompt}`);
        if (execution.result != null && execution.result.type !== 'empty') {
            console.log(`[result] ${JSON.stringify(execution.result)}`);
        }
    }

    if (options.out && !execution.error) {
        // Let the engine finish what a save does (recalculation, the project's state),
        // then write the workbook over the original package.
        const prepared = session.prepare_save(execution.workbook, ownSource, execution.active_sheet ?? sheet,
            fileName, { ...runtime, downloadPackage: false });
        if (prepared.error) fail(describeError(prepared.error), 1);
        const saved = engine.edit_xlsx_from_workbook(bytes, prepared.workbook ?? execution.workbook);
        writeFileSync(options.out, saved);
        process.stderr.write(`saved ${options.out}\n`);
    }

    if (execution.error) fail(describeError(execution.error), 1);
}

const { positional, options } = parseArgs(process.argv.slice(2));
const [command, book, procedure] = positional;
if (options.help || !command) { console.log(USAGE); process.exit(command || options.help ? 0 : 2); }
if (!['list', 'run'].includes(command)) fail(`unknown command ${command}\n\n${USAGE}`);
if (!book) fail(`${command} needs a workbook\n\n${USAGE}`);
if (command === 'run' && !procedure) fail(`run needs a procedure name\n\n${USAGE}`);

const engine = await loadEngine(options.wasm);
const bytes = new Uint8Array(readFileSync(book));
if (command === 'list') list(engine, bytes);
else run(engine, bytes, book, procedure, options);
