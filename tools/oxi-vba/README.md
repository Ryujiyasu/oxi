# oxi-vba — run Excel VBA macros without Excel

`oxi-vba` runs the VBA macros of an `.xlsm` (or a `.bas` file against any
workbook) from the command line, with no Microsoft Office installed. It drives
the same WebAssembly engine as Oxi's browser editor — the VBA parser, compiler
and runtime of `crates/oxivba-core` and the Excel object model of
`crates/oxidocs-wasm` — so a macro behaves here as it does in the browser.

## Build the engine

```bash
cd crates/oxidocs-wasm
wasm-pack build --target web --release -- --features suite
cp pkg/oxidocs_wasm.js pkg/oxidocs_wasm_bg.wasm ../../web/
```

`oxi-vba` looks for the engine in `$OXI_WASM_DIR`, else in the repository's
`web/`, or in the folder given with `--wasm DIR`. It needs Node.js 20 or later.

## Use

```bash
# The procedures of the workbook's VBA project
node tools/oxi-vba/oxi-vba.mjs list book.xlsm

# Run one; Debug.Print and MsgBox go to the terminal
node tools/oxi-vba/oxi-vba.mjs run book.xlsm Module1.Main

# Save the workbook as the macro left it
node tools/oxi-vba/oxi-vba.mjs run book.xlsm Module1.Main --out after.xlsm

# Run a .bas file against a workbook without a project of its own
node tools/oxi-vba/oxi-vba.mjs run book.xlsx Main --source tools/oxi-vba/examples/sum.bas --out after.xlsx
```

With the example on a blank workbook:

```text
合計 = 150 / 式 = 150
[MsgBox] 完了しました
saved after.xlsx
```

Options of `run`:

| Option | Meaning |
|---|---|
| `--source FILE.bas` | run this source instead of the workbook's project; a saved workbook keeps its own project |
| `--args JSON` | the procedure's arguments, a JSON array such as `[42, "text", true]` |
| `--out FILE` | save the workbook after the macro |
| `--sheet N` | the active sheet, counted from 0 |
| `--code-page 932\|1252` | the Windows character set that the macro sees (932 is Japanese Shift JIS) |
| `--json` | print the whole result of the run as JSON |

The exit status is 0 when the macro ends without an error, 1 when it stops on a
VBA error (the error is printed), and 2 for a usage error.

## Limits

The runtime interprets VBA through Oxi's own APIs. It does not run Microsoft
Office, and it has no Windows COM, no calls into native libraries
(`Declare`), no network and no access to the real file system. Which parts of the object model are supported, and which
are not yet, is the same as in the browser editor; see the main README.
