# Oxidocs — Office Editor for Word, Excel & PowerPoint

Open, **edit and save** `.docx`, `.xlsx` and `.pptx` in VS Code **without
losing their formatting**. Oxidocs lays out pages the way Microsoft Office
does, and when you save it writes back only what you changed: the rest of the
file is kept as it was. Everything runs locally in the editor's
webview. Nothing is uploaded, and there is no telemetry.

## What sets it apart

Most Office extensions for VS Code convert a document to HTML with a general
library, or render each slide to a picture with LibreOffice. That is fine for a
glance. It is not what the person who opens the file in Office will see, and a
file rebuilt from HTML on save loses what HTML cannot hold. Oxidocs is its own
engine (Rust + WebAssembly), measured page by page against Microsoft Office.

| | Typical HTML-based viewer | LibreOffice to images | **Oxidocs** |
|---|---|---|---|
| Layout | approximate (HTML flow) | LibreOffice's | **Office's, measured** |
| Edit and save | read-only, or the file is rebuilt | read-only | **only your edits are written** |
| Edits Word, Excel and PowerPoint | one or two, if any | none | **all three** |
| Excel formulas and VBA macros | — | — | **recalculated as you type; macros run** |
| Needs another program | no | LibreOffice | **no** |

- **Word:** a ribbon editor with paragraphs, tables, lists, styles, headers and
  footers, footnotes, comments, Track Changes and page setup, all saved into
  the file. Japanese typography is a first-class target: kinsoku, the
  document grid, ruby, vertical writing.
- **Excel:** a cell editor with formulas that recalculate as you type, VBA
  macros, formatting, merges, freeze panes, pivot tables, Solver and charts.
  Macro-enabled workbooks (`.xlsm`) open too, and keep their VBA project when
  saved.
  CSV and TSV open as a sheet and save back in their own encoding
  (UTF-8, Shift_JIS, UTF-16), delimiter and quoting.
- **PowerPoint:** a slide editor with new slides, text boxes, pictures, themes
  and transitions, and a full-screen slide show with a presenter view.
- **Next to your AI agent:** when Claude Code or any other agent writes the
  file, the tab redraws it in place (see below).

## Watch your agent work on Office files

1. Open the document in VS Code. It opens in an Oxidocs tab.
2. Ask your agent for the change. For example:
   - *"Add a row for consulting work to the price table in quote.docx and
     update the total."*
   - *"Turn notes.md into a 6-slide deck, deck.pptx."*
   - *"In budget.xlsx, add a sheet that sums each department by month."*
3. The agent writes the file with whatever it likes to use, such as
   python-docx, openpyxl, python-pptx or a document skill. The Oxidocs tab notices
   the new file on disk and redraws it in place.

If you have edits in the tab that are not saved yet, Oxidocs asks before it
reloads. It never silently throws your work away. When you save in the tab,
Oxidocs writes back only what you edited and keeps the rest of the file as it was.
Your changes and the agent's can therefore take turns on the same file.

### Let the agent check its own work

An agent can't see your VS Code tab. It can see an image of the page. The
[`oxidocs`](https://pypi.org/project/oxidocs/) Python package bundles the same
engine as a command:

```bash
pip install oxidocs
oxidocs docx-to-png --quiet --page 1 quote.docx page1.png
oxidocs pptx-to-png --quiet --page 3 deck.pptx slide3.png
oxidocs xlsx-to-png --quiet budget.xlsx sheet.png
oxidocs docx-to-pdf --quiet quote.docx quote.pdf
```

To make this a habit, add a note to your project's `CLAUDE.md` or
`AGENTS.md`:

```markdown
After changing a .docx, .pptx or .xlsx, render the pages you changed with
`oxidocs docx-to-png --quiet --page N file.docx out.png` (or pptx-to-png /
xlsx-to-png) and look at the image before saying the change is done.
```

Many AI document generators check their output by converting it with
LibreOffice. Oxidocs is scored against Microsoft Office itself, so what the agent
sees is close to what the person who opens the file in Word will see.

## How faithful is it?

Oxidocs is scored against Microsoft Office on blind sets of documents. The sets are
frozen before measurement, and their documents are never used as targets for
fixes.

| Blind set | Oxidocs mean SSIM vs Office | page/slide count matches |
|---|---|---|
| Word, English, 50 documents (2026-11-20) | 0.926 | 49 / 50 |
| Word, Japanese, 50 documents (2026-11-20) | 0.884 | 43 / 50 |
| PowerPoint, 48 decks (2026-08-20) | 0.953 | 48 / 48 |

The [Oxidocs README](https://gitlab.com/Ryujiyasu/oxi#readme) describes the method
and the corpora, and lists the other engines measured on the same sets.

Japanese typography is a first-class target. Oxidocs supports JIS X 4051 kinsoku
line breaking, the document grid, ruby, vertical writing, warichu and emphasis
marks.

## What it does today

- **Follows the file on disk.** When another program writes the file (an
  agent, a script, `git checkout`), the tab redraws it and keeps your place. If
  the tab has unsaved edits, Oxidocs asks first.
- **Renders** `.docx`, `.xlsx`, `.xlsm` and `.pptx` in a VS Code tab.
- **Presenter view for decks:** *Slide Show › Presenter View* (Alt+F5) shows
  the current and next slide, the speaker notes and a timer, and puts the
  slide alone in a separate window for the projector, or for sharing just
  that window in a video call.
- **CSV and TSV as a spreadsheet:** open a `.csv` or `.tsv` with
  **Oxidocs: Open as spreadsheet** (the table button on the editor's title bar,
  or right-click → *Open With…*). Edit it as a sheet, with formulas, and Ctrl+S
  writes it back as text in the encoding (UTF-8, UTF-8 with BOM, Shift_JIS,
  UTF-16), delimiter, line endings and quoting it had. Fields such as `007` or
  `1.50` stay exactly as written. Text files still open as text by default.
- **Exports PDF** from all three, edits included, through VS Code's save
  dialog:
  - Word: the **PDF** button, or *File › Export (PDF)*;
  - Excel: the **PDF** button, which lays out the sheets by their page setup;
  - PowerPoint: *File › Export › Export as PDF*, one page per slide.
- **Edits text in place:** Word paragraphs, Excel cells and PowerPoint text
  boxes.
- **Word documents:**
  - Enter and Backspace split and join paragraphs.
  - Selecting works as in Word: a double click selects a word, a triple click a
    paragraph, and Shift+click or Shift+arrow extends the selection. Deleting a
    selection works even when it runs into a table.
  - The ribbon shows the font, size and effects of the selected text.
  - The ribbon's formatting, tables, links, footnotes, comments, headers,
    footers, fields, and page size and margins are saved into the file.
  - Undo and redo work with Ctrl+Z / Ctrl+Y.
- **Fonts:** Word text is drawn with your machine's fonts. If you don't have a
  face (Calibri on a Mac, for instance), Oxidocs draws it with an open look-alike
  that it ships, and the layout keeps Word's own measured widths.
- **Saving:** save with **Ctrl+S** or *Save As…*. While there are unsaved
  edits, the tab shows the file as modified, and *Revert File* reloads it from
  disk. Saving changes only what you edited. Oxidocs rewrites the edited runs and
  cells inside the original package and keeps everything else as it was.
- **Spreadsheets and decks:** cell formatting, merges, column widths and frozen
  panes are saved into the workbook; new slides, text boxes, pictures, themes
  and transitions are saved into the deck.
- **First open:** large documents take a moment the first time. The engine and
  its font metric tables are a single WebAssembly module.

To open a file with VS Code's own editor instead, use
**Oxidocs: Reopen this file with VS Code's default editor**, or right-click the file
and choose *Open With…*

## Building from source

```bash
cd editors/vscode
npm run sync-web     # copies the WebAssembly build out of web/ into media/
npx @vscode/vsce package
```

`media/` is generated and never committed. It is a copy of the repository's
`web/` build, so the extension and the browser demo can't drift apart.

## License

The extension's own code is MIT OR Apache-2.0, matching Oxidocs' binding layer.
The WebAssembly engine it bundles is compiled from MPL-2.0 code (`LICENSE-MPL`;
source at https://github.com/Ryujiyasu/oxi), and the fonts inside it are
OFL-1.1 (`LICENSE-FONTS`). The package as a whole is
`(MIT OR Apache-2.0) AND MPL-2.0 AND OFL-1.1`.
