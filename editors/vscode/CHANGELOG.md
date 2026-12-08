# Changelog

## 0.9.23

- **PowerPoint text formatting is saved.** Bold, italic, underline, size,
  colour and alignment (left, centre, right and the new Justify) now go
  into the file, not only onto the screen. They apply to the selected
  characters, even part of a word; with only the caret, to the word it is
  in; with a shape selected, to all of its text. Each change is one undo
  step.
- **Shape fill in PowerPoint.** Home › Drawing sets a selected shape's fill
  colour, or no fill.
- **A right-click menu on the spreadsheet cells:** cut, copy, paste; insert
  and delete rows and columns; clear contents or formats; fill down and
  right; sort; filter; hide and unhide; row height, column width and
  AutoFit; comments, links and drop-down lists.
- **Sort and Filter in the spreadsheet.** Sort A→Z or Z→A by the cursor's
  column. Filter puts a button on each heading: sort by that column, or
  tick the values to show. Ctrl+Shift+L turns the filter on and off;
  Ctrl+D and Ctrl+R fill down and right.
- **Undo reaches the saved file.** Undoing a chart, pivot table or comment
  in a spreadsheet no longer brings it back when you save.

## 0.9.22

- **Move, resize and delete shapes in PowerPoint.** Click a shape, picture
  or text box to select it. Drag it to move it, or drag one of the eight
  handles to resize it: a corner keeps a picture's proportions, and Shift
  keeps any shape's. Arrow keys nudge the selection (Ctrl for a finer
  step), Delete removes it, and Esc leaves the text first and then the
  shape. Typing in a shape's text works as before. Each change is one undo
  step.
- **Reorder slides.** Drag a thumbnail to a new place, or press Ctrl+Up /
  Ctrl+Down in the thumbnail pane.
- **Pasted formulas move their references**, as in Excel. A formula copied
  one row down now becomes `=H2+I2`, not `=H1+I1` again; `$` references
  stay. A cut still moves formulas unchanged. Copied cells keep their
  formatting.
- **The fill handle no longer writes `==`** in front of a filled formula.
- **Word layout:** text boxes share their lines with inline pictures,
  table-style alignment applies to cells, nested VML groups are drawn, and
  fixes for line wrapping beside narrow floating tables and for brackets
  and ideographic spaces in table cells.

## 0.9.21

- **Typing Japanese over a spreadsheet cell.** With a Japanese, Chinese or
  Korean input method on, typing over a selected cell did nothing, or left
  the first letter unconverted. Only F2 or a double-click let it in. Now the
  composition starts in the cell, and the candidate window opens beside it.
  The Enter that confirms a conversion no longer finishes the cell.
- **Arrow keys finish a typed cell**, as in Excel. After typing over a cell,
  an arrow key used to move the caret inside it and leave it open, so a
  Ctrl+C after that copied nothing. F2 and a double-click still let arrows
  move through the text.
- **The formula bar clears with Delete.** It used to show the old content
  until the selection moved.
- **Word layout:**
  - Underlines stop at the end of a line's text. Trailing spaces are
    underlined only when the document asks for it.
  - In PDF export, Japanese underlines sit at Word's depth.
  - List numbers take the formatting of the paragraph's style.
  - Fixes for list markers on the line grid, character borders and table
    row borders.

## 0.9.20

- **PDF export from spreadsheets and slides.** Excel workbooks have a PDF
  button, and PowerPoint has File › Export › Export as PDF. Edits that are
  not saved yet are included, and VS Code asks where to save the PDF, as it
  already did for Word.
- **Highlighted text keeps its colour.** In Word documents, highlighted
  runs were drawn as black boxes. They are now drawn yellow, green, or
  whatever colour the document gives.
- **Word pages are sharp.** Pages are drawn at the screen's pixel density,
  and they are redrawn when the pane is resized. Before, a page opened in a
  narrow pane could stay blurry after the pane grew.
- **Word layout:**
  - Wavy cell borders are drawn at the height Word uses.
  - In table cells with vertical text, the text is centred on its full
    length.
  - A section's vertical alignment is honoured.
  - Under balanced character widths, symbols and the ideographic space get
    the right spacing on proportional-kana faces.

## 0.9.19

- **Macro-enabled workbooks (`.xlsm`) open in Oxidocs.** They used to open as
  binary files. They now open in the spreadsheet editor, like `.xlsx`, and get
  the workbook icon. Saving keeps the VBA project.
- **Word layout:** Japanese documents.
  - When the document's default language for Latin text is Japanese, Chinese
    or Korean, Word adds no extra space between Latin letters or digits and
    kana or kanji. Oxidocs now does the same.
  - Tabs in table cells of such documents advance, wrap and justify as in
    Word.

## 0.9.18

- **Typing over a spreadsheet cell keeps its first character.** If the first
  character was also a Ctrl shortcut key, the cell lost it: `B-PLo` went in
  as `PLo`, and `=SUM(…)` lost its `=`. The affected keys were
  a b f i u y z and - + = ; ! " # $ % & ~ `.
- **Word layout:** Japanese line-grid fixes.
  - Text-box table rows snap to the line grid.
  - A half-width run is followed by the right character spacing.
  - Ruby in table cells is placed correctly.
  - Text beside a floating table uses its side lane.

## 0.9.17

Spreadsheet fixes:
- **The grid goes on past the last written cell.** Scrolling and the arrow
  keys used to stop there. Now, as in Excel, the scrollbar always reaches a
  screen further. Nearing the end adds about another screen of rows and
  columns, and the arrow keys can step beyond it.
- **No gridlines through text that runs on, or inside merged cells.**
- **Sheets with gridlines turned off** (View › Gridlines unticked) now show
  none.
- **Selecting a block keeps the active cell's own fill.** It used to turn
  white.
- **Copying a formula cell puts its shown value on the clipboard**, as Excel
  does. Pasting back into the sheet still pastes the formula.
- **Larger workbooks recalculate as you type.** Before, a workbook of a few
  thousand formulas was refused. Where it is still too large, F9 recalculates.
- **The font box lists every common Office face** (游ゴシック,
  ＭＳ Ｐゴシック, メイリオ, BIZ UD, Calibri, Arial…). Clicking it no longer
  filters the list down to the current font.
- **Digits no longer overlap** where the stand-in font is wider than
  Excel's.

## 0.9.16

- **Slide shows fill the screen.** Starting a slide show turns on Zen Mode
  (the window goes full screen; the side bar, panel and status bar are
  hidden), and ending it with Esc or on the last slide puts the layout back.
  Before, the show only filled the editor tab.
- **Presenter view** (Slide Show › Presenter View, or Alt+F5), as in
  PowerPoint: the current slide, the next one, the speaker notes (A− / A+ to
  size them), the slide number, a timer you can pause or restart, and the
  clock. The audience sees only the slide, in a window of its own that opens
  beside the editor and moves to a separate window: drag it to the projector,
  or with one screen share just that window in Zoom or Teams. F or a double
  click there makes it full screen. Clicks and keys in either window drive
  both; closing either ends the show.
- **Slide transitions.** A deck's own transitions now play in the slide show
  and in the presenter view's audience window: Fade (also through black),
  Push, Wipe, Split, Cover, Uncover, Random Bars, Zoom, Dissolve and Cut,
  at the file's duration. PowerPoint 2010's newer effects play as the
  nearest of these (Pan as Push, Doors as Split, Vortex and the like as a
  fade). Slides set to advance after a time do so by themselves, and "On
  Mouse Click" off is honoured. The Transitions tab (画面切り替え) sets them:
  the effect, Effect Options, Duration, Apply to All, Preview, On Mouse
  Click and After. They are saved into the file and undone with Ctrl+Z.

## 0.9.15

- **CSV and TSV files open as a spreadsheet.** *Oxidocs: Open as spreadsheet*
  (title bar button, Explorer right-click, or *Open With…*) shows a `.csv` /
  `.tsv` as a sheet. Saving writes text again, in the file's own encoding
  (UTF-8, UTF-8 with BOM, Shift_JIS, UTF-16), delimiter, line endings and
  quoting; formulas are saved as their results, as Excel does. Only fields
  that read back unchanged become numbers, so `007` and `1.50` are kept.
  Text files still open in the text editor by default.
- **Workbooks written without cell references** (the Marketplace's own
  report, for one) no longer draw every column on top of each other in
  column A, and their ISO dates (`t="d"`) read as dates.

PowerPoint decks get the editing they were missing:
- **New Slide** on Home and Insert, and Ctrl+M: after the current slide, on
  its layout (Title and Content after a title slide), with the layout's
  empty placeholders ready to type into.
- **Slides menu** on the thumbnails (right-click): Cut, Copy, Paste, New,
  Duplicate and Delete, also as Ctrl+X/C/V, Ctrl+D and Delete. Slides paste
  between decks opened in the same tab session. Text copy and paste inside a
  text box is unchanged.
- **Insert › Text Box**: click or drag on the slide and type.
- **Insert › Picture**: from a file, by pasting, or by dropping an image on
  the slide; placed at its own size, shrunk to fit and centred.
- **Design › Themes and Variants**: Office's colour schemes and font pairs.
  Only the theme part of the file changes.
- Every one of these marks the file modified, is saved with Ctrl+S, and is
  undone with Ctrl+Z.

Spreadsheets:
- **Pivot tables, Solver and charts** in the Excel editor: insert a pivot
  table or a chart from the selection, refresh pivots, run the sheet's
  Solver model. Charts in the workbook are now drawn on the grid.

Word documents:
- **Vertical text** (縦書き), such as a table cell's label, can be clicked,
  typed into and selected. Before, a click below its first character landed
  in the next cell.

## 0.9.14

Word documents get much more of Word's editing:
- **Lists and indents.** The Bullets, Numbering and Increase / Decrease
  Indent buttons work (before, they did nothing). Tab and Shift+Tab at the
  start of a list item change its level.
- **Word's keys.** Home / End, Ctrl+←/→ by word, Ctrl+Home / End, Ctrl+A,
  Ctrl+E/L/R/J to align, Shift+Enter for a line break and Ctrl+Enter for a
  page break; on macOS, ⌘ and ⌥ with the arrows. Tab moves between table
  cells. Keys pressed while the pages are laid out again are no longer lost.
- **Paste and selection.** Text of several lines pastes as paragraphs
  (before, nothing was pasted). A selection can run over several pages.
- **Tables.** A Table Layout tab appears while the caret is in a table:
  insert rows and columns above, below, left or right, delete rows, columns
  or the table, and merge cells. Right-click for Cut, Copy, Paste and the
  table commands.
- **Track Changes.** The Review tab's Track Changes button records typing,
  deleting and Enter as revisions; Accept, Reject, Accept All, Reject All,
  Previous and Next work.
- **Styles and formatting.** The Styles gallery lists the document's styles
  and Word's built-in Normal, Heading 1–3 and Title, drawn in their own look;
  headings now take in new and Japanese documents. Superscript, subscript
  and Clear All Formatting buttons; strikethrough is saved correctly.
  Spacing before and after a paragraph is in the line-spacing menu and on the
  Layout tab. Ctrl+Shift+= / Ctrl+= for superscript / subscript,
  Ctrl+Alt+1/2/3 for headings, Ctrl+Shift+N for Normal.

Japanese lines are squeezed and justified closer to Word, so more pages break
where Word breaks them.

Excel workbooks: every cell of a shared formula (Excel's way of saving one
formula filled down a column) is read, recalculated and saved; before, only
the first cell of each group kept its formula. Cell text stops at the next
filled cell, and the inspector panel stays hidden unless asked for.

## 0.9.13

Excel workbooks open in the spreadsheet editor. Its ribbon buttons (bold,
fill, borders, number formats, merge, insert and delete rows and columns,
freeze panes, find, VBA macros) now work. Ctrl / ⌘ + S saves through VS Code, and the tab shows as
modified once a cell changes. Before, the Excel ribbon was a placeholder and
its buttons did nothing.

Word documents:
- Mail merge (Mailings › Mail Merge): open a CSV or Excel list of recipients,
  insert its fields where the caret is, preview each record, and save the
  merge as one .docx, a PDF to print, or a .zip with a file per record.
- Find and replace (Ctrl+F, Ctrl+H).
- Ctrl+click (⌘+click) a link to open it, as in Word.
- PDF export and the mail-merge results are saved through VS Code's save
  dialog.
- A blank table cell can be clicked into and typed in.
- Insert pictures (Insert › Picture), and show the document's comments
  beside the page: reply, resolve and delete them.
- On a touch screen, pinch to zoom the pages and double-tap to fit them to
  the pane.

In a numbered or bulleted list, the caret no longer lands on
the list number. Backspace in an empty item removes it again. Tables split
across pages draw their outer borders on the break, each side keeps its own
line style, and two cells that share an edge draw one rule. Identical
paragraph borders in headers and footers merge into one box, and text boxes
break at their own edge.

.docx, .xlsx and .pptx files get Oxidocs icons in the Explorer. A file icon
theme that has its own icon for a type still wins: under Seti, only .pptx
changes.

The extension and the .wasm it ships declare their licences as
"(MIT OR Apache-2.0) AND MPL-2.0 AND OFL-1.1", and the MPL text ships with
them.

## 0.9.12

Zoom in Word documents works when the editor pane is narrow (split beside an
agent, for instance): the page opens fitted to the pane and then follows the
zoom slider and buttons. Ctrl / ⌘ + wheel and a trackpad pinch zoom the pages,
and the view re-renders once the zoom comes to rest, keeping your place. The
Marketplace page now calls the extension Oxidocs.

## 0.9.11

Japanese text in a font the machine does not have (drawn in Oxi's stand-in
faces) now keeps its letters in place. In ＭＳ ゴシック / ＭＳ 明朝, Latin
letters sit inside their half-width cells instead of touching. In 游ゴシック,
メイリオ, 游明朝, ＭＳ Ｐゴシック and ＭＳ Ｐ明朝, Latin text is proportional, no
longer typewriter-like with a gap after each word («Wi ndows»). In ＭＳ Ｐゴシック
and ＭＳ Ｐ明朝, kana and marks such as 「（」「・」 are as narrow as those fonts
set them, no longer running into the next character. Word documents also lay
out Japanese closer to Word: punctuation squeezed in table cells, lines
justified across every gap, and vertical text. PowerPoint line spacing is
kept in whole percent, as PowerPoint does.

Text in a Latin font Oxidocs has no measurements for (Inter, for one) is now
drawn in Carlito, the face whose widths it was laid out with, so words keep
their spaces and closing marks no longer land on the letter before them.
Excel sheet tabs stay on one line: a long sheet name is cut with an ellipsis
and shown in full as the tooltip.

The extension is now called Oxidocs.

## 0.9.10

Word documents: Up and Down move the caret a line at a time, keeping its
column, and Shift+Up and Shift+Down select line by line (before, only Left
and Right moved the caret). Pages on a character grid break lines closer to
Word. Excel: compact pivot tables draw their expand buttons.

## 0.9.9

PowerPoint decks: tables are drawn in the editor (before, a slide's table
was missing there while exports showed it), and oval and rounded callouts
are drawn with their shape instead of as rectangles.

## 0.9.8

The tab follows the file on disk. When another program writes it (Claude
Code or another AI agent, a script, `git checkout`), the document is drawn
again in place, on the same page, slide or sheet. If the tab has edits that
are not saved, Oxi asks before it reloads. The README now starts with this
way of working, including how an agent can render pages to check its own
work.

## 0.9.7

Word documents: a selection that runs from body text into a table, or from
one cell to another, is deleted with Backspace or Delete. The text it covers
goes and the table keeps its rows and cells (before, nothing was deleted).

The font and size boxes and the Bold, Italic, Underline and Strikethrough
buttons follow the selected text, as in Word: a button is down when all of
it has that effect, and a box is blank when the text mixes fonts or sizes.
A size that is not on the list (26 pt, say) is shown as it is.

## 0.9.6

Word documents: the Layout tab's Size (A4, Letter) and Margins (Normal,
Narrow) buttons work. They change the page setup of the section the cursor
is in, as Word's galleries do, and Undo takes them back. In Japanese,
Normal is Word's Japanese default (35 mm top, 30 mm elsewhere).

Spreadsheets and decks take the colours people know these formats by (green
for workbooks, orange-red for decks) on the same neutral grays as the Word
editor, and the PowerPoint ribbon's tabs, groups and button tips are in
Japanese when the editor is. An empty cell that still has formatting no
longer reads "Empty".

## 0.9.5

Word documents open in Oxi's Word editor, which edits through the document
model: Enter splits a paragraph, Backspace at the start of one joins it to the
one before, and bold, italic, font, size,
colour, alignment, tables, links, footnotes, comments, headers, footers and
fields are saved into the file. Text is drawn with the machine's own fonts,
read by the extension and handed to the page in the same window; a face the
machine does not have is drawn in the open face Oxi ships for it (Carlito for
Calibri, Liberation for Arial and Times New Roman, OxiMincho and OxiGothic
for Japanese faces), and the layout keeps Word's measured widths either way.
Output › Oxi lists which file each face came from, or that it was drawn with
a stand-in.

Backspace at the start of a numbered paragraph takes the number off first and
leaves the text where it stood, as Word does. Undo and redo work in Word
documents: Ctrl+Z, Ctrl+Y, the Edit menu and the buttons in the title bar.
Typing is undone a run at a time, and undoing back to what was saved shows
the file as unmodified again.

Selecting text works as in Word: a double click selects a word (Japanese is
cut into words too), a triple click the paragraph, and shift-click or
Shift+Left/Right extends the selection; Backspace or Delete removes it, and a
paragraph selected whole goes with its mark. A click puts the caret at the
nearer edge of the character instead of always after it.

## 0.9.4

In a narrow pane the slide list and the slide shrink to fit, instead of the
slide being cut off. Word layout fixes: no extra space above the second line
of a paragraph, text in vertical headers and footers is drawn, letter spacing
on a document grid is spread per letter in Latin text, and private-use
characters take one em in Japanese fonts.

## 0.9.3

Table cells in Word documents can be edited and saved; the cell's other runs
keep their formatting. Only text that the save can put back exactly where it
was typed takes editing — it shows on hover — and the rest (headers, text
boxes) is read-only, where before an edit could land in the wrong paragraph.
A Word document with a tab inside a run no longer loses text on save. In a
narrow pane the ribbon scrolls sideways instead of squeezing, and a wide page
starts at the left edge instead of being cut off.

## 0.9.2

The spreadsheet selection and the slide list use Oxi's own colours instead of
the Excel and PowerPoint brand colours.

## 0.9.1

Edits are saved. Text edited in Word paragraphs, Excel cells and PowerPoint
text boxes is written back to the file with Ctrl+S or Save As; the tab shows
unsaved edits, and Revert File reloads the file from disk. The extension is now
named an editor.

## 0.9.0

First release. Opens `.docx`, `.xlsx` and `.pptx` in a VS Code tab, rendered by
Oxi 0.9.0, the same WebAssembly build that powers the browser demo.

Read-only: the document is rendered, not saved back.
