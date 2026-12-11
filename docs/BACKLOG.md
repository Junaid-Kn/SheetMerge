# SheetMerge backlog

Every `## ` heading below is one GitHub issue. `scripts/create-issues.js` creates
them (it skips titles that already exist). Labels go on the `Labels:` line.

Priorities: **P1** blocks trusting the merge or shipping to non-technical users,
**P2** important, **P3** nice to have. `competitor-gap` marks things that paid
tools already do (see "Competitors" at the end).

---

## Columns inserted, deleted or moved: merge them instead of skipping the sheet
Labels: feature, engine, P1, competitor-gap

Today `columnsShifted` in `src/engine/compare.js` detects a column change and the
whole sheet is left as in your copy ("skipped"). Adding one column is one of the
most common edits people make, so this silently drops every other change on that sheet.

- Align columns the way rows are aligned (`align.js`): header text first, then
  column contents.
- Move column references in formulas, ranges, tables, validation, conditional
  formatting, charts and names (a column version of `RowMap`).
- Show "They inserted column D" as one item, like inserted rows.

Seen in: Synkronizer, DiffEngineX, Microsoft Spreadsheet Compare.

## Let the user choose the key column(s) that identify a row
Labels: feature, engine, app, P1, competitor-gap

Rows are matched by content, and an ID column is only used if it happens to be the
**first** column and nearly unique (`uniqueFirstColumn` in `align.js`). Lists keyed
by a column other than A, or by two columns (e.g. Region + Month), match poorly.

- Detect candidate key columns in any position.
- Let the user pick key column(s) per sheet in the review screen and re-compare.
- With a key, re-sorted rows should merge correctly (see the re-sort issue).

Seen in: Ablebits Compare Sheets ("By key columns"), Synkronizer (database mode).

## Re-sorted rows: match them by key instead of showing delete + add
Labels: feature, engine, P2

If one person sorted the list, rows show up as deleted and re-added and the app
only warns ("rows seem to have been re-sorted"). With a key column (see the key
column issue), rows can be matched regardless of order, keeping your order.

## Bring over formatting changes (fill, font, borders, number format)
Labels: feature, engine, P1, competitor-gap

Formatting-only edits in their copy are ignored. Detect differences in a cell's
style (`s` attribute → `cellXfs`), show them as their own kind of item
("Formatting changed: bold, yellow fill"), and copy the style across, adding
fonts/fills/borders/xf entries to your `styles.xml` as needed (extend the
`Styles` class in `apply.js`).

Seen in: Ablebits (values, formulas and formatting), xlCompare, Spreadsheet Compare.

## Add sheets that exist only in their copy
Labels: feature, engine, P1

Today: a warning says the sheet "will NOT be added". Offer "Add sheet" as an item.
Copying a sheet means copying its part, rels, drawings, tables (renaming table
names that clash), comments, content types and workbook.xml entries, and checking
the shared/inline string handling.

## Detect renamed sheets
Labels: feature, engine, P2

Sheets are matched by name only (case-insensitive). If they renamed "Sales" to
"Sales 2026", their whole sheet is ignored and a "only in their copy" warning is
shown. Match sheets by content similarity when names differ, show "They renamed
the sheet" as an item, and update formulas that refer to it.

## Sheets deleted by them are silently kept
Labels: feature, engine, P2

A sheet that exists in your copy and the original but not in theirs is kept with
no message. In three-way mode, show "They deleted this sheet" as a decision.

## Merge defined names (named ranges) they added or changed
Labels: feature, engine, P2, competitor-gap

Their new or edited names are not merged. Formulas that use a new name are blocked
with "your copy does not have" it. Compare `definedName` entries (with scope) and
offer them as items; copying a name would unblock those formulas.

Seen in: xlCompare (merges names), Spreadsheet Compare (reports names).

## Compare and merge VBA macros (module by module)
Labels: feature, engine, P2, competitor-gap

`xl/vbaProject.bin` is kept from your copy; a warning now says when theirs differ.
Read the VBA project (an OLE compound file with compressed module streams), diff
module source text, and at minimum show the differences. Merging means rewriting
the compound file and dropping the p-code cache (`_VBA_PROJECT` / performance
cache) so Excel recompiles; needs careful testing in real Excel.

Seen in: xlCompare, DiffEngineX, Spreadsheet Compare.

## Merge cell comments and notes (including threaded comments)
Labels: feature, engine, P2, competitor-gap

Comments are moved with rows, but their new or edited comments are not compared
or merged. Compare `comments*.xml` / `threadedComments*.xml` (+ persons part) and
the VML shapes, and offer them as items.

Seen in: DiffEngineX (compares comments).

## Merge hyperlinks, data validation and conditional formatting they added
Labels: feature, engine, P2

These are moved with rows in your copy but their additions/changes are not
brought over. Compare `hyperlinks`, `dataValidations` and `conditionalFormatting`
(also the x14 extLst variants) and offer changes as items.

## Merge column widths, row heights, hidden rows/columns, freeze panes
Labels: feature, engine, P3

Layout changes in their copy are ignored. Show and merge them (low risk, `cols`,
`row/@ht`, `@hidden`, `sheetView/pane`).

## Report chart changes (and optionally take their chart)
Labels: feature, engine, P3

Chart edits in their copy are ignored without a message. At least list "Chart
'Sales' changed" so users know to copy it by hand; later allow taking their chart part.

## Side-by-side grid view of the two copies with highlighted differences
Labels: feature, app, P1, competitor-gap

The review screen lists differences as cards, which loses context ("what row is
this?"). Add a grid view of both copies (virtualised for big sheets), scrolled in
sync, with changed cells highlighted and clickable to decide.

Seen in: Spreadsheet Compare, xlCompare, Synkronizer.

## Export a difference report (Excel / HTML / CSV)
Labels: feature, app, engine, P2, competitor-gap

Users need to send "what changed" to someone or keep it for audit. Export the list
of differences (sheet, cell, original, yours, theirs, decision) as .xlsx, .csv and a
printable HTML page. Also offer it after saving ("what was merged").

Seen in: Spreadsheet Compare, DiffEngineX (report workbooks), xlCompare, Synkronizer.

## Compare-only mode (diff without merging)
Labels: feature, app, P2, competitor-gap

Many people just want to see differences between two versions. Allow comparing
without the "decide everything" requirement and without saving a merge.

## Ignore options: case, spaces, number tolerance, formulas vs values
Labels: feature, engine, P2, competitor-gap

Add per-comparison options:
- ignore case in text, ignore leading/trailing spaces,
- treat numbers equal within a tolerance (e.g. 0.005) or after rounding,
- compare formulas only / values only,
- ignore hidden rows and columns.
Hook into `normalValue` / `key` in `compare.js`.

Seen in: DiffEngineX (ignore small numerical differences), xlCompare (ignore
values in formula cells, ignore hidden rows/columns).

## Show values formatted like Excel (%, currency, decimals, dates)
Labels: bug, app, engine, P2

`display` in `compare.js` shows raw numbers: 15% appears as `0.15`, `$1,200.00` as
`1200`. Users can't recognise their data. Implement a number-format renderer for
common formats (percent, fixed decimals, thousands separators, currency, dates,
times, text `@`), falling back to the raw value.

## Dates in January and February 1900 show one day early
Labels: bug, engine, P3

`excelDate` uses an 1899-12-30 epoch, which is right from 1900-03-01 onwards but
one day off before that (Excel's 1900 leap-year quirk). Serial 1 shows as
1899-12-31 instead of 1900-01-01. Handle serials < 61.

## Highlight what changed inside long text values
Labels: feature, app, P3

For text cells, mark the changed characters/words between yours and theirs
(e.g. a comment column where one word changed).

## Show the computed value next to formulas
Labels: feature, app, P3

Formula cells show only `=SUM(G2:G8)`. Show the cached value too (e.g. `= 700.5`)
so users can judge which is right.

## Keyboard navigation: next/previous undecided difference, shortcuts for Keep/Take
Labels: feature, app, ux, P2, competitor-gap

Add N/P (or F8/Shift+F8) to jump between undecided items, M/T to choose, Ctrl+S to
save, Ctrl+O to open. Synkronizer-style "go to next difference".

## Undo / redo decisions
Labels: feature, app, ux, P2

"Keep all of mine on this sheet" overwrites every earlier decision on the sheet
with no way back. Add undo/redo for decisions (Ctrl+Z / Ctrl+Y).

## Search and filter differences
Labels: feature, app, ux, P3

Filter by type (changed by them, conflicts, added rows, deleted rows), by column,
and search by text or cell address.

## Save and resume a review session
Labels: feature, app, P3

Big merges take time. Save decisions to a small file (with file hashes) and resume
later; warn if the files changed since.

## Preview the merged result before saving
Labels: feature, app, P3

Show a read-only preview (or summary per sheet: rows added/removed, cells
changed) of what the merged file will contain before writing it.

## "Take their whole sheet" / "keep my whole sheet" in one click
Labels: feature, app, engine, P3

Per-sheet buttons only set item decisions. Offer replacing the entire sheet with
theirs (including layout and formatting), which also helps with sheets the engine
skips.

## Merge more than two copies at once (several people's copies)
Labels: feature, engine, app, P2

A common case: one file sent to five people, five copies come back. Support N
copies against the original: changes no one disputes are applied, conflicts are
shown with each person's value.

## Command-line interface (compare / merge / report) with exit codes
Labels: feature, engine, P2, competitor-gap

`sheetmerge compare a.xlsx b.xlsx [--base o.xlsx] [--report out.html]` and
`sheetmerge merge ... --take theirs|mine --out merged.xlsx`, exit code 0 = same,
1 = differences, 2 = error. Lets IT automate and enables Git integration.

Seen in: xlCompare, Synkronizer (command-line tool).

## Git integration: diff driver and merge tool
Labels: feature, P3, competitor-gap

Document and ship `git diff` support (textconv to a readable cell listing) and a
`git mergetool` entry that opens SheetMerge with BASE/LOCAL/REMOTE.

Seen in: xlCompare (external diff viewer for Git/SVN), xlgit.

## Open files from Explorer: "Compare with SheetMerge" and command-line paths
Labels: feature, app, installer, P2

`main.js` ignores command-line arguments, so no "Open with" or Explorer context
menu is possible. Accept file paths on the command line and from second instances
(`second-instance` event), and add an optional Explorer context-menu entry in the
installer.

## Drop several files at once onto the window
Labels: feature, app, ux, P3

Dropping two or three files anywhere on the window should fill the slots (guess
the original by oldest modified time, let the user swap). Today only one file per
box, and drops outside boxes are ignored.

## Swap "your copy" and "their copy"
Labels: feature, app, ux, P3

A swap button on the first screen, since the merged file is built from "your copy"
and people pick them the wrong way round.

## Recent files and remembered folders
Labels: feature, app, ux, P3

Open dialogs always start in the default folder. Remember the last folder and the
last few comparisons.

## Progress bar and a Cancel button for long compares and saves
Labels: feature, app, ux, P2

Big files show only "Comparing…" for many seconds with no progress or way to stop.
Report progress from the worker (sheets/rows processed) and allow cancelling
(terminate and restart the worker).

## Support .xlsb (binary) workbooks
Labels: feature, engine, P3

Many large corporate workbooks are .xlsb. Today they are rejected with a message.
Reading needs a BIFF12 parser; writing in place is much harder. Consider compare-only
first.

## Compare CSV files
Labels: feature, engine, P3, competitor-gap

CSV comparison with the same row alignment and key column support; merging writes
CSV. Seen in: xlCompare, DiffEngineX.

## Open password-protected (encrypted) workbooks
Labels: feature, engine, P3, competitor-gap

Encrypted .xlsx files are compound files and are rejected as "old .xls or password
protected". Ask for the password, decrypt (Agile encryption, AES), and re-encrypt
the merged file with the same password.

Seen in: Spreadsheet Compare / Inquire (workbook passwords list).

## Warn about volatile and text-based references (INDIRECT, OFFSET, NOW, RAND)
Labels: feature, engine, P2, competitor-gap

`INDIRECT("A5")` is not adjusted when rows move (text, not a reference), so a merge
that inserts rows can make such formulas point at the wrong row. Detect INDIRECT
(and ADDRESS-built references) in sheets where rows move and warn. Also explain that
volatile functions (NOW, TODAY, RAND, OFFSET) can show different values.

Seen in: Ablebits (warns about volatile functions).

## 3D references (Sheet1:Sheet3!A5) are not moved when rows move
Labels: bug, engine, P2

`findRefs` returns nothing for `SUM(Sheet1:Sheet3!A5)`, so if the merge inserts or
deletes rows on any sheet in that span, the reference is left pointing at the old
row. Parse 3D references; when the sheets in the span move rows differently,
flag the formula instead of guessing.

## Dynamic array formulas from their copy may become legacy array formulas
Labels: bug, engine, P2, needs-verification

`writeCell` removes the `cm` attribute and only re-adds `t="array"`. A dynamic-array
formula (FILTER, UNIQUE, SORT, spilled ranges) is stored with `cm="1"` pointing at
cell metadata; without it Excel may show the formula as a legacy `{=...}` CSE array.
Verify in Excel, then carry `cm` (and the metadata part) across.

## Linked data types and pictures in cells are dropped when taking their value
Labels: bug, engine, P3, needs-verification

`writeCell` removes `cm` and `vm` attributes. Cells holding Stocks/Geography data
types or IMAGE()/Place-in-cell pictures refer to rich value parts through `vm`.
Taking their cell loses that. Detect such cells, carry the rich value parts across
or block the item with a clear message.

## Lift the 100,000-row and 600,000-cell limits
Labels: performance, engine, P2

`workbook.js` rejects sheets with data below row 100,000 or more than 600,000 cells,
and `compare.js` stops at 20,000 differences. Excel allows 1,048,576 rows. Raise the
limits once memory use allows (see the streaming issue) and make the difference
limit a warning with a "show anyway" option instead of an error.

## Memory: stream sheetData instead of building a DOM for your copy
Labels: performance, engine, P2

Your copy's parsed XML takes about 3.5 KB per cell (494 MB for 140,000 cells),
which is what limits file size. Parse `sheetData` with a streaming parser into
compact row/cell arrays and write the merged `sheetData` back as text, keeping the
DOM only for the (small) rest of the sheet. Target: 10x less memory.

## Peak memory during compare is still about 1.8 GB for three 20,000-row files
Labels: performance, engine, P2

Retained memory was halved, but peak RSS during loading is unchanged. Load sheets
one at a time and release text buffers (`files[...]` strings) as soon as parsed.
Measure with `bench/run.js`.

## Row alignment: large edited gaps fall back to matching by position
Labels: bug, performance, engine, P2

`alignRows` runs an O(n x m) dynamic program between anchors, up to 4,000,000 pairs
(each computing `similarity` twice); beyond that it pairs rows by position, which
produces wrong matches when a big block was edited and rows were inserted. Use a
faster linear-space diff (Myers/Hirschberg) or hash-based banding so large gaps
still align correctly.

## Use shared strings for text written from their copy
Labels: engine, P3

Text taken from their copy is written as inline strings (`t="inlineStr"`). Excel
accepts this but files get bigger and some tools handle inline strings poorly.
Add the strings to `sharedStrings.xml` instead.

## Write a log file to help diagnose problems
Labels: feature, app, P2

There is no logging anywhere. When a user reports "it said something went wrong",
there is nothing to look at. Write a rotating log (no cell contents, only sizes,
timings and error stacks) under the app data folder and add "Open log folder" to Help.

## App menu with About, version, license and Help
Labels: feature, app, P2

`Menu.setApplicationMenu(null)` removes the menu entirely: no version number, no
About, no link to the license, no help, no keyboard shortcuts. Add a small menu or
a "?" button with these.

## Clean up the .partial file when saving fails
Labels: bug, app, P3

`worker.js` writes `<name>.partial` next to the output and renames it. If writing or
renaming fails the partial file stays behind (and OneDrive/Dropbox may sync it).
Delete it on failure, and consider writing to the temp folder on the same volume.

## Warn when memory is low before processing big files
Labels: feature, app, P3

The worker is allowed 4 GB (`maxOldGenerationSizeMb`). On 8 GB laptops big files
can make the whole PC swap. Estimate memory from file sizes and warn first.

## Warn when the workbooks changed on disk after comparing
Labels: feature, app, P3

The comparison is made from bytes read at compare time. If someone saves one of the
files before you click Save, the merge is built from the old version without notice.
Check modification times before saving and offer to re-compare.

## Code-sign the Windows installer
Labels: installer, P1

The installer and app are unsigned, so Windows SmartScreen warns "Windows protected
your PC", which stops most non-technical users. Get a code-signing certificate
(or Azure Trusted Signing) and sign in the release build.

## Automatic updates
Labels: feature, installer, P2

Use electron-updater with GitHub Releases so users get fixes without reinstalling.
Requires signed builds.

## Release workflow: build installers on GitHub Actions and publish Releases
Labels: infra, installer, P2

Tag `v*` → build on `windows-latest`, run tests, build the NSIS installer, upload it
to a GitHub Release with checksums.

## Continuous integration: run tests on every push (Windows and Linux)
Labels: infra, testing, P1

Add `.github/workflows/test.yml`: Node 22 and 24, Python + openpyxl for fixtures,
LibreOffice on Linux so the recalculation test runs, `npm test` on windows-latest
and ubuntu-latest.

## Add ESLint and a formatter
Labels: infra, P3

No linting today. Add ESLint (flat config) and run it in CI.

## Real-Excel test suite (Windows, optional)
Labels: testing, P2

The Excel checks used for the first Windows release (open each merged file in a
hidden Excel through COM, recalculate, compare totals, look for repair logs) live
outside the repo. Add them as `test/excel/` (PowerShell + Node), runnable on demand
on a machine with Excel. They found a real bug (comment boxes not moved).

## Test macro workbooks with a real VBA project
Labels: testing, P1

The macro test uses fake `vbaProject.bin` bytes, so Excel refuses even the input and
"macros survive" has never been checked in Excel. Add a real small .xlsm fixture
(created once in Excel and committed) and verify the merged file opens with macros
working.

## Random (fuzz) testing for two-way mode
Labels: testing, P2

`fuzz.test.js` only runs three-way merges. Add a two-way fuzz test: with every item
decided "theirs" the result must equal their copy's content; with "mine", your copy's.

## Fuzz testing with formats, comments, tables and multiple sheets
Labels: testing, P2

Extend the random tests beyond one plain sheet: styled cells, comments, merged
cells, a table, cross-sheet formulas, defined names. Check every output opens and
that references point where expected.

## End-to-end UI tests for the Electron app
Labels: testing, app, P2

Automate the window (Playwright for Electron, or the dialog-stubbing harness used
for the first Windows check): pick files, compare, refuse to save with open items,
decide, save, check the output, error messages for bad files.

## Test real drag and drop of files onto the window
Labels: testing, app, P3

Drag and drop uses `webUtils.getPathForFile`, which is correct, but a real drag from
Explorer has never been tested, including from OneDrive folders and network drives.

## Corpus of real-world workbooks for regression testing
Labels: testing, P2

Collect (anonymised, licensed) workbooks saved by Excel, LibreOffice, Google Sheets,
Numbers and openpyxl, with pivot tables, slicers, external links, sparklines etc.
Round-trip each (merge with itself + small edits) and check Excel opens the result.

## Pivot tables and slicers: check they survive and refresh
Labels: testing, engine, P2

`updateAttached` moves pivot `location` refs and cache `worksheetSource`, but there
is no test with a real pivot table or slicer. Add fixtures and verify in Excel.

## Accessibility review (screen reader, keyboard only, high contrast)
Labels: app, ux, P2

Check the app with NVDA/Narrator, keyboard only, Windows high contrast and 200%
zoom. Fix focus order, labels and colour-only signals.

## Translate the app (start with the strings in app.js and index.html)
Labels: feature, app, P3

All text is English and hard-coded. Move strings to a table and add a language picker.
Engine messages (`UserError`) need translating too.

## macOS and Linux builds
Labels: feature, installer, P3

The app is Windows-only in practice. Add electron-builder targets (dmg, AppImage/deb),
test file dialogs and paths, and notarise on macOS.

## Per-machine install and silent install for IT departments
Labels: installer, P2

Enterprise customers deploy software centrally. Document silent install (`/S`),
offer per-machine install (`/allusers`) and an MSI build, and make sure the app works
without admin rights and without network access.

## Show the license in the installer and the app
Labels: licensing, installer, P2

The installer has no license page and the app shows no license. Add the summary from
LICENSE.md to the installer (electron-builder `nsis.license`) and an About dialog.

## Commercial license: pricing, order process and license key (optional)
Labels: licensing, P2

LICENSE.md tells larger companies to ask via an issue. Decide pricing (per seat /
per company), a contact address, an invoice/payment route, and whether the app should
show "Licensed to ..." for commercial users.

## Contributor license agreement automation
Labels: licensing, infra, P3

CONTRIBUTING.md includes an inbound license grant. Add CLA Assistant (or a DCO check)
so every pull request author agrees explicitly.

## Check the name "SheetMerge" for trademarks and existing products
Labels: licensing, P2

"SheetMerge" is a working name and has not been checked. Search trademarks
(USPTO, EUIPO), app stores and domains before publicity.

## User guide with screenshots
Labels: docs, P2

A short guide for non-technical users: which file is "yours", what the original is
for, what each kind of difference means, what is not merged yet, troubleshooting
(SmartScreen, "file is open in another program").

## Landing page / website
Labels: docs, P3

A one-page site (GitHub Pages) with download button, screenshots, license summary
and the commercial-license contact.

---

## Competitors (for reference)

| Product | Type | Notable features SheetMerge lacks |
| --- | --- | --- |
| xlCompare | Paid Windows app | VBA compare/merge, names merge, CSV/XML, command line, Git/SVN diff tool, ignore options, multi-file merge |
| Synkronizer | Paid Excel add-in | Database mode with keys, navigate differences, inserted columns, reports, command line |
| Microsoft Spreadsheet Compare / Inquire | Included with Office Pro Plus / M365 Apps for enterprise | Side-by-side grid, categories of differences, reports, password list, workbook analysis. Compare only, no merge |
| DiffEngineX | Paid Windows app | Reports as workbooks, row/column alignment, number tolerance, comments, VBA |
| Ablebits Compare Sheets | Paid Excel add-in | Key-column and cell-by-cell modes, formatting compare, in-place highlighting, volatile-function warnings |
