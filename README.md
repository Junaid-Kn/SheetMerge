# SheetMerge

Merge two copies of an Excel workbook without breaking it.

Two people edited their own copy of the same workbook. SheetMerge shows every
difference between the copies, lets you choose which version to keep for each
one, and saves a new merged workbook. Your charts, formatting, tables, comments
and macros stay intact, because the merge edits your copy in place instead of
rebuilding the file.

- **Free for individuals and small businesses.** See [License](#license).
- **Works offline.** Nothing is uploaded anywhere.
- **Your files are never changed.** The merge is always saved as a new file.
- **Nothing is decided for you.** Every real difference needs your choice before you can save.

## Using it

1. Install SheetMerge with `SheetMerge Setup x.y.z.exe` and open it from the Start menu.
2. Drop in, or click to choose:
   - **Your copy**: the merged file is built from this one.
   - **Their copy**: changes are brought over from this one.
   - **Original** (optional, recommended): the file you both started from. With it,
     SheetMerge can tell who changed what, so most differences sort themselves out
     and only real conflicts need a decision.
   You can also select the files in Explorer, right-click and choose
   **Compare with SheetMerge** (on Windows 11, under **Show more options**).
3. Click **Compare**, go through the differences sheet by sheet, and choose
   **Keep mine** or **Use theirs** for each one (or use the "all on this sheet" buttons).
4. Click **Save merged copy…**. Excel recalculates formulas when it opens the file.

If something goes wrong, the log at `%APPDATA%\SheetMerge\logs\sheetmerge.log`
helps us find out why. It records only sizes, timings and errors, never file names
or cell contents, so it is safe to attach to a bug report.

The installer is not code-signed yet, so Windows SmartScreen may warn the first
time you run it. Choose **More info → Run anyway**.

## What it can't do yet

- Opens `.xlsx` and `.xlsm` only (not old `.xls`, `.xlsb` or `.ods`).
- Brings over their **cell content and rows**, but not formatting-only edits,
  chart edits or new sheets they added.
- If a sheet had columns inserted or removed, that sheet is left as in your copy.
- Rows that were re-sorted in one copy merge poorly.
- Large files take a while: about 3 s to compare and 2 s to save 20,000 rows, and
  memory use grows with sheet size (about 0.5 GB per 140,000 cells in your copy).

## For developers

Requires **Node.js 22.12 or newer** (Electron 45's installer needs it). Windows is
the build target.

```sh
npm install
npm start          # run the app
npm test           # run the tests
npm run dist:win   # build dist/SheetMerge Setup x.y.z.exe
python bench/make_big.py <dir> 20000 && node bench/run.js <dir>   # time a big merge
```

`npm test` needs Python with `openpyxl` (`pip install openpyxl`) to build the
sample workbooks. One test recalculates the merge in LibreOffice: it is skipped
if LibreOffice isn't found. Set `SOFFICE` to the path of `soffice` to run it, and
`PYTHON` to choose a Python other than `python` (Windows) or `python3`.

### Layout

| Path | What it does |
| --- | --- |
| `src/engine/workbook.js` | Reads workbooks, with plain-language errors and size limits |
| `src/engine/align.js` | Matches rows between versions, so an inserted row doesn't shift everything |
| `src/engine/compare.js` | Finds differences, two-way or three-way |
| `src/engine/apply.js` | Writes the merge by editing your copy's XML in place |
| `src/engine/formula.js`, `rowmap.js` | Move and combine cell references in formulas |
| `src/app/` | Electron app. The engine runs in a worker thread, and the page is sandboxed with a strict content security policy |
| `test/` | Unit tests, a 1,500-case random merge test, and the sample-workbook builder |

### Roadmap

Planned work and known problems are in [docs/BACKLOG.md](docs/BACKLOG.md) and the
GitHub issues created from it (`node scripts/create-issues.js`, needs `gh auth login`).

### Design rules

- Edit the XML of "your copy" in place, so anything SheetMerge doesn't understand survives untouched.
- Never overwrite an input file. Write to a temporary file, then rename it.
- Every difference needs a choice (`mine` or `theirs`) before saving.
- Text from workbooks reaches the page only through `textContent`.
- No network access.

## License

SheetMerge is source-available and free for:

- **individuals** for personal use, and charities, schools and government bodies
  ([PolyForm Noncommercial 1.0.0](LICENSE.md)),
- **freelancers and small businesses** with fewer than 100 people and under about
  1 million USD yearly revenue ([PolyForm Small Business 1.0.0](LICENSE.md)).

**Larger companies need a commercial license.** Open an issue titled
"Commercial license" or contact [Junaid-Kn](https://github.com/Junaid-Kn).
See [LICENSE.md](LICENSE.md) for the full terms. Contributions are welcome: see
[CONTRIBUTING.md](CONTRIBUTING.md).
