'use strict';
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const { unzipSync, strFromU8 } = require('fflate');
const { compareFiles } = require('../src/engine/compare');
const { mergeFiles } = require('../src/engine/apply');
const { loadWorkbook } = require('../src/engine/workbook');
const f = require('../src/engine/formula');
const { RowMap } = require('../src/engine/rowmap');
const { pathToFileURL } = require('node:url');

// "python3" on Windows is often the Microsoft Store stub, so use "python" there.
const PYTHON = process.env.PYTHON || (process.platform === 'win32' ? 'python' : 'python3');
function findSoffice() {
  const candidates = process.platform === 'win32'
    ? [process.env.SOFFICE, 'C:/Program Files/LibreOffice/program/soffice.exe', 'C:/Program Files (x86)/LibreOffice/program/soffice.exe']
    : [process.env.SOFFICE, 'soffice'];
  for (const c of candidates.filter(Boolean)) {
    try { execFileSync(c, ['--version'], { stdio: 'ignore' }); return c; } catch { /* try the next one */ }
  }
  return null;
}
const SOFFICE = findSoffice();

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-'));
execFileSync(PYTHON, [path.join(__dirname, 'make_fixtures.py'), dir]);
const read = (n) => new Uint8Array(fs.readFileSync(path.join(dir, n)));

const items = (r) => r.sheets.flatMap((s) => s.items);
const chooseAll = (r, conflict = 'theirs') => Object.fromEntries(items(r).map((i) => [i.id, i.def ?? conflict]));
const sheet = (bytes, name) => loadWorkbook(bytes, 'x').sheets.find((s) => s.name === name);
const at = (s, ref) => {
  const m = /^([A-Z]+)(\d+)$/.exec(ref);
  const c = s.rows.get(Number(m[2]))?.get(f.colToNum(m[1]));
  return !c ? null : c.f !== null ? `=${c.f}` : c.t === 'n' ? Number(c.v) : c.v;
};

test('formula references are found, and look-alikes are not', () => {
  const found = (x) => f.findRefs(x).map((r) => `${r.sheet ?? ''}|${x.slice(r.start, r.end)}`);
  assert.deepStrictEqual(found('LOG10(A1)+SUM($B$2:B9)'), ['|A1', '|$B$2:B9']);
  assert.deepStrictEqual(found('"A1"&\'My Sheet\'!C3&Data!A:A&Table1[A1]'), ['My Sheet|C3', 'Data|A:A']);
  assert.deepStrictEqual(found('[1]Other!A1+A1_total+SUM(2:4)'), ['|2:4']);
});

test('rows move inside formulas', () => {
  const insertAt3 = new RowMap([null, 1, 2, 4, 5], 1);
  assert.strictEqual(f.mapRows('SUM(A2:A4)+A3+B$3', 'S', () => insertAt3), 'SUM(A2:A5)+A4+B$4');
  const delete3 = new RowMap([null, 1, 2, null, 3], -1);
  assert.strictEqual(f.mapRows('A3+SUM(A2:A4)', 'S', () => delete3), '#REF!+SUM(A2:A3)');
  assert.strictEqual(f.translate('A1+$B$2+C$3', 2, 1), 'B3+$B$2+D$3');
});

test('three-way compare separates their changes from real conflicts', () => {
  const r = compareFiles(read('mine.xlsx'), read('theirs.xlsx'), read('base.xlsx'));
  const list = items(r).map((i) => `${i.type} ${i.kind} ${i.address}`);
  assert.deepStrictEqual(list.sort(), [
    'cell conflict D5',
    'cell theirs C3',
    'rowAdd theirs Row 4 (theirs)',
    'rowAdd theirs Row 8 (theirs)',
    // Their totals were stretched to include the row they appended.
    'cell theirs G8',
    'cell theirs B2',
  ].sort(), JSON.stringify(items(r), null, 1));
  assert.deepStrictEqual(r.warnings, []);
});

test('merge keeps my edits, takes theirs, and moves everything that pointed below the new row', () => {
  const r = compareFiles(read('mine.xlsx'), read('theirs.xlsx'), read('base.xlsx'));
  const out = mergeFiles(read('mine.xlsx'), read('theirs.xlsx'), read('base.xlsx'), chooseAll(r));
  fs.writeFileSync(path.join(dir, 'merged.xlsx'), out);
  const o = sheet(out, 'Orders');
  assert.strictEqual(at(o, 'C2'), 11);
  assert.strictEqual(at(o, 'C3'), 6);
  assert.strictEqual(at(o, 'B4'), 'Chisel');
  assert.strictEqual(at(o, 'G4'), '=C4*D4');
  assert.strictEqual(at(o, 'E5'), 'open');
  assert.strictEqual(at(o, 'D6'), 27);
  assert.strictEqual(at(o, 'G6'), '=C6*D6');
  assert.strictEqual(at(o, 'B8'), 'Plane');
  assert.strictEqual(at(o, 'G10'), '=SUM(G2:G8)');
  const s = sheet(out, 'Summary');
  assert.strictEqual(at(s, 'B1'), '=Orders!G10');
  assert.strictEqual(at(s, 'B2'), '=SUM(Orders!C2:C8)');
  assert.strictEqual(at(s, 'B3'), '=Orders!B2');
});

test('the merged file still has its table, chart, highlighting, drop-down, comment and name', () => {
  const script = `
import openpyxl, json, sys
wb = openpyxl.load_workbook(sys.argv[1])
ws = wb['Orders']
print(json.dumps({
 'table': ws.tables['OrderTable'].ref,
 'merged': [str(m) for m in ws.merged_cells.ranges],
 'cf': [str(r.sqref) for r in ws.conditional_formatting],
 'dv': [str(d.sqref) for d in ws.data_validations.dataValidation],
 'comment': [c.coordinate for row in ws.iter_rows() for c in row if c.comment],
 'name': wb.defined_names['Quantities'].attr_text,
 'dateFmt': ws['F4'].number_format, 'date': str(ws['F4'].value), 'money': ws['D4'].number_format,
}))`;
  const info = JSON.parse(execFileSync(PYTHON, ['-c', script, path.join(dir, 'merged.xlsx')]));
  assert.deepStrictEqual(info, {
    table: 'A1:G8', merged: ['A10:F10'], cf: ['C2:C8'], dv: ['E2:E8'], comment: ['G10'],
    name: 'Orders!$C$2:$C$8', dateFmt: 'yyyy-mm-dd', date: '2026-03-20 00:00:00', money: '$#,##0.00',
  });
  const zip = unzipSync(read('merged.xlsx'));
  const chart = Object.keys(zip).find((k) => /charts\/chart\d+\.xml/.test(k));
  assert.match(strFromU8(zip[chart]), /\$C\$2:\$C\$8/);
  // The note's box must move with its comment (G10 is row 9 counting from zero),
  // whatever prefix the file uses; Excel refuses the file if they disagree.
  const vml = Object.keys(zip).find((k) => /\.vml$/.test(k));
  assert.match(strFromU8(zip[vml]), /<(?:[\w.-]+:)?Row>9<\/(?:[\w.-]+:)?Row>/);
});

test('a spreadsheet program recalculates the merged totals correctly', { skip: !SOFFICE && 'LibreOffice not found (set SOFFICE to its path)' }, () => {
  execFileSync(SOFFICE, ['--headless', `-env:UserInstallation=${pathToFileURL(path.join(dir, 'lo')).href}`, '--convert-to', 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,-1', '--outdir', dir, path.join(dir, 'merged.xlsx')], { stdio: 'ignore' });
  const orders = fs.readFileSync(path.join(dir, 'merged-Orders.csv'), 'utf8');
  const summary = fs.readFileSync(path.join(dir, 'merged-Summary.csv'), 'utf8');
  // 11*12.5 + 6*8 + 3*11 + 2*89 + 7*27 + 5*15 + 1*40 = 700.5
  assert.match(orders, /Grand total.*700\.5/);
  assert.match(summary, /Revenue,"?700\.5/);
  assert.match(summary, /Units,35/);
});

test('keeping everything of mine returns my file byte for byte', () => {
  const r = compareFiles(read('mine.xlsx'), read('theirs.xlsx'), read('base.xlsx'));
  const keep = Object.fromEntries(items(r).map((i) => [i.id, 'mine']));
  assert.deepStrictEqual(mergeFiles(read('mine.xlsx'), read('theirs.xlsx'), read('base.xlsx'), keep), read('mine.xlsx'));
});

test('without an original, every difference needs a decision', () => {
  const r = compareFiles(read('mine.xlsx'), read('theirs.xlsx'), null);
  assert.ok(items(r).every((i) => i.def === null));
  assert.throws(() => mergeFiles(read('mine.xlsx'), read('theirs.xlsx'), null, {}), /needs a decision/);
  const out = mergeFiles(read('mine.xlsx'), read('theirs.xlsx'), null, chooseAll(r, 'theirs'));
  const o = sheet(out, 'Orders');
  assert.strictEqual(at(o, 'C2'), 10);
  assert.strictEqual(at(o, 'G10'), '=SUM(G2:G8)');
});

test('deleting a row pulls totals and ranges back up', () => {
  // Their version is the original; mine is the longer file, so their change is two deletions.
  const r = compareFiles(read('theirs.xlsx'), read('base.xlsx'), read('theirs.xlsx'));
  assert.deepStrictEqual(items(r).filter((i) => i.type === 'rowDelete').map((i) => i.address), ['Row 4', 'Row 8']);
  const out = mergeFiles(read('theirs.xlsx'), read('base.xlsx'), read('theirs.xlsx'), chooseAll(r));
  const o = sheet(out, 'Orders');
  assert.strictEqual(at(o, 'G8'), '=SUM(G2:G6)');
  assert.strictEqual(at(sheet(out, 'Summary'), 'B2'), '=SUM(Orders!C2:C6)');
});

test('macros survive', () => {
  const r = compareFiles(read('mine.xlsm'), read('theirs.xlsx'), read('base.xlsx'));
  const out = mergeFiles(read('mine.xlsm'), read('theirs.xlsx'), read('base.xlsx'), chooseAll(r));
  assert.deepStrictEqual(unzipSync(out)['xl/vbaProject.bin'], unzipSync(read('mine.xlsm'))['xl/vbaProject.bin']);
});

test('files that are not workbooks get a plain explanation', () => {
  assert.throws(() => compareFiles(new TextEncoder().encode('hello'), read('theirs.xlsx'), null), /Your copy is not a readable/);
  assert.throws(() => compareFiles(read('mine.xlsx'), new Uint8Array([0xd0, 0xcf, 1, 2]), null), /Their copy is an old \.xls/);
});

test('macros that will not be brought over are pointed out', () => {
  const { zipSync } = require('fflate');
  const withMacros = (bytes, fill) => zipSync({ ...unzipSync(bytes), 'xl/vbaProject.bin': new Uint8Array(64).fill(fill) });
  const base = read('base.xlsx');
  const only = compareFiles(read('mine.xlsx'), withMacros(read('theirs.xlsx'), 1), base).warnings;
  assert.ok(only.some((w) => /Their copy has macros and yours does not/.test(w)), only.join('\n'));
  const differ = compareFiles(withMacros(read('mine.xlsx'), 1), withMacros(read('theirs.xlsx'), 2), base).warnings;
  assert.ok(differ.some((w) => /macros differ/.test(w)), differ.join('\n'));
  const same = compareFiles(withMacros(read('mine.xlsx'), 1), withMacros(read('theirs.xlsx'), 1), base).warnings;
  assert.deepStrictEqual(same, []);
});

test('files with no sheet name in common get a plain explanation', () => {
  const { zipSync } = require('fflate');
  const renamed = (bytes) => {
    const z = unzipSync(bytes);
    const xml = strFromU8(z['xl/workbook.xml']).replace(/name="Orders"/, 'name="Other1"').replace(/name="Summary"/, 'name="Other2"');
    return zipSync({ ...z, 'xl/workbook.xml': new TextEncoder().encode(xml) });
  };
  assert.throws(() => compareFiles(read('mine.xlsx'), renamed(read('theirs.xlsx')), null),
    /Their copy has no sheet with the same name.*"Orders", "Summary".*"Other1", "Other2"/s);
  assert.throws(() => compareFiles(read('mine.xlsx'), read('theirs.xlsx'), renamed(read('base.xlsx'))),
    /The original has no sheet with the same name/);
});

test('INDIRECT and OFFSET are pointed out when rows move', () => {
  const { zipSync } = require('fflate');
  const withFormula = (bytes, f) => {
    const z = unzipSync(bytes);
    const xml = strFromU8(z['xl/worksheets/sheet2.xml']).replace('<f>Orders!B2</f>', `<f>${f}</f>`);
    return zipSync({ ...z, 'xl/worksheets/sheet2.xml': new TextEncoder().encode(xml) });
  };
  const warn = (f) => compareFiles(withFormula(read('mine.xlsx'), f), read('theirs.xlsx'), read('base.xlsx')).warnings
    .filter((w) => /INDIRECT or OFFSET/.test(w));
  assert.strictEqual(warn('INDIRECT(&quot;Orders!B2&quot;)').length, 1);
  assert.match(warn('SUM(OFFSET(Orders!A1,1,2,5,1))')[0], /Summary!/);
  assert.deepStrictEqual(warn('&quot;INDIRECT(x)&quot;&amp;Orders!B2'), [], 'text that only mentions INDIRECT');
  assert.deepStrictEqual(warn('MYINDIRECT(Orders!B2)'), [], 'a different function name');
  // Nothing moves when a copy is compared with itself, so no warning.
  const same = withFormula(read('mine.xlsx'), 'INDIRECT(&quot;Orders!B2&quot;)');
  assert.deepStrictEqual(compareFiles(same, same, null).warnings, []);
});

test.after(() => { if (!process.env.KEEP) fs.rmSync(dir, { recursive: true, force: true }); else console.log(dir); });
