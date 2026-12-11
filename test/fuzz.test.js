'use strict';
// Random edits by two people, merged and checked against what a careful person would produce.
const test = require('node:test');
const assert = require('node:assert');
const { zipSync, strToU8 } = require('fflate');
const { compareFiles } = require('../src/engine/compare');
const { mergeFiles } = require('../src/engine/apply');
const { loadWorkbook } = require('../src/engine/workbook');

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A minimal workbook that uses shared formulas, the way Excel does for filled-down columns. */
function build(rows) {
  const s = (ref, v) => `<c r="${ref}" t="inlineStr"><is><t>${v}</t></is></c>`;
  const n = (ref, v) => `<c r="${ref}"><v>${v}</v></c>`;
  const last = rows.length + 1;
  let data = `<row r="1">${s('A1', 'ID')}${s('B1', 'Item')}${s('C1', 'Qty')}${s('D1', 'Price')}${s('E1', 'Total')}</row>`;
  rows.forEach((x, i) => {
    const r = i + 2;
    const f = i === 0 ? `<f t="shared" ref="E2:E${last}" si="0">C2*D2</f>` : '<f t="shared" si="0"/>';
    data += `<row r="${r}">${s(`A${r}`, x.id)}${s(`B${r}`, x.name)}${n(`C${r}`, x.qty)}${n(`D${r}`, x.price)}<c r="E${r}">${f}<v>${x.qty * x.price}</v></c></row>`;
  });
  data += `<row r="${last + 2}">${s(`A${last + 2}`, 'All')}<c r="E${last + 2}"><f>SUM(E2:E${last})</f></c></row>`;
  return zipSync(Object.fromEntries(Object.entries({
    '[Content_Types].xml': '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    '_rels/.rels': '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    'xl/workbook.xml': `<?xml version="1.0"?><workbook ${NS}><sheets><sheet name="List" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet ${NS}><sheetData>${data}</sheetData></worksheet>`,
  }).map(([k, v]) => [k, strToU8(v)])));
}

function rng(seed) {
  let x = seed * 2654435761 % 4294967296 || 1;
  return (n) => { x ^= x << 13; x >>>= 0; x ^= x >>> 17; x ^= x << 5; x >>>= 0; return x % n; };
}

let serial = 0;
function newRow(rand) {
  serial++;
  return { id: `N-${serial}`, name: `new${serial}`, qty: 1 + rand(9), price: 100 + serial };
}

function edit(base, rand, tag) {
  const rows = base.map((r) => ({ ...r }));
  const ops = 1 + rand(5);
  for (let i = 0; i < ops; i++) {
    const kind = rand(4);
    if (kind === 0) rows.splice(rand(rows.length + 1), 0, newRow(rand));
    else if (kind === 1 && rows.length > 4) rows.splice(rand(rows.length), 1);
    else if (kind === 2) rows[rand(rows.length)].qty = 20 + rand(50) + tag;
    else rows[rand(rows.length)].name = `edit${tag}-${rand(1000)}`;
  }
  return rows;
}

{
  test('random edits by two people merge correctly, 1500 cases', () => {
    for (let seed = 1; seed <= 1500; seed++) {
      const rand = rng(seed);
      const base = Array.from({ length: 6 + rand(12) }, (_, i) => ({ id: `B-${i}`, name: `item${i}`, qty: 1 + rand(9), price: 2 + i }));
      const mine = edit(base, rand, 1);
      const theirs = edit(base, rand, 2);
      const files = [build(mine), build(theirs), build(base)];
      const context = `seed ${seed}\nbase ${JSON.stringify(base)}\nmine ${JSON.stringify(mine)}\ntheirs ${JSON.stringify(theirs)}`;

      const result = compareFiles(...files);
      const choices = Object.fromEntries(result.sheets[0].items.map((i) => [i.id, 'theirs']));
      const out = loadWorkbook(mergeFiles(...files, choices), 'out').sheets[0];

      // Expected content: their change wins where both touched the same thing.
      const byId = (l) => new Map(l.map((r) => [r.id, r]));
      const [m, t] = [byId(mine), byId(theirs)];
      const expected = new Map();
      for (const b of base) {
        const x = m.get(b.id);
        const y = t.get(b.id);
        const changed = (r) => r && (r.name !== b.name || r.qty !== b.qty);
        if (!y) { if (x && !changed(x)) continue; continue; }
        if (!x) { if (changed(y)) expected.set(b.id, y); continue; }
        expected.set(b.id, {
          id: b.id, price: b.price, name: y.name !== b.name ? y.name : x.name, qty: y.qty !== b.qty ? y.qty : x.qty,
        });
      }
      for (const r of [...mine, ...theirs]) if (r.id.startsWith('N-')) expected.set(r.id, r);

      const got = new Map();
      const dataRows = [];
      let sumRow = null;
      for (const [r, cells] of [...out.rows].sort((a, b) => a[0] - b[0])) {
        if (r === 1) continue;
        if (cells.get(1)?.v === 'All') { sumRow = cells; continue; }
        dataRows.push(r);
        got.set(cells.get(1).v, { id: cells.get(1).v, name: cells.get(2).v, qty: Number(cells.get(3).v), price: Number(cells.get(4).v) });
        assert.strictEqual(cells.get(5)?.f, `C${r}*D${r}`, `row formula\n${context}`);
      }
      const sorted = (map) => [...map.values()].map((r) => `${r.id}|${r.name}|${r.qty}|${r.price}`).sort();
      assert.deepStrictEqual(sorted(got), sorted(expected), context);
      assert.deepStrictEqual(dataRows, dataRows.map((_, i) => i + 2), `gaps in data\n${context}`);
      assert.strictEqual(sumRow.get(5).f, `SUM(E2:E${dataRows.length + 1})`, `total must cover every row\n${context}`);
    }
  });
}

/** Data rows of a merged sheet, checked for row formulas, gaps and the total's range. */
function readRows(bytes, context) {
  const out = loadWorkbook(bytes, 'out').sheets[0];
  const rows = [];
  const dataRows = [];
  let sumRow = null;
  for (const [r, cells] of [...out.rows].sort((a, b) => a[0] - b[0])) {
    if (r === 1) continue;
    if (cells.get(1)?.v === 'All') { sumRow = cells; continue; }
    dataRows.push(r);
    rows.push(`${cells.get(1).v}|${cells.get(2).v}|${Number(cells.get(3).v)}|${Number(cells.get(4).v)}`);
    assert.strictEqual(cells.get(5)?.f, `C${r}*D${r}`, `row formula at ${r}\n${context}`);
  }
  assert.deepStrictEqual(dataRows, dataRows.map((_, i) => i + 2), `gaps in data\n${context}`);
  assert.strictEqual(sumRow.get(5).f, `SUM(E2:E${dataRows.length + 1})`, `total must cover every row\n${context}`);
  return rows;
}

test('two-way: taking all of theirs gives their rows, keeping all of mine gives my file, 1000 cases', () => {
  for (let seed = 1; seed <= 1000; seed++) {
    const rand = rng(seed + 100000);
    const base = Array.from({ length: 6 + rand(12) }, (_, i) => ({ id: `B-${i}`, name: `item${i}`, qty: 1 + rand(9), price: 2 + i }));
    const mine = edit(base, rand, 1);
    const theirs = edit(base, rand, 2);
    const [m, t] = [build(mine), build(theirs)];
    const context = `seed ${seed}\nmine ${JSON.stringify(mine)}\ntheirs ${JSON.stringify(theirs)}`;
    const result = compareFiles(m, t, null);
    const items = result.sheets[0].items;
    assert.ok(items.every((i) => i.kind === 'choose' && i.def === null), `two-way never decides for you\n${context}`);

    const all = (side) => Object.fromEntries(items.map((i) => [i.id, side]));
    const kept = mergeFiles(m, t, null, all('mine'));
    assert.ok(Buffer.from(kept).equals(Buffer.from(m)), `keeping all of mine must return my file unchanged\n${context}`);

    const taken = readRows(mergeFiles(m, t, null, all('theirs')), context);
    const want = theirs.map((r) => `${r.id}|${r.name}|${r.qty}|${r.price}`);
    assert.deepStrictEqual(taken, want, `taking all of theirs must give their rows, in their order\n${context}`);
  }
});
