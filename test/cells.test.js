'use strict';
// Their rich text and array formulas must arrive intact, whatever XML prefix each file uses.
const test = require('node:test');
const assert = require('node:assert');
const { zipSync, unzipSync, strToU8, strFromU8 } = require('fflate');
const { compareFiles } = require('../src/engine/compare');
const { mergeFiles } = require('../src/engine/apply');

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A one-sheet workbook. `p` is the element prefix ('' or 'x:'); `cells` is raw <c> XML for row 2. */
function book(p, cells) {
  const ns = p ? `xmlns:${p.slice(0, -1)}="${MAIN}"` : `xmlns="${MAIN}"`;
  const sheet = `<?xml version="1.0"?><${p}worksheet ${ns}><${p}sheetData>`
    + `<${p}row r="1"><${p}c r="A1" t="inlineStr"><${p}is><${p}t>Name</${p}t></${p}is></${p}c></${p}row>`
    + `<${p}row r="2">${cells(p)}</${p}row></${p}sheetData></${p}worksheet>`;
  return zipSync(Object.fromEntries(Object.entries({
    '[Content_Types].xml': '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    '_rels/.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': sheet,
  }).map(([k, v]) => [k, strToU8(v)])));
}

const plain = (p) => `<${p}c r="A2" t="inlineStr"><${p}is><${p}t>old</${p}t></${p}is></${p}c><${p}c r="B2"><${p}v>1</${p}v></${p}c>`;
const rich = (p) => `<${p}c r="A2" t="inlineStr"><${p}is><${p}r><${p}rPr><${p}b/></${p}rPr><${p}t>Bold</${p}t></${p}r>`
  + `<${p}r><${p}t xml:space="preserve"> and plain</${p}t></${p}r></${p}is></${p}c>`
  + `<${p}c r="B2"><${p}f t="array" ref="B2">SUM(1*{1,2})</${p}f><${p}v>3</${p}v></${p}c>`;

for (const [minePrefix, theirPrefix] of [['', ''], ['', 'x:'], ['x:', '']]) {
  test(`their rich text and array formula are copied (mine "${minePrefix}", theirs "${theirPrefix}")`, () => {
    const [mine, theirs, base] = [book(minePrefix, plain), book(theirPrefix, rich), book(minePrefix, plain)];
    const result = compareFiles(mine, theirs, base);
    const choices = Object.fromEntries(result.sheets.flatMap((s) => s.items).map((i) => [i.id, 'theirs']));
    const xml = strFromU8(unzipSync(mergeFiles(mine, theirs, base, choices))['xl/worksheets/sheet1.xml']);
    const cell = (ref) => new RegExp(`<(?:\\w+:)?c r="${ref}"[^>]*>(.*?)</(?:\\w+:)?c>`).exec(xml)?.[1] ?? '';
    const a2 = cell('A2');
    assert.match(a2, /<(\w+:)?b\/>/, `bold run kept: ${a2}`);
    assert.match(a2, />Bold</);
    assert.match(a2, /xml:space="preserve">\s?and plain</);
    assert.doesNotMatch(a2, />old</);
    const b2 = cell('B2');
    assert.match(b2, /<(\w+:)?f t="array" ref="B2">SUM\(1\*\{1,2\}\)</, `array formula kept: ${b2}`);
  });
}
