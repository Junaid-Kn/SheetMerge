'use strict';
const path = require('node:path').posix;
const { unzipSync, strFromU8 } = require('fflate');
const { parseXml, serializeXml, kids, kid, all, NS_REL } = require('./xml');
const { translate, colToNum, numToCol } = require('./formula');

const MAX_UNZIPPED = 600 * 1024 * 1024;
const MAX_CELLS = 600000;
const MAX_ROWS = 100000;

class UserError extends Error {}

function openZip(bytes, label) {
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf) {
    throw new UserError(`${label} is an old .xls file or is password protected. Open it in Excel, remove any password, and save it as .xlsx first.`);
  }
  let total = 0;
  let files;
  try {
    files = unzipSync(bytes, {
      filter: (f) => {
        total += f.originalSize;
        if (total > MAX_UNZIPPED) throw new UserError(`${label} is too large to open.`);
        return true;
      },
    });
  } catch (err) {
    if (err instanceof UserError) throw err;
    throw new UserError(`${label} is not a readable .xlsx or .xlsm file.`);
  }
  if (!files['xl/workbook.xml']) {
    throw new UserError(`${label} is not an .xlsx or .xlsm workbook (.xlsb and .ods are not supported).`);
  }
  return files;
}

const readText = (files, name) => (files[name] ? strFromU8(files[name]) : null);

function relsPath(part) {
  return path.join(path.dirname(part), '_rels', `${path.basename(part)}.rels`);
}

/** Relationships of a part: [{ id, type, target }] with targets resolved to zip paths. */
function readRels(files, part) {
  const text = readText(files, relsPath(part));
  if (!text) return [];
  return all(parseXml(text), 'Relationship').map((r) => {
    const raw = r.getAttribute('Target');
    const external = r.getAttribute('TargetMode') === 'External';
    let target = raw;
    if (!external) {
      target = raw.startsWith('/') ? raw.slice(1) : path.normalize(path.join(path.dirname(part), raw));
    }
    return { id: r.getAttribute('Id'), type: r.getAttribute('Type').split('/').pop(), target };
  });
}

/** Concatenated text of a shared or inline string, ignoring phonetic hints. */
function stringText(node) {
  let out = '';
  for (const c of kids(node)) {
    if (c.localName === 't') out += c.textContent;
    else if (c.localName === 'r') out += kid(c, 't')?.textContent ?? '';
  }
  return out;
}

const BUILTIN_DATE_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47]);

function readStyles(files) {
  const text = readText(files, 'xl/styles.xml');
  const styles = [];
  if (!text) return styles;
  const root = parseXml(text).documentElement;
  const codes = new Map();
  for (const f of kids(kid(root, 'numFmts') || root, 'numFmt')) {
    codes.set(Number(f.getAttribute('numFmtId')), f.getAttribute('formatCode'));
  }
  const xfs = kid(root, 'cellXfs');
  for (const xf of xfs ? kids(xfs, 'xf') : []) {
    const id = Number(xf.getAttribute('numFmtId') || 0);
    const code = codes.get(id) ?? null;
    const bare = code ? code.replace(/"[^"]*"|\[[^\]]*\]|\\./g, '') : '';
    styles.push({ numFmtId: id, code, isDate: BUILTIN_DATE_IDS.has(id) || /[ymdhs]/i.test(bare) });
  }
  return styles;
}

function parseRef(ref) {
  const m = /^([A-Z]+)(\d+)$/.exec(ref);
  return m ? { col: colToNum(m[1]), row: Number(m[2]) } : null;
}

/**
 * Parses a worksheet into rows of cells. Also returns the shared formulas expanded,
 * so every formula cell carries its full text.
 */
function readSheet(doc, shared, label) {
  const data = kid(doc.documentElement, 'sheetData');
  const rows = new Map(); // row -> Map(col -> cell)
  const masters = new Map();
  const followers = [];
  let maxRow = 0;
  let maxCol = 0;
  let count = 0;
  let nextRow = 1;
  for (const rowEl of data ? kids(data, 'row') : []) {
    const r = Number(rowEl.getAttribute('r')) || nextRow;
    nextRow = r + 1;
    if (!rowEl.hasAttribute('r')) rowEl.setAttribute('r', String(r));
    let nextCol = 1;
    for (const c of kids(rowEl, 'c')) {
      const col = parseRef(c.getAttribute('r') || '')?.col ?? nextCol;
      nextCol = col + 1;
      if (!c.hasAttribute('r')) c.setAttribute('r', numToCol(col) + r);
      const type = c.getAttribute('t') || 'n';
      const vEl = kid(c, 'v');
      const fEl = kid(c, 'f');
      const cell = {
        t: 'n', v: null, f: null, s: Number(c.getAttribute('s') || 0), rich: null, runs: null, array: null, el: c,
      };
      if (type === 's') {
        const si = shared[Number(vEl?.textContent)];
        if (si) { cell.t = 's'; cell.v = si.text; cell.rich = si.node; }
      } else if (type === 'inlineStr') {
        const is = kid(c, 'is');
        if (is) { cell.t = 's'; cell.v = stringText(is); cell.rich = is; }
      } else if (vEl) {
        cell.t = type === 'str' ? 's' : type;
        cell.v = vEl.textContent;
      }
      if (fEl) {
        const ft = fEl.getAttribute('t');
        if (ft === 'shared') {
          const si = fEl.getAttribute('si');
          if (fEl.textContent) {
            masters.set(si, { text: fEl.textContent, row: r, col });
            cell.f = fEl.textContent;
          } else followers.push({ cell, si, row: r, col });
        } else if (ft !== 'dataTable') {
          cell.f = fEl.textContent;
          if (ft === 'array') cell.array = fEl.getAttribute('ref');
        }
      }
      if (cell.f === null && (cell.v === null || (cell.t === 's' && cell.v === '')) && !(fEl)) continue;
      if (!rows.has(r)) rows.set(r, new Map());
      rows.get(r).set(col, cell);
      maxRow = Math.max(maxRow, r);
      maxCol = Math.max(maxCol, col);
      if (++count > MAX_CELLS) throw new UserError(`${label} has more than ${MAX_CELLS.toLocaleString('en-US')} filled cells in one sheet, which this version cannot handle.`);
    }
  }
  for (const f of followers) {
    const m = masters.get(f.si);
    if (!m) continue;
    f.cell.f = translate(m.text, f.row - m.row, f.col - m.col);
  }
  if (maxRow > MAX_ROWS) throw new UserError(`${label} has data below row ${MAX_ROWS.toLocaleString('en-US')}, which this version cannot handle.`);
  return { rows, maxRow, maxCol };
}

/** Formatted runs of a rich string as XML text, or null for plain text. */
function runsXml(node, cache) {
  if (!cache.has(node)) {
    const runs = kids(node, 'r');
    cache.set(node, runs.length ? runs.map((r) => serializeXml(r, false)).join('') : null);
  }
  return cache.get(node);
}

/**
 * @param options.keepXml false to keep only the cell data (with rich text as XML text)
 *   and let the parsed XML trees go. Use it for workbooks that are never written to:
 *   a big sheet's XML tree takes over 20 times the memory of its cells.
 */
function loadWorkbook(bytes, label, { keepXml = true } = {}) {
  const files = openZip(bytes, label);
  const wbDoc = parseXml(readText(files, 'xl/workbook.xml'));
  const rels = readRels(files, 'xl/workbook.xml');

  const shared = [];
  const sstText = readText(files, rels.find((r) => r.type === 'sharedStrings')?.target ?? 'xl/sharedStrings.xml');
  if (sstText) {
    for (const si of kids(parseXml(sstText).documentElement, 'si')) shared.push({ text: stringText(si), node: si });
  }

  const runCache = new Map();
  const sheets = [];
  const sheetEls = all(wbDoc, 'sheet');
  sheetEls.forEach((el, index) => {
    const rid = el.getAttributeNS(NS_REL, 'id') || el.getAttribute('r:id');
    const rel = rels.find((r) => r.id === rid);
    if (!rel || rel.type !== 'worksheet' || !files[rel.target]) return;
    const doc = parseXml(readText(files, rel.target));
    const sheet = readSheet(doc, shared, label);
    if (!keepXml) {
      for (const cells of sheet.rows.values()) {
        for (const cell of cells.values()) {
          if (cell.rich) cell.runs = runsXml(cell.rich, runCache);
          cell.el = null;
          cell.rich = null;
        }
      }
    }
    sheets.push({
      name: el.getAttribute('name'),
      index,
      part: rel.target,
      doc: keepXml ? doc : null,
      ...sheet,
    });
  });
  if (!sheets.length) throw new UserError(`${label} has no worksheets.`);

  const names = all(wbDoc, 'definedName').map((n) => n.getAttribute('name'));
  const pr = all(wbDoc, 'workbookPr')[0];
  return {
    label,
    files, // raw parts stay: the merge reads some of theirs (tables) again
    wbDoc: keepXml ? wbDoc : null,
    rels,
    sheets,
    names,
    styles: readStyles(files),
    date1904: ['1', 'true'].includes(pr?.getAttribute('date1904')),
  };
}

module.exports = {
  loadWorkbook, readRels, readText, relsPath, parseRef, UserError,
};
