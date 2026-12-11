'use strict';
// Writes the merged workbook. It starts from "your copy" and edits only what has
// to change, so charts, formatting, macros and everything else stay in place.
const { zipSync, strToU8 } = require('fflate');
const { compareFiles } = require('./compare');
const {
  loadWorkbook, readRels, readText, parseRef, UserError,
} = require('./workbook');
const { parseXml, serializeXml, kids, kid, all, create } = require('./xml');
const { RowMap } = require('./rowmap');
const {
  mapRows, stretchRanges, hasExternalRef, numToCol,
} = require('./formula');

const lower = (s) => s.toLowerCase();

/** Decides the final row order of each sheet and how old row numbers move. */
function planRows(result, choices) {
  const plans = new Map();
  for (const s of result.sheets) {
    if (s.blocked) continue;
    const added = new Set();
    const deleted = new Set();
    const cells = [];
    for (const item of s.items) {
      if (choices[item.id] !== 'theirs') continue;
      if (item.type === 'rowAdd') added.add(item.index);
      else if (item.type === 'rowDelete') deleted.add(item.index);
      else cells.push(item);
    }
    const out = []; // out row number per shared index, or null
    let n = 0;
    s.rows.forEach((row, i) => {
      const keep = row.mine !== null ? !deleted.has(i) : added.has(i);
      out.push(keep ? ++n : null);
    });
    const map = (side, maxRow) => {
      const table = new Array(maxRow + 1).fill(null);
      let before = 0;
      let tail = 0;
      s.rows.forEach((row, i) => {
        if (out[i] !== null) before = out[i];
        if (row[side] === null) return;
        table[row[side]] = out[i];
        if (row[side] === maxRow) tail = before - maxRow;
      });
      return new RowMap(table, tail);
    };
    plans.set(lower(s.name), {
      sheet: s,
      added,
      deleted,
      cells,
      out,
      stretched: new Map(),
      mine: map('mine', s.mine.maxRow),
      theirs: map('theirs', s.theirs.maxRow),
    });
  }
  return plans;
}

/** Where lists got longer: your old last row -> the new last row. */
function appendedBlocks(plan) {
  const { sheet, added, out } = plan;
  const grow = new Map();
  const filled = (i) => sheet.rows[i]?.mine != null && sheet.mine.rows.has(sheet.rows[i].mine);
  for (let i = 0; i < sheet.rows.length; i++) {
    if (!filled(i) || out[i] === null) continue;
    let k = i + 1;
    let last = null;
    for (; k < sheet.rows.length; k++) {
      if (sheet.rows[k].mine !== null) break;
      if (added.has(k) && sheet.theirs.rows.has(sheet.rows[k].theirs)) last = out[k];
    }
    if (last !== null && !filled(k)) grow.set(sheet.rows[i].mine, last);
  }
  return grow;
}

/** Moves a space-separated list of ranges; ranges that no longer exist are dropped. */
function mapSqref(text, sheet, mapFor) {
  return text.trim().split(/\s+/).map((part) => mapRows(part, sheet, mapFor)).filter((p) => !p.includes('#REF!')).join(' ');
}

/** Adds number formats to the workbook's styles when an incoming value needs one. */
class Styles {
  constructor(files, theirs) {
    this.files = files;
    this.theirs = theirs;
    this.cache = new Map();
    this.doc = null;
  }

  adopt(targetIndex, theirIndex) {
    const want = this.theirs.styles[theirIndex];
    if (!want || want.numFmtId === 0) return targetIndex;
    const cacheKey = `${targetIndex}:${theirIndex}`;
    if (this.cache.has(cacheKey)) return this.cache.get(cacheKey);
    if (!this.doc) {
      const text = readText(this.files, 'xl/styles.xml');
      if (!text) return targetIndex;
      this.doc = parseXml(text);
    }
    const root = this.doc.documentElement;
    const xfs = kid(root, 'cellXfs');
    const list = xfs ? kids(xfs, 'xf') : [];
    const current = list[targetIndex];
    if (!current) return targetIndex;
    const currentId = Number(current.getAttribute('numFmtId') || 0);
    const codes = new Map();
    const numFmts = kid(root, 'numFmts');
    for (const f of numFmts ? kids(numFmts, 'numFmt') : []) codes.set(Number(f.getAttribute('numFmtId')), f.getAttribute('formatCode'));
    const currentCode = codes.get(currentId) ?? '';
    const currentIsDate = (currentId >= 14 && currentId <= 22) || (currentId >= 45 && currentId <= 47)
      || /[ymdhs]/i.test(currentCode.replace(/"[^"]*"|\[[^\]]*\]|\\./g, ''));
    // Keep your formatting unless it would show their value as the wrong kind of thing.
    if (currentId !== 0 && currentIsDate === want.isDate) return targetIndex;

    let id = want.numFmtId;
    if (want.code !== null) {
      const existing = [...codes].find(([, code]) => code === want.code);
      if (existing) [id] = existing;
      else {
        id = Math.max(163, ...codes.keys()) + 1;
        let holder = numFmts;
        if (!holder) {
          holder = create(root, 'numFmts');
          root.insertBefore(holder, root.firstChild);
        }
        const el = create(holder, 'numFmt');
        el.setAttribute('numFmtId', String(id));
        el.setAttribute('formatCode', want.code);
        holder.appendChild(el);
        holder.setAttribute('count', String(kids(holder).length));
      }
    }
    const clone = current.cloneNode(true);
    clone.setAttribute('numFmtId', String(id));
    clone.setAttribute('applyNumberFormat', '1');
    xfs.appendChild(clone);
    xfs.setAttribute('count', String(list.length + 1));
    this.cache.set(cacheKey, list.length);
    return list.length;
  }

  save() {
    if (this.doc) this.files['xl/styles.xml'] = strToU8(serializeXml(this.doc));
  }
}

function setFormula(c, text) {
  const existing = kid(c, 'f');
  if (existing && existing.textContent === text) return existing;
  let f = kid(c, 'f');
  if (!f) {
    f = create(c, 'f');
    c.insertBefore(f, c.firstChild);
  }
  while (f.firstChild) f.removeChild(f.firstChild);
  f.appendChild(c.ownerDocument.createTextNode(text));
  return f;
}

/** A saved result of a formula may now be wrong, so Excel is made to recalculate it. */
function dropCachedValue(c, formula) {
  if (hasExternalRef(formula)) return;
  const v = kid(c, 'v');
  if (v) c.removeChild(v);
  if (c.hasAttribute('t')) c.removeAttribute('t');
}

/** Replaces the content of cell element `c` with their cell, keeping your styling. */
function writeCell(c, theirCell, formula, mapRef, styles) {
  for (const child of kids(c)) if (['f', 'v', 'is'].includes(child.localName)) c.removeChild(child);
  for (const attr of ['t', 'cm', 'vm']) c.removeAttribute(attr);
  if (!theirCell) return;
  const doc = c.ownerDocument;
  const append = (name, text) => {
    const el = create(c, name);
    el.appendChild(doc.createTextNode(text));
    c.appendChild(el);
    return el;
  };
  if (formula !== null) {
    const f = append('f', formula);
    if (theirCell.array) {
      f.setAttribute('t', 'array');
      f.setAttribute('ref', mapRef(theirCell.array));
    }
    return;
  }
  if (theirCell.v === null) return;
  if (theirCell.t === 's') {
    c.setAttribute('t', 'inlineStr');
    const is = create(c, 'is');
    if (theirCell.runs) {
      // Formatted runs were kept as XML text; parse them in your copy's namespace.
      const wrapper = parseXml(`<is xmlns="${c.namespaceURI}">${theirCell.runs}</is>`).documentElement;
      for (const run of kids(wrapper, 'r')) is.appendChild(doc.importNode(run, true));
    } else {
      const t = create(is, 't');
      t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
      t.appendChild(doc.createTextNode(theirCell.v));
      is.appendChild(t);
    }
    c.appendChild(is);
    return;
  }
  if (theirCell.t !== 'n') c.setAttribute('t', theirCell.t);
  else {
    const style = styles.adopt(Number(c.getAttribute('s') || 0), theirCell.s);
    if (style) c.setAttribute('s', String(style));
  }
  append('v', theirCell.v);
}

function cellElement(rowEl, col) {
  const r = rowEl.getAttribute('r');
  for (const c of kids(rowEl, 'c')) {
    const at = parseRef(c.getAttribute('r')).col;
    if (at === col) return c;
    if (at > col) {
      const made = create(rowEl, 'c');
      made.setAttribute('r', numToCol(col) + r);
      rowEl.insertBefore(made, c);
      return made;
    }
  }
  const made = create(rowEl, 'c');
  made.setAttribute('r', numToCol(col) + r);
  rowEl.appendChild(made);
  return made;
}

/** A combined formula is written in shared row numbers; this converts it to final ones. */
function combinedFormula(item, sheetName, plans) {
  return mapRows(item.combined, sheetName, (name) => {
    const p = plans.get(lower(name));
    if (!p) return null;
    const total = p.out.reduce((n, x) => (x === null ? n : x), 0);
    return new RowMap([null, ...p.out], total - p.out.length);
  });
}

/** Whichever version of a formula is used, it must still cover the other person's rows. */
function stretchFormulas(plan, plans, mapFor, placed) {
  if (![...plans.values()].some((p) => p.added.size || p.deleted.size)) return;
  const theirMap = (name) => plans.get(lower(name))?.theirs ?? null;
  // Output rows that a given version never had.
  const missing = new Map([...plans].map(([name, p]) => {
    const sets = { mine: new Set(), theirs: new Set() };
    p.sheet.rows.forEach((row, i) => {
      if (p.out[i] === null) return;
      for (const side of ['mine', 'theirs']) if (row[side] === null) sets[side].add(p.out[i]);
    });
    return [name, sets];
  }));
  const lacks = (side) => (name, n) => missing.get(lower(name))?.[side].has(n) ?? false;
  const { sheet } = plan;
  const taken = new Set(plan.cells.filter((c) => c.combined === null).map((c) => `${c.index}:${c.col}`));
  const combined = new Set(plan.cells.filter((c) => c.combined !== null).map((c) => `${c.index}:${c.col}`));
  sheet.rows.forEach((row, i) => {
    if (row.mine === null || row.theirs === null || plan.out[i] === null) return;
    for (const [col, cell] of sheet.mine.rows.get(row.mine) ?? []) {
      const other = sheet.theirs.rows.get(row.theirs)?.get(col);
      if (cell.f === null || other?.f == null || combined.has(`${i}:${col}`)) continue;
      const mine = mapRows(cell.f, sheet.name, mapFor);
      const theirs = mapRows(other.f, sheet.name, theirMap);
      const useTheirs = taken.has(`${i}:${col}`);
      const current = useTheirs ? theirs : mine;
      const next = stretchRanges(current, useTheirs ? mine : theirs, sheet.name, lacks(useTheirs ? 'theirs' : 'mine'));
      if (next !== current) {
        setFormula(cellElement(placed.get(plan.out[i]), col), next);
        plan.stretched.set(`${i}:${col}`, next);
      }
    }
  });
}

function rewriteSheetData(ms, plan, plans, mapFor, styles) {
  const root = ms.doc.documentElement;
  const data = kid(root, 'sheetData');
  if (!data) return;

  // Give every shared formula its own text, since moving rows can split the group.
  for (const cells of ms.rows.values()) {
    for (const cell of cells.values()) {
      const f = kid(cell.el, 'f');
      if (f?.getAttribute('t') === 'shared' && cell.f !== null) {
        setFormula(cell.el, cell.f);
        for (const a of ['t', 'si', 'ref']) f.removeAttribute(a);
      }
    }
  }

  const rowMap = plan?.mine ?? null;
  const placed = new Map(); // new row number -> element
  const originals = new Map();
  const existing = kids(data, 'row');
  for (const rowEl of existing) {
    const old = Number(rowEl.getAttribute('r'));
    const now = rowMap ? rowMap.cell(old) : old;
    if (now === null) {
      data.removeChild(rowEl);
      continue;
    }
    originals.set(old, rowEl);
    if (now !== old) rowEl.setAttribute('r', String(now));
    if (rowEl.hasAttribute('spans')) rowEl.removeAttribute('spans');
    for (const c of kids(rowEl, 'c')) {
      if (now !== old) c.setAttribute('r', numToCol(parseRef(c.getAttribute('r')).col) + now);
      const f = kid(c, 'f');
      if (!f || !f.textContent) continue;
      const text = mapRows(f.textContent, ms.name, mapFor);
      if (f.getAttribute('ref')) f.setAttribute('ref', mapRows(f.getAttribute('ref'), ms.name, mapFor));
      setFormula(c, text);
      dropCachedValue(c, text);
    }
    placed.set(now, rowEl);
  }
  const fresh = new Set(); // rows created by this merge, not yet in the document

  if (plan) {
    const { sheet } = plan;
    const theirMap = (name) => plans.get(lower(name))?.theirs ?? null;
    const mapTheirs = (formula, where) => {
      const mapped = mapRows(formula, sheet.name, theirMap);
      if (mapped.includes('#REF!') && !formula.includes('#REF!')) {
        throw new UserError(`Their formula in ${sheet.name}!${where} points to a row that is not in the merged sheet. Add that row too, or keep your version of the cell.`);
      }
      return mapped;
    };
    const rowFor = (n) => {
      if (!placed.has(n)) {
        const el = create(data, 'row');
        el.setAttribute('r', String(n));
        placed.set(n, el);
        fresh.add(n);
      }
      return placed.get(n);
    };

    for (const i of [...plan.added].sort((a, b) => a - b)) {
      const row = sheet.rows[i];
      const n = plan.out[i];
      // Style new rows like the nearest row of yours above (or below) them.
      let template = null;
      for (let k = i - 1; k >= 0 && !template; k--) if (sheet.rows[k].mine !== null) template = originals.get(sheet.rows[k].mine) ?? null;
      for (let k = i + 1; k < sheet.rows.length && !template; k++) if (sheet.rows[k].mine !== null) template = originals.get(sheet.rows[k].mine) ?? null;
      const el = rowFor(n);
      if (template) {
        for (const a of ['ht', 'customHeight', 's', 'customFormat']) {
          if (template.hasAttribute(a)) el.setAttribute(a, template.getAttribute(a));
        }
        for (const c of kids(template, 'c')) {
          if (c.getAttribute('s')) cellElement(el, parseRef(c.getAttribute('r')).col).setAttribute('s', c.getAttribute('s'));
        }
      }
      for (const [col, cell] of [...(sheet.theirs.rows.get(row.theirs) ?? [])].sort((a, b) => a[0] - b[0])) {
        const formula = cell.f === null ? null : mapTheirs(cell.f, numToCol(col) + row.theirs);
        writeCell(cellElement(el, col), cell, formula, (ref) => mapRows(ref, sheet.name, theirMap), styles);
      }
    }

    for (const item of plan.cells) {
      if (item.combined !== null) {
        const c = cellElement(rowFor(plan.out[item.index]), item.col);
        for (const child of kids(c)) if (['f', 'v', 'is'].includes(child.localName)) c.removeChild(child);
        c.removeAttribute('t');
        setFormula(c, combinedFormula(item, sheet.name, plans));
        continue;
      }
      const row = sheet.rows[item.index];
      const cell = sheet.theirs.rows.get(row.theirs)?.get(item.col) ?? null;
      const formula = cell?.f != null ? mapTheirs(cell.f, numToCol(item.col) + row.theirs) : null;
      writeCell(cellElement(rowFor(plan.out[item.index]), item.col), cell, formula, (ref) => mapRows(ref, sheet.name, theirMap), styles);
    }
  }

  if (plan) stretchFormulas(plan, plans, mapFor, placed);

  // Rows already in the document are in order; slot the new ones in between.
  const ordered = [...placed.keys()].sort((a, b) => a - b);
  let after = null;
  for (let i = ordered.length - 1; i >= 0; i--) {
    const el = placed.get(ordered[i]);
    if (fresh.has(ordered[i])) data.insertBefore(el, after);
    after = el;
  }
}

function updateDimension(root) {
  const dim = kid(root, 'dimension');
  const data = kid(root, 'sheetData');
  if (!dim || !data) return;
  let minR = Infinity;
  let maxR = 0;
  let minC = Infinity;
  let maxC = 0;
  for (const row of kids(data, 'row')) {
    for (const c of kids(row, 'c')) {
      const p = parseRef(c.getAttribute('r'));
      minR = Math.min(minR, p.row);
      maxR = Math.max(maxR, p.row);
      minC = Math.min(minC, p.col);
      maxC = Math.max(maxC, p.col);
    }
  }
  if (maxR) dim.setAttribute('ref', `${numToCol(minC)}${minR}:${numToCol(maxC)}${maxR}`);
}

/** Elements with the given local names, in document order, outside sheetData. One walk. */
function outsideSheetData(root, names) {
  const found = new Map(names.map((n) => [n, []]));
  const walk = (node) => {
    for (let c = node.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      found.get(c.localName)?.push(c);
      if (c.localName !== 'sheetData') walk(c);
    }
  };
  walk(root);
  return found;
}

/** Merged cells, highlighting rules, drop-downs, filters and links. */
function updateRanges(ms, mapFor, growFor) {
  const root = ms.doc.documentElement;
  const growable = new Set(['conditionalFormatting', 'dataValidation', 'autoFilter']);
  const move = (el, attr) => {
    if (!el.hasAttribute(attr)) return true;
    const next = mapSqref(el.getAttribute(attr), ms.name, growable.has(el.localName) ? growFor : mapFor);
    if (next) el.setAttribute(attr, next);
    return Boolean(next);
  };
  const remove = (el) => {
    const parent = el.parentNode;
    parent.removeChild(el);
    if (parent !== root && !kids(parent).length) parent.parentNode.removeChild(parent);
    else if (parent.hasAttribute?.('count')) parent.setAttribute('count', String(kids(parent).length));
  };
  const rules = [
    ['mergeCell', 'ref'], ['hyperlink', 'ref'], ['conditionalFormatting', 'sqref'], ['dataValidation', 'sqref'],
    ['autoFilter', 'ref'], ['protectedRange', 'sqref'], ['ignoredError', 'sqref'], ['sortState', 'ref'], ['sortCondition', 'ref'],
  ];
  // None of these live inside sheetData (its cell formulas were handled with the
  // rows), and it holds nearly all of a big sheet's nodes, so skip it when searching.
  let found = outsideSheetData(root, rules.map(([name]) => name));
  for (const [name, attr] of rules) {
    for (const el of found.get(name)) if (el.parentNode && !move(el, attr)) remove(el);
  }
  const formulaTags = ['formula', 'formula1', 'formula2', 'f', 'sqref'];
  found = outsideSheetData(root, formulaTags);
  for (const name of formulaTags) {
    for (const el of found.get(name)) {
      if (el.parentNode.localName === 'c' || !el.textContent || kids(el).length) continue;
      const text = name === 'sqref' ? mapSqref(el.textContent, ms.name, growFor) : mapRows(el.textContent, ms.name, mapFor);
      if (text !== el.textContent) el.textContent = text;
    }
  }
}

/** Parts that hang off a sheet: pictures and charts, comments, tables, pivots. */
function updateAttached(files, ms, plan, mapFor, theirs) {
  const rowMap = plan?.mine;
  for (const rel of readRels(files, ms.part)) {
    const text = readText(files, rel.target);
    if (!text) continue;
    if (rel.type === 'vmlDrawing') {
      if (!rowMap?.moves) continue;
      // VML counts rows from zero. Excel writes the prefix "x:", but other tools pick
      // their own (openpyxl writes "ns2:"), and a note left on its old row makes Excel
      // refuse the file, so match any prefix.
      const move = (zero) => Math.max(0, rowMap.start(Number(zero) + 1) - 1);
      const next = text
        .replace(/(<(?:[\w.-]+:)?Row>)\s*(\d+)\s*(<\/(?:[\w.-]+:)?Row>)/g, (_, a, r, b) => a + move(r) + b)
        .replace(/(<(?:[\w.-]+:)?Anchor>)([^<]*)(<\/(?:[\w.-]+:)?Anchor>)/g, (_, a, body, b) => {
          const n = body.split(',').map((x) => x.trim());
          if (n.length === 8) { n[2] = move(n[2]); n[6] = move(n[6]); }
          return a + n.join(', ') + b;
        });
      files[rel.target] = strToU8(next);
      continue;
    }
    if (!['drawing', 'comments', 'threadedComment', 'table', 'pivotTable'].includes(rel.type)) continue;
    const doc = parseXml(text);
    const root = doc.documentElement;
    const moveRef = (el, attr = 'ref') => {
      if (!el.hasAttribute(attr)) return;
      const next = mapRows(el.getAttribute(attr), ms.name, mapFor);
      if (!next.includes('#REF!')) el.setAttribute(attr, next);
    };
    if (rel.type === 'drawing' && rowMap) {
      for (const marker of [...all(root, 'from'), ...all(root, 'to')]) {
        const row = kid(marker, 'row');
        if (row) row.textContent = String(Math.max(0, rowMap.start(Number(row.textContent) + 1) - 1));
      }
    } else if (rel.type === 'comments' || rel.type === 'threadedComment') {
      for (const el of [...all(root, 'comment'), ...all(root, 'threadedComment')]) {
        if (!el.hasAttribute('ref')) continue;
        const next = mapRows(el.getAttribute('ref'), ms.name, mapFor);
        if (next.includes('#REF!')) el.parentNode.removeChild(el);
        else el.setAttribute('ref', next);
      }
    } else if (rel.type === 'table') {
      moveRef(root);
      for (const el of [...all(root, 'autoFilter'), ...all(root, 'sortState'), ...all(root, 'sortCondition')]) moveRef(el);
      for (const el of [...all(root, 'calculatedColumnFormula'), ...all(root, 'totalsRowFormula')]) {
        el.textContent = mapRows(el.textContent, ms.name, mapFor);
      }
      if (plan) growTable(root, ms, plan, theirs);
      syncHeaders(root, ms);
    } else if (rel.type === 'pivotTable') {
      for (const el of all(root, 'location')) moveRef(el);
    }
    files[rel.target] = strToU8(serializeXml(doc));
  }
}

/** If rows were appended below a table that their copy had extended, extend yours too. */
function growTable(root, ms, plan, theirs) {
  const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(root.getAttribute('ref') || '');
  if (!m || root.getAttribute('totalsRowCount') > '0') return;
  const name = root.getAttribute('name');
  for (const rel of readRels(theirs.files, plan.sheet.theirs.part)) {
    if (rel.type !== 'table') continue;
    const other = parseXml(readText(theirs.files, rel.target)).documentElement;
    if (other.getAttribute('name') !== name) continue;
    const t = /:[A-Z]+(\d+)$/.exec(other.getAttribute('ref') || '');
    if (!t) return;
    const end = plan.theirs.end(Number(t[1]));
    if (end <= Number(m[4])) return;
    const ref = `${m[1]}${m[2]}:${m[3]}${end}`;
    root.setAttribute('ref', ref);
    for (const f of all(root, 'autoFilter')) f.setAttribute('ref', ref);
  }
}

/** Excel reports a damaged file if a table's column names differ from its header cells. */
function syncHeaders(root, ms) {
  if (root.getAttribute('headerRowCount') === '0') return;
  const start = parseRef((root.getAttribute('ref') || '').split(':')[0]);
  const data = kid(ms.doc.documentElement, 'sheetData');
  if (!start || !data) return;
  const row = kids(data, 'row').find((r) => Number(r.getAttribute('r')) === start.row);
  if (!row) return;
  all(root, 'tableColumn').forEach((column, i) => {
    const c = kids(row, 'c').find((x) => parseRef(x.getAttribute('r')).col === start.col + i);
    // Only cells this merge rewrote are inline strings that can differ.
    if (c?.getAttribute('t') === 'inlineStr') column.setAttribute('name', kid(c, 'is').textContent);
  });
}

function updateWorkbookParts(files, wb, mapFor) {
  for (const part of Object.keys(files)) {
    const isChart = /^xl\/charts\/chart(Ex)?\d*\.xml$/i.test(part);
    const isPivot = /^xl\/pivotCache\/pivotCacheDefinition\d*\.xml$/.test(part);
    if (!isChart && !isPivot) continue;
    const doc = parseXml(readText(files, part));
    let changed = false;
    if (isChart) {
      for (const f of all(doc, 'f')) {
        const next = mapRows(f.textContent, '', mapFor);
        if (next !== f.textContent) { f.textContent = next; changed = true; }
      }
    } else {
      for (const src of all(doc, 'worksheetSource')) {
        if (!src.hasAttribute('ref') || !src.hasAttribute('sheet')) continue;
        const next = mapRows(src.getAttribute('ref'), src.getAttribute('sheet'), mapFor);
        if (next !== src.getAttribute('ref') && !next.includes('#REF!')) { src.setAttribute('ref', next); changed = true; }
      }
    }
    if (changed) files[part] = strToU8(serializeXml(doc));
  }

  const sheetNames = all(wb.wbDoc, 'sheet').map((s) => s.getAttribute('name'));
  for (const name of all(wb.wbDoc, 'definedName')) {
    const local = name.getAttribute('localSheetId');
    const scope = local ? sheetNames[Number(local)] : '';
    const next = mapRows(name.textContent, scope, mapFor);
    if (next !== name.textContent) name.textContent = next;
  }
  const root = wb.wbDoc.documentElement;
  let calc = kid(root, 'calcPr');
  if (!calc) {
    calc = create(root, 'calcPr');
    const after = kid(root, 'definedNames') || kid(root, 'sheets');
    root.insertBefore(calc, after.nextSibling);
  }
  calc.setAttribute('fullCalcOnLoad', '1');
  files['xl/workbook.xml'] = strToU8(serializeXml(wb.wbDoc));

  // The calculation chain lists formula positions; Excel rebuilds it when absent.
  const chain = wb.rels.find((r) => r.type === 'calcChain');
  if (chain) {
    delete files[chain.target];
    for (const [part, tag, test] of [
      ['xl/_rels/workbook.xml.rels', 'Relationship', (e) => e.getAttribute('Id') === chain.id],
      ['[Content_Types].xml', 'Override', (e) => e.getAttribute('PartName') === `/${chain.target}`],
    ]) {
      const doc = parseXml(readText(files, part));
      for (const el of all(doc, tag)) if (test(el)) el.parentNode.removeChild(el);
      files[part] = strToU8(serializeXml(doc));
    }
  }
}

/** Reopens the result and checks that every change you accepted is really there. */
function verify(bytes, result, plans) {
  const out = loadWorkbook(bytes, 'The merged file', { keepXml: false });
  for (const plan of plans.values()) {
    const sheet = out.sheets.find((s) => lower(s.name) === lower(plan.sheet.name));
    const check = (index, col) => {
      const theirCell = plan.sheet.theirs.rows.get(plan.sheet.rows[index].theirs)?.get(col) ?? null;
      const got = sheet.rows.get(plan.out[index])?.get(col) ?? null;
      let ok;
      if (!theirCell || (theirCell.f === null && (theirCell.v === null || theirCell.v === ''))) ok = !got || (got.f === null && !got.v);
      else if (theirCell.f !== null) ok = got?.f === (plan.stretched.get(`${index}:${col}`) ?? mapRows(theirCell.f, plan.sheet.name, (n) => plans.get(lower(n))?.theirs));
      else ok = got?.v === theirCell.v;
      if (!ok) throw new Error(`Safety check failed at ${plan.sheet.name}!${numToCol(col)}${plan.out[index]}. Nothing was saved.`);
    };
    for (const item of plan.cells) {
      if (item.combined === null) check(item.index, item.col);
      else if (sheet.rows.get(plan.out[item.index])?.get(item.col)?.f !== combinedFormula(item, plan.sheet.name, plans)) {
        throw new Error('Safety check failed on a combined formula. Nothing was saved.');
      }
    }
    for (const index of plan.added) {
      for (const col of plan.sheet.theirs.rows.get(plan.sheet.rows[index].theirs)?.keys() ?? []) check(index, col);
    }
  }
}

/**
 * @param choices { [itemId]: 'mine' | 'theirs' } — every item needs one.
 * @returns the merged workbook as bytes.
 */
function mergeFiles(mineBytes, theirsBytes, baseBytes, choices) {
  return mergeResult(compareFiles(mineBytes, theirsBytes, baseBytes), mineBytes, choices);
}

/** Like mergeFiles, for a comparison already made. It edits `result`, so use each only once. */
function mergeResult(result, mineBytes, choices) {
  for (const s of result.sheets) {
    for (const item of s.items) {
      const choice = choices[item.id];
      if (choice !== 'mine' && choice !== 'theirs') throw new UserError(`${s.name}: ${item.address} still needs a decision.`);
      if (choice === 'theirs' && item.problem) throw new UserError(`${s.name}!${item.address}: ${item.problem}`);
    }
  }
  const plans = planRows(result, choices);
  const changed = [...plans.values()].some((p) => p.cells.length || p.added.size || p.deleted.size);
  if (!changed) return mineBytes; // Nothing to apply: the result is your copy, untouched.

  const wb = result.mine;
  const files = { ...wb.files };
  const styles = new Styles(files, result.theirs);
  const mapFor = (name) => plans.get(lower(name))?.mine ?? null;
  const grown = new Map([...plans].map(([name, p]) => [name, p.mine.growing(appendedBlocks(p))]));
  const growFor = (name) => grown.get(lower(name)) ?? null;
  for (const ms of wb.sheets) {
    const plan = plans.get(lower(ms.name)) ?? null;
    rewriteSheetData(ms, plan, plans, mapFor, styles);
    updateRanges(ms, mapFor, growFor);
    updateDimension(ms.doc.documentElement);
    updateAttached(files, ms, plan, mapFor, result.theirs);
    files[ms.part] = strToU8(serializeXml(ms.doc));
  }
  updateWorkbookParts(files, wb, growFor);
  styles.save();
  const bytes = zipSync(files, { level: 6 });
  verify(bytes, result, plans);
  return bytes;
}

module.exports = { mergeFiles, mergeResult };
