'use strict';
const { loadWorkbook, UserError } = require('./workbook');
const { mergedRows, describe } = require('./align');
const { RowMap } = require('./rowmap');
const {
  mapRows, findRefs, hasExternalRef, combineRanges, numToCol,
} = require('./formula');
const { formatValue } = require('./numfmt');

const MAX_ITEMS = 20000;
const lower = (s) => s.toLowerCase();
/** INDIRECT builds a reference from text and OFFSET from row counts: neither follows inserted or removed rows. */
const usesTextReference = (formula) => /(^|[^\w.])(?:_xlfn\.)?(INDIRECT|OFFSET)\s*\(/i.test(formula.replace(/"[^"]*"/g, '""'));
const findSheet = (wb, name) => wb?.sheets.find((s) => lower(s.name) === lower(name)) ?? null;

function normalValue(cell) {
  if (cell.t === 'n') return `n:${Number(Number(cell.v).toPrecision(15))}`;
  return `${cell.t}:${cell.v}`;
}

/** What a person sees in the comparison list. */
function display(cell, wb) {
  if (!cell) return '';
  if (cell.f !== null) return `=${cell.f}`;
  if (cell.v === null) return '';
  if (cell.t === 'b') return cell.v === '1' ? 'TRUE' : 'FALSE';
  if (cell.t === 'n') {
    // As Excel shows it: "15%", "$1,200.00", "2026-03-20".
    const style = wb.styles[cell.s];
    return formatValue(Number(cell.v), style?.numFmtId ?? 0, style?.code ?? null, wb.date1904);
  }
  return cell.v;
}

/** True when columns appear to have been inserted or removed, which this version cannot merge. */
function columnsShifted(mine, theirs, rows) {
  const m = describe(mine);
  const t = describe(theirs);
  const header = (list) => list.find((r) => r.cells.size > 1);
  const hm = header(m);
  const ht = header(t);
  if (hm && ht) {
    const places = new Map([...ht.cells].map(([col, v]) => [v, col]));
    let moved = 0;
    for (const [col, v] of hm.cells) {
      if (v.startsWith('s:') && places.has(v) && places.get(v) !== col && ht.cells.get(col) !== v) moved++;
    }
    if (moved) return true;
  }
  let differing = 0;
  let shifted = 0;
  for (const row of rows) {
    if (row.mine === null || row.theirs === null) continue;
    const a = m[row.mine - 1].cells;
    const b = t[row.theirs - 1].cells;
    for (const [col, v] of a) {
      if (b.get(col) === v || v.startsWith('=')) continue;
      differing++;
      if (b.get(col + 1) === v || b.get(col - 1) === v) shifted++;
    }
  }
  return shifted >= 4 && shifted > differing * 0.6;
}

/** Maps a version's row numbers into the shared row list. */
function toShared(rows, side, maxRow) {
  const table = new Array(maxRow + 1).fill(null);
  rows.forEach((row, i) => { if (row[side] !== null) table[row[side]] = i + 1; });
  return new RowMap(table, maxRow ? table[maxRow] - maxRow : 0);
}

/** Sheets are matched by name, so two files with no sheet name in common are not copies of one workbook. */
function sameWorkbook(mine, other, label) {
  if (mine.sheets.some((s) => findSheet(other, s.name))) return;
  const names = (wb) => {
    const list = wb.sheets.map((s) => `"${s.name}"`);
    return list.length > 4 ? `${list.slice(0, 4).join(', ')} and ${list.length - 4} more` : list.join(', ');
  };
  throw new UserError(`${label} has no sheet with the same name as a sheet in your copy, so these do not look like copies of the same workbook. `
    + `Your copy has ${names(mine)}; ${lower(label)} has ${names(other)}. `
    + 'SheetMerge needs copies of one workbook, matching sheets by name. If a sheet was only renamed, give it the same name in both files first.');
}

function compareWorkbooks(mine, theirs, base) {
  if (mine.date1904 !== theirs.date1904 || (base && base.date1904 !== mine.date1904)) {
    throw new UserError('These workbooks use different date systems (1900 and 1904), so dates cannot be merged safely.');
  }
  sameWorkbook(mine, theirs, 'Their copy');
  if (base) sameWorkbook(mine, base, 'The original');
  const warnings = [];
  const sheets = [];
  const maps = { mine: new Map(), theirs: new Map(), base: new Map() };

  for (const ms of mine.sheets) {
    const ts = findSheet(theirs, ms.name);
    if (!ts) continue;
    const bs = findSheet(base, ms.name);
    const rows = mergedRows(bs, ms, ts);
    const blocked = columnsShifted(ms, ts, rows);
    sheets.push({ name: ms.name, mine: ms, theirs: ts, base: bs, rows, blocked, items: [], keptMine: 0 });
    if (!blocked) {
      maps.mine.set(lower(ms.name), toShared(rows, 'mine', ms.maxRow));
      maps.theirs.set(lower(ms.name), toShared(rows, 'theirs', ts.maxRow));
      if (bs) maps.base.set(lower(ms.name), toShared(rows, 'base', bs.maxRow));
    }
  }

  for (const ts of theirs.sheets) {
    if (!findSheet(mine, ts.name)) warnings.push(`The sheet "${ts.name}" exists only in their copy. It will NOT be added; copy it over in Excel if you need it.`);
  }
  const macros = (wb) => wb.files?.['xl/vbaProject.bin'] ?? null;
  const [myMacros, theirMacros] = [macros(mine), macros(theirs)];
  if (theirMacros && !myMacros) {
    warnings.push('Their copy has macros and yours does not. Macros are not brought over: the merged file keeps your copy\'s (none). Save as .xlsm from their copy in Excel if you need them.');
  } else if (theirMacros && myMacros && Buffer.compare(Buffer.from(theirMacros), Buffer.from(myMacros)) !== 0) {
    warnings.push('The macros differ between the copies. The merged file keeps your copy\'s macros unchanged.');
  }
  for (const s of sheets.filter((x) => x.blocked)) {
    warnings.push(`"${s.name}": columns were inserted, removed or moved. This sheet is left exactly as in your copy.`);
  }

  const myNames = new Set(mine.names.map(lower));
  const newNames = theirs.names.filter((n) => !myNames.has(lower(n)));
  const blockedNames = new Set(sheets.filter((s) => s.blocked).map((s) => lower(s.name)));

  /** Why one of their formulas cannot be copied across safely, if it cannot. */
  function formulaProblem(formula, sheetName) {
    if (hasExternalRef(formula)) return 'Their formula links to another file. Copy it over in Excel.';
    for (const ref of findRefs(formula)) {
      const target = ref.sheet ?? sheetName;
      if (!findSheet(mine, target)) return `Their formula uses the sheet "${target}", which your copy does not have.`;
      if (blockedNames.has(lower(target)) && lower(target) !== lower(sheetName)) return `Their formula uses "${target}", whose columns differ between copies.`;
    }
    const bare = formula.replace(/"[^"]*"/g, '');
    for (const name of newNames) {
      const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      if (new RegExp(`(^|[^\\p{L}\\p{N}_.])${escaped}($|[^\\p{L}\\p{N}_.(!])`, 'iu').test(bare)) {
        return `Their formula uses the name "${name}", which your copy does not have.`;
      }
    }
    return null;
  }

  const lacks = (side, name, n) => {
    const row = sheets.find((x) => lower(x.name) === lower(name))?.rows[n - 1];
    return Boolean(row) && row[side] === null;
  };

  let nextId = 0;
  let total = 0;
  for (const s of sheets) {
    if (s.blocked) continue;
    const cellAt = (side, row, col) => (row === null ? null : s[side]?.rows.get(row)?.get(col) ?? null);
    const key = (side, row, col) => {
      const c = cellAt(side, row, col);
      if (!c) return '';
      if (c.f === null) return c.v === null ? '' : normalValue(c);
      return `=${mapRows(c.f, s.name, (n) => maps[side].get(lower(n)))}`;
    };
    const colsOf = (side, row) => (row === null ? [] : [...(s[side]?.rows.get(row)?.keys() ?? [])]);
    const unionCols = (row) => [...new Set([...colsOf('mine', row.mine), ...colsOf('theirs', row.theirs), ...colsOf('base', row.base)])].sort((a, b) => a - b);
    const changedFromBase = (side, row) => unionCols(row).some((c) => key(side, row[side], c) !== key('base', row.base, c));
    const preview = (side, row) => colsOf(side, row).sort((a, b) => a - b)
      .map((col) => ({ col: numToCol(col), text: display(cellAt(side, row, col), side === 'mine' ? mine : theirs) }))
      .filter((c) => c.text !== '');

    const add = (item) => {
      if (++total > MAX_ITEMS) throw new UserError(`These files have more than ${MAX_ITEMS.toLocaleString('en-US')} differences. They may not be two copies of the same workbook.`);
      const def = ['theirs', 'combined'].includes(item.kind) && !item.problem ? 'theirs' : null;
      s.items.push({ id: nextId++, sheet: s.name, def, problem: null, ...item });
    };

    s.rows.forEach((row, i) => {
      const threeWay = Boolean(s.base);
      if (row.mine !== null && row.theirs !== null) {
        for (const col of unionCols(row)) {
          const m = key('mine', row.mine, col);
          const t = key('theirs', row.theirs, col);
          if (m === t) continue;
          let kind = 'choose';
          let combined = null;
          if (threeWay) {
            const o = row.base === null ? null : key('base', row.base, col);
            if (o === t) { s.keptMine++; continue; }
            kind = o === m ? 'theirs' : 'conflict';
            if (kind === 'conflict' && o?.startsWith('=') && m.startsWith('=') && t.startsWith('=')) {
              const both = combineRanges(o.slice(1), m.slice(1), t.slice(1), s.name, lacks);
              if (both !== null && `=${both}` === m) { s.keptMine++; continue; }
              if (both !== null && `=${both}` !== t) { kind = 'combined'; combined = both; }
              else if (both !== null) kind = 'theirs';
            }
          }
          const tc = cellAt('theirs', row.theirs, col);
          const problem = tc?.f != null ? formulaProblem(tc.f, s.name) : null;
          add({
            type: 'cell',
            kind: problem && kind !== 'choose' ? 'conflict' : kind,
            problem,
            combined: problem ? null : combined,
            index: i,
            col,
            address: numToCol(col) + row.mine,
            base: row.base === null ? null : display(cellAt('base', row.base, col), base),
            mine: display(cellAt('mine', row.mine, col), mine),
            theirs: display(tc, theirs),
          });
        }
      } else if (row.theirs !== null) {
        const cells = preview('theirs', row.theirs);
        let kind = threeWay ? 'theirs' : 'choose';
        if (threeWay && row.base !== null) {
          if (!changedFromBase('theirs', row)) { s.keptMine++; return; }
          kind = 'conflict';
        }
        if (!cells.length && !threeWay) return;
        const problem = [...(s.theirs.rows.get(row.theirs)?.values() ?? [])]
          .map((c) => (c.f != null ? formulaProblem(c.f, s.name) : null)).find(Boolean) ?? null;
        add({
          type: 'rowAdd',
          kind: problem && kind === 'theirs' ? 'conflict' : kind,
          problem,
          index: i,
          address: `Row ${row.theirs} (theirs)`,
          cells,
          deletedByMe: row.base !== null,
        });
      } else if (row.mine !== null) {
        let kind = 'choose';
        if (threeWay) {
          if (row.base === null) { s.keptMine++; return; }
          kind = changedFromBase('mine', row) ? 'conflict' : 'theirs';
        }
        const cells = preview('mine', row.mine);
        if (!cells.length && !threeWay) return;
        add({
          type: 'rowDelete', kind, index: i, address: `Row ${row.mine}`, cells, deletedByThem: row.base !== null,
        });
      }
    });

    const sig = (item) => JSON.stringify(item.cells);
    const added = new Set(s.items.filter((x) => x.type === 'rowAdd' && x.cells.length > 1).map(sig));
    if (s.items.filter((x) => x.type === 'rowDelete' && added.has(sig(x))).length >= 2) {
      warnings.push(`"${s.name}": rows seem to have been re-sorted. Check this sheet carefully, or sort both copies the same way first.`);
    }
  }

  const moving = sheets.filter((s) => s.items.some((x) => x.type === 'rowAdd' || x.type === 'rowDelete'));
  if (moving.length) {
    const found = new Set();
    for (const wb of [mine, theirs]) {
      for (const sh of wb.sheets) {
        for (const [r, cols] of sh.rows) {
          for (const [col, c] of cols) {
            if (c.f != null && usesTextReference(c.f)) found.add(`${sh.name}!${numToCol(col)}${r}`);
          }
        }
      }
    }
    if (found.size) {
      const list = [...found];
      const where = list.slice(0, 3).join(', ') + (list.length > 3 ? ` and ${list.length - 3} more` : '');
      warnings.push(`Some formulas use INDIRECT or OFFSET (${where}). Excel does not update the text or row counts inside them when rows are added or removed, so after merging they may point at the wrong row. Check them in Excel.`);
    }
  }

  return { mine, theirs, base, sheets, warnings };
}

function compareFiles(mineBytes, theirsBytes, baseBytes) {
  return compareWorkbooks(
    loadWorkbook(mineBytes, 'Your copy'),
    // Only your copy is written to; the others are read for their cell data.
    loadWorkbook(theirsBytes, 'Their copy', { keepXml: false }),
    baseBytes ? loadWorkbook(baseBytes, 'The original', { keepXml: false }) : null,
  );
}

/** The plain-data version of a comparison, safe to send to the window. */
function summarize(result) {
  return {
    threeWay: Boolean(result.base),
    warnings: result.warnings,
    sheets: result.sheets.map((s) => ({
      name: s.name, blocked: s.blocked, keptMine: s.keptMine, items: s.items,
    })),
  };
}

module.exports = { compareFiles, compareWorkbooks, summarize, display };
