'use strict';
// Finds cell references inside Excel formulas so they can be moved or compared.

const MAX_COL = 16384;
const MAX_ROW = 1048576;

const AREA = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}))?/y;
const COLS = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/y;
const ROWS = /(\$?)(\d{1,7}):(\$?)(\d{1,7})/y;
const SHEET = /([\p{L}_][\p{L}\p{N}_.]*(?::[\p{L}_][\p{L}\p{N}_.]*)?)!/uy;
const WORD = /[\p{L}\p{N}_.$\\?]+/uy;
const WORD_CHAR = /[\p{L}\p{N}_(.!\\?]/u;

function colToNum(letters) {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function numToCol(n) {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function stickyMatch(re, text, at) {
  re.lastIndex = at;
  return re.exec(text);
}

function boundaryOk(text, end) {
  return end >= text.length || !WORD_CHAR.test(text[end]);
}

function matchRef(text, at) {
  let m = stickyMatch(AREA, text, at);
  if (m && boundaryOk(text, at + m[0].length)) {
    const a = { colAbs: m[1], col: colToNum(m[2]), rowAbs: m[3], row: Number(m[4]) };
    const b = m[6] ? { colAbs: m[5], col: colToNum(m[6]), rowAbs: m[7], row: Number(m[8]) } : null;
    const valid = (p) => p.col <= MAX_COL && p.row >= 1 && p.row <= MAX_ROW;
    if (valid(a) && (!b || valid(b))) return { kind: b ? 'area' : 'cell', a, b, length: m[0].length };
  }
  m = stickyMatch(COLS, text, at);
  if (m && boundaryOk(text, at + m[0].length)) {
    const a = { colAbs: m[1], col: colToNum(m[2]) };
    const b = { colAbs: m[3], col: colToNum(m[4]) };
    if (a.col <= MAX_COL && b.col <= MAX_COL) return { kind: 'cols', a, b, length: m[0].length };
  }
  m = stickyMatch(ROWS, text, at);
  if (m && boundaryOk(text, at + m[0].length)) {
    const a = { rowAbs: m[1], row: Number(m[2]) };
    const b = { rowAbs: m[3], row: Number(m[4]) };
    if (a.row >= 1 && a.row <= MAX_ROW && b.row >= 1 && b.row <= MAX_ROW) {
      return { kind: 'rows', a, b, length: m[0].length };
    }
  }
  return null;
}

/** Returns every local reference: { start, end, sheet, kind, a, b }. `start` excludes the sheet prefix. */
function findRefs(formula) {
  const refs = [];
  const n = formula.length;
  let i = 0;
  let external = false;
  let sheet = null;
  while (i < n) {
    const ch = formula[i];
    if (ch === '"') {
      i++;
      while (i < n) {
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') { i += 2; continue; }
          break;
        }
        i++;
      }
      i++;
      sheet = null;
      continue;
    }
    if (ch === '[') {
      let depth = 0;
      const open = i;
      while (i < n) {
        if (formula[i] === '[') depth++;
        else if (formula[i] === ']') { depth--; if (depth === 0) break; }
        i++;
      }
      if (/^\d+$/.test(formula.slice(open + 1, i))) external = true;
      i++;
      continue;
    }
    if (ch === "'") {
      let name = '';
      i++;
      while (i < n) {
        if (formula[i] === "'") {
          if (formula[i + 1] === "'") { name += "'"; i += 2; continue; }
          break;
        }
        name += formula[i];
        i++;
      }
      i++;
      if (formula[i] === '!') {
        i++;
        if (name.startsWith('[')) external = true;
        sheet = name;
      }
      continue;
    }
    if (/[\p{L}\p{N}_$\\]/u.test(ch)) {
      const s = stickyMatch(SHEET, formula, i);
      if (s) {
        sheet = s[1];
        i += s[0].length;
        continue;
      }
      const ref = matchRef(formula, i);
      if (ref) {
        // 3-D references (Sheet1:Sheet3!A1) and links to other files are left alone.
        if (!external && !(sheet && sheet.includes(':'))) {
          refs.push({ start: i, end: i + ref.length, sheet, kind: ref.kind, a: ref.a, b: ref.b });
        }
        i += ref.length;
        sheet = null;
        external = false;
        continue;
      }
      const w = stickyMatch(WORD, formula, i);
      i += w ? w[0].length : 1;
      sheet = null;
      external = false;
      continue;
    }
    i++;
    sheet = null;
  }
  return refs;
}

function rewrite(formula, fn) {
  const refs = findRefs(formula);
  if (!refs.length) return formula;
  let out = '';
  let last = 0;
  for (const ref of refs) {
    const text = fn(ref);
    if (text === null || text === undefined) continue;
    out += formula.slice(last, ref.start) + text;
    last = ref.end;
  }
  return out + formula.slice(last);
}

const cellText = (p) => p.colAbs + numToCol(p.col) + p.rowAbs + p.row;

/**
 * Moves row numbers. `mapFor(sheetName)` returns a RowMap or null (leave as is).
 */
function mapRows(formula, currentSheet, mapFor) {
  return rewrite(formula, (ref) => {
    const map = mapFor(ref.sheet === null ? currentSheet : ref.sheet);
    if (!map || ref.kind === 'cols') return null;
    // Like Excel: a cell pushed below the last row is lost (#REF!), and a range
    // that runs past it is cut off at the last row.
    if (ref.kind === 'cell') {
      const row = map.cell(ref.a.row);
      return row === null || row > MAX_ROW ? '#REF!' : cellText({ ...ref.a, row });
    }
    let first = ref.a;
    let second = ref.b;
    if (first.row > second.row) [first, second] = [second, first];
    const s = map.start(first.row);
    const e = Math.min(map.end(second.row, first.row), MAX_ROW);
    if (s > e) return '#REF!';
    if (ref.kind === 'rows') return `${first.rowAbs}${s}:${second.rowAbs}${e}`;
    return `${cellText({ ...first, row: s })}:${cellText({ ...second, row: e })}`;
  });
}

/** Offsets the relative parts of a formula, as Excel does for shared formulas. */
function translate(formula, dRow, dCol) {
  const shift = (p) => ({
    ...p,
    row: p.row === undefined || p.rowAbs ? p.row : p.row + dRow,
    col: p.col === undefined || p.colAbs ? p.col : p.col + dCol,
  });
  const bad = (p) => (p.row !== undefined && (p.row < 1 || p.row > MAX_ROW))
    || (p.col !== undefined && (p.col < 1 || p.col > MAX_COL));
  return rewrite(formula, (ref) => {
    const a = shift(ref.a);
    const b = ref.b ? shift(ref.b) : null;
    if (bad(a) || (b && bad(b))) return '#REF!';
    if (ref.kind === 'cell') return cellText(a);
    if (ref.kind === 'area') return `${cellText(a)}:${cellText(b)}`;
    if (ref.kind === 'cols') return `${a.colAbs}${numToCol(a.col)}:${b.colAbs}${numToCol(b.col)}`;
    return `${a.rowAbs}${a.row}:${b.rowAbs}${b.row}`;
  });
}

/** Position-independent form, so a formula that only moved still looks the same. */
function toRelative(formula, row, col) {
  const r = (p) => (p.row === undefined ? '' : p.rowAbs ? `R${p.row}` : `R[${p.row - row}]`);
  const c = (p) => (p.col === undefined ? '' : p.colAbs ? `C${p.col}` : `C[${p.col - col}]`);
  return rewrite(formula, (ref) => r(ref.a) + c(ref.a) + (ref.b ? `:${r(ref.b)}${c(ref.b)}` : ''));
}

/**
 * When two edits of a formula differ only because both people added or removed rows,
 * returns the formula that covers both. Otherwise null. All three formulas must use
 * the same row numbering; `lacks(side, sheet, row)` says that version has no such row.
 */
function combineRanges(original, mine, theirs, currentSheet, lacks) {
  const [o, m, t] = [original, mine, theirs].map((x) => {
    const refs = findRefs(x);
    let shape = '';
    let last = 0;
    for (const r of refs) { shape += `${x.slice(last, r.start)}\u0000`; last = r.end; }
    return { refs, shape: shape + x.slice(last) };
  });
  if (o.shape !== m.shape || o.shape !== t.shape) return null;
  let i = 0;
  let failed = false;
  const out = rewrite(mine, () => {
    const [a, b, c] = [o.refs[i], m.refs[i], t.refs[i]];
    i++;
    const text = (r, src) => src.slice(r.start, r.end);
    const [ot, mt, tt] = [text(a, original), text(b, mine), text(c, theirs)];
    if (mt === tt) return mt;
    if (mt === ot) return tt;
    if (tt === ot) return mt;
    const area = [a, b, c].every((r) => r.kind === 'area' && r.a.col === a.a.col && r.b.col === a.b.col);
    // A range may only have got shorter because that person deleted the rows;
    // someone who narrowed it on purpose needs to be asked.
    const sheet = b.sheet ?? currentSheet;
    const deliberate = (side, r) => {
      for (let n = a.a.row; n < r.a.row; n++) if (!lacks(side, sheet, n)) return true;
      for (let n = r.b.row + 1; n <= a.b.row; n++) if (!lacks(side, sheet, n)) return true;
      return false;
    };
    if (!area || deliberate('mine', b) || deliberate('theirs', c)) {
      failed = true;
      return null;
    }
    return `${cellText({ ...b.a, row: Math.min(b.a.row, c.a.row) })}:${cellText({ ...b.b, row: Math.max(b.b.row, c.b.row) })}`;
  });
  return failed ? null : out;
}

/**
 * Widens the ranges of the formula being kept to take in rows its author never had,
 * but only where the other person's version of the formula covers those rows.
 */
function stretchRanges(kept, other, currentSheet, isNewToKept) {
  const a = findRefs(kept);
  const b = findRefs(other);
  if (a.length !== b.length) return kept;
  let i = 0;
  return rewrite(kept, (m) => {
    const t = b[i++];
    if (m.kind !== 'area' || t.kind !== 'area' || m.sheet !== t.sheet || m.a.col !== t.a.col || m.b.col !== t.b.col) return null;
    const sheet = m.sheet ?? currentSheet;
    let first = m.a.row;
    let last = m.b.row;
    for (let r = first - 1; r >= t.a.row && isNewToKept(sheet, r); r--) first = r;
    for (let r = last + 1; r <= t.b.row && isNewToKept(sheet, r); r++) last = r;
    return `${cellText({ ...m.a, row: first })}:${cellText({ ...m.b, row: last })}`;
  });
}

const hasExternalRef = (formula) => /(^|[^\p{L}\p{N}_])\[\d+\]|'\[\d+\]/u.test(formula);

module.exports = {
  findRefs, mapRows, translate, toRelative, combineRanges, stretchRanges, hasExternalRef, colToNum, numToCol,
};
