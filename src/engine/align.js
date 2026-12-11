'use strict';
// Lines up rows from two versions of a sheet, so an inserted row does not
// make every row below it look changed.
const { toRelative } = require('./formula');

const MAX_DP = 4_000_000;

/** Position-independent description of each row. */
function describe(sheet) {
  const out = [];
  for (let r = 1; r <= sheet.maxRow; r++) {
    const cells = new Map();
    for (const [col, c] of sheet.rows.get(r) ?? []) {
      cells.set(col, c.f !== null ? `=${toRelative(c.f, r, col)}` : `${c.t}:${c.v}`);
    }
    const sig = [...cells].sort((a, b) => a[0] - b[0]).map(([k, v]) => `${k}\u0001${v}`).join('\u0002');
    out.push({ row: r, cells, sig });
  }
  return out;
}

/** The first column, if it behaves like an ID column in this list of rows. */
function uniqueFirstColumn(rows) {
  let col = Infinity;
  for (const row of rows) for (const k of row.cells.keys()) col = Math.min(col, k);
  if (col === Infinity) return null;
  const values = rows.map((r) => r.cells.get(col)).filter((v) => v !== undefined && !v.startsWith('='));
  if (values.length < 4 || new Set(values).size < values.length * 0.95) return null;
  return col;
}

function similarity(a, b, key) {
  if (a.sig === b.sig) return a.sig === '' ? 0.2 : 2;
  if (!a.cells.size || !b.cells.size) return 0;
  let same = 0;
  let union = a.cells.size;
  for (const [col, v] of b.cells) {
    if (!a.cells.has(col)) union++;
    else if (a.cells.get(col) === v) same++;
  }
  if (key !== null) {
    const ka = a.cells.get(key);
    const kb = b.cells.get(key);
    // Different IDs mean different records, however similar the rest looks.
    if (ka !== undefined && kb !== undefined) return ka === kb ? 1 + same / union : 0;
  }
  const score = same / union;
  return score >= 0.34 ? score : 0;
}

/** Longest increasing run of unique rows shared by both sides (patience anchors). */
function anchors(a, b) {
  const count = (list) => {
    const m = new Map();
    list.forEach((row, i) => { if (row.sig) m.set(row.sig, m.has(row.sig) ? -1 : i); });
    return m;
  };
  const inA = count(a);
  const inB = count(b);
  const pairs = [];
  for (const [sig, i] of inA) {
    const j = inB.get(sig);
    if (i >= 0 && j !== undefined && j >= 0) pairs.push([i, j]);
  }
  pairs.sort((x, y) => x[0] - y[0]);
  const tails = [];
  const prev = new Array(pairs.length).fill(-1);
  pairs.forEach(([, j], idx) => {
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (pairs[tails[mid]][1] < j) lo = mid + 1;
      else hi = mid;
    }
    if (lo > 0) prev[idx] = tails[lo - 1];
    tails[lo] = idx;
  });
  const out = [];
  for (let k = tails.length ? tails[tails.length - 1] : -1; k >= 0; k = prev[k]) out.push(pairs[k]);
  return out.reverse();
}

function dp(a, b, key) {
  const n = a.length;
  const m = b.length;
  const score = new Float64Array((n + 1) * (m + 1));
  const at = (i, j) => i * (m + 1) + j;
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      const s = similarity(a[i], b[j], key);
      let best = Math.max(score[at(i + 1, j)], score[at(i, j + 1)]);
      if (s > 0) best = Math.max(best, s + score[at(i + 1, j + 1)]);
      score[at(i, j)] = best;
    }
  }
  const pairs = [];
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    const s = similarity(a[i], b[j], key);
    if (s > 0 && score[at(i, j)] === s + score[at(i + 1, j + 1)]) { pairs.push([i, j]); i++; j++; } else if (score[at(i, j)] === score[at(i + 1, j)]) i++;
    else j++;
  }
  return pairs;
}

const sameShape = (a, b) => a.cells.size === b.cells.size && [...a.cells.keys()].every((k) => b.cells.has(k));

/** Rows edited beyond recognition, in equal-sized gaps, are treated as edits. */
function fillGaps(a, b, pairs, key) {
  const out = [];
  let pi = 0;
  let pj = 0;
  for (const [i, j] of [...pairs, [a.length, b.length]]) {
    if (i - pi === j - pj) {
      for (let k = 0; k < i - pi; k++) {
        const x = a[pi + k];
        const y = b[pj + k];
        const differentIds = key !== null && x.cells.has(key) && y.cells.has(key) && x.cells.get(key) !== y.cells.get(key);
        if (sameShape(x, y) && !differentIds) out.push([pi + k, pj + k]);
      }
    }
    if (i < a.length) out.push([i, j]);
    pi = i + 1;
    pj = j + 1;
  }
  return out;
}

/** Returns matched index pairs [i, j], increasing in both. */
function alignRows(a, b) {
  let key = uniqueFirstColumn(a);
  if (key === null || uniqueFirstColumn(b) !== key) key = null;
  if (key !== null && Math.max(...a.map((r) => r.cells.size)) < 2) key = null;

  const pairs = [];
  let pi = 0;
  let pj = 0;
  for (const [i, j] of [...anchors(a, b), [a.length, b.length]]) {
    const ga = a.slice(pi, i);
    const gb = b.slice(pj, j);
    if (ga.length && gb.length) {
      const inner = ga.length * gb.length <= MAX_DP
        ? dp(ga, gb, key)
        : Array.from({ length: Math.min(ga.length, gb.length) }, (_, k) => [k, k]);
      for (const [x, y] of inner) pairs.push([pi + x, pj + y]);
    }
    if (i < a.length) pairs.push([i, j]);
    pi = i + 1;
    pj = j + 1;
  }
  return fillGaps(a, b, pairs, key);
}

/**
 * Builds one shared list of rows from two or three versions.
 * Each entry is { base, mine, theirs } holding row numbers or null.
 */
function mergedRows(base, mine, theirs) {
  const m = describe(mine);
  const t = describe(theirs);
  const zip = (a, b, pairs, make) => {
    const out = [];
    let i = 0;
    let j = 0;
    for (const [x, y] of [...pairs, [a.length, b.length]]) {
      while (i < x) out.push(make(a[i++], null));
      while (j < y) out.push(make(null, b[j++]));
      if (x < a.length) out.push(make(a[i++], b[j++]));
    }
    return out;
  };

  if (!base) {
    return zip(m, t, alignRows(m, t), (x, y) => ({ base: null, mine: x?.row ?? null, theirs: y?.row ?? null }));
  }

  const o = describe(base);
  const split = (side) => {
    const matched = new Map(); // base index -> side index
    const inserted = Array.from({ length: o.length + 1 }, () => []);
    let slot = 0;
    const bySide = new Map(alignRows(o, side).map(([i, j]) => [j, i]));
    side.forEach((row, j) => {
      if (bySide.has(j)) {
        matched.set(bySide.get(j), j);
        slot = bySide.get(j) + 1;
      } else inserted[slot].push(row);
    });
    return { matched, inserted };
  };
  const sm = split(m);
  const st = split(t);

  const out = [];
  for (let i = 0; i <= o.length; i++) {
    const a = sm.inserted[i];
    const b = st.inserted[i];
    // Both sides adding the identical row counts as one row.
    const same = alignRows(a, b).filter(([x, y]) => a[x].sig === b[y].sig);
    out.push(...zip(a, b, same, (x, y) => ({ base: null, mine: x?.row ?? null, theirs: y?.row ?? null })));
    if (i < o.length) {
      out.push({
        base: o[i].row,
        mine: sm.matched.has(i) ? m[sm.matched.get(i)].row : null,
        theirs: st.matched.has(i) ? t[st.matched.get(i)].row : null,
      });
    }
  }
  return out;
}

module.exports = { mergedRows, describe, alignRows };
