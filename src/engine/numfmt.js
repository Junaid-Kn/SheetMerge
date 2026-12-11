'use strict';
// Shows numbers the way Excel would, from a cell's number format code, so people
// recognise their data in the comparison ("15%", "$1,200.00", "2026-03-20").
// Covers the formats people actually use; anything unusual falls back to the
// plain value rather than showing something misleading.

/** Excel's built-in formats that have no code in styles.xml. Dates use ISO order. */
const BUILTIN = {
  1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00',
  14: 'yyyy-mm-dd', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'yyyy-mm-dd h:mm',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;(#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;(#,##0.00)',
  41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)', 42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', 44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@',
};

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

/** The plain value: up to 15 significant digits, like the rest of the app. */
const general = (n) => String(Number(n.toPrecision(15)));

/** Rounds half away from zero at `d` decimals without binary surprises (1.005 -> 1.01). */
function round(n, d) {
  const r = Number(`${Math.round(Number(`${Math.abs(n)}e${d}`))}e-${d}`);
  return Math.sign(n) * r;
}

/** Splits a format code into its ;-separated sections, ignoring ; inside quotes and brackets. */
function sections(code) {
  const out = [];
  let cur = '';
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '"') {
      const end = code.indexOf('"', i + 1);
      const stop = end < 0 ? code.length : end;
      cur += code.slice(i, stop + 1);
      i = stop;
    } else if (ch === '\\' || ch === '_' || ch === '*') {
      cur += code.slice(i, i + 2);
      i++;
    } else if (ch === '[') {
      const end = code.indexOf(']', i);
      const stop = end < 0 ? code.length : end;
      cur += code.slice(i, stop + 1);
      i = stop;
    } else if (ch === ';') {
      out.push(cur);
      cur = '';
    } else cur += ch;
  }
  out.push(cur);
  return out;
}

/**
 * Turns one section into parts: literal text and format tokens. Brackets give a
 * currency symbol ([$€-409] -> €), elapsed time ([h]) or are dropped (colours).
 * Returns null for things this renderer does not handle (conditions, locales it can't read).
 */
function tokenize(section) {
  const parts = [];
  const lit = (text) => parts.push({ lit: text });
  for (let i = 0; i < section.length; i++) {
    const ch = section[i];
    const rest = section.slice(i);
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      lit(section.slice(i + 1, end < 0 ? section.length : end));
      i = end < 0 ? section.length : end;
    } else if (ch === '\\') { lit(section[i + 1] ?? ''); i++; } else if (ch === '_') { lit(' '); i++; } else if (ch === '*') { i++; } else if (ch === '[') {
      const end = section.indexOf(']', i);
      const inner = section.slice(i + 1, end < 0 ? section.length : end);
      i = end < 0 ? section.length : end;
      if (/^[<>=]/.test(inner)) return null; // conditional sections
      const currency = /^\$([^-]*)/.exec(inner);
      if (currency) lit(currency[1]);
      else if (/^(h+|m+|s+)$/i.test(inner)) parts.push({ elapsed: inner[0].toLowerCase() });
      // anything else in brackets is a colour or a locale tag: not shown
    } else if (/^general/i.test(rest)) {
      parts.push({ num: 'General' });
      i += 6;
    } else if (/^(am\/pm|a\/p)/i.test(rest)) {
      const m = /^(am\/pm|a\/p)/i.exec(rest)[0];
      parts.push({ date: 'ampm', short: m.length === 3 });
      i += m.length - 1;
    } else if (/^[ymdhs]/i.test(ch)) {
      const run = /^(y+|m+|d+|h+|s+)/i.exec(rest)[0];
      parts.push({ date: run.toLowerCase() });
      i += run.length - 1;
    } else if (/[0#?]/.test(ch) || (ch === '.' && /^\.[0#?]/.test(rest))) {
      const run = /^[0#?,.]+(?:[eE][+-][0#?]+)?/.exec(rest)[0];
      parts.push({ num: run });
      i += run.length - 1;
    } else if (ch === '@') parts.push({ text: true });
    else if (ch === '%') parts.push({ percent: true });
    else lit(ch);
  }
  return parts;
}

/** A number in the pattern of one numeric token, such as "#,##0.00" or "0.00E+00". */
function formatNumber(n, pattern) {
  if (pattern === 'General') return general(n);
  const sci = /[eE][+-]/.exec(pattern);
  if (sci) {
    const [mant, exp] = pattern.split(/[eE][+-]/);
    const decimals = (mant.split('.')[1] ?? '').replace(/[^0#?]/g, '').length;
    const [m, e] = n.toExponential(decimals).split('e');
    const sign = e.startsWith('-') ? '-' : '+';
    return `${m}E${sign}${e.replace(/^[+-]/, '').padStart(exp.length, '0')}`;
  }
  let [intPat, decPat = ''] = pattern.split('.');
  let scale = 0;
  while (intPat.endsWith(',') && !decPat) { scale++; intPat = intPat.slice(0, -1); }
  const value = n / 1000 ** scale;
  const decimals = decPat.replace(/[^0#?]/g, '').length;
  const minDecimals = decPat.replace(/[^0]/g, '').length;
  const minInt = intPat.replace(/[^0]/g, '').length;
  const grouped = /[0#?],[0#?]/.test(intPat);
  let [i, d = ''] = Math.abs(round(value, decimals)).toFixed(decimals).split('.');
  d = d.replace(/0+$/, '').padEnd(minDecimals, '0');
  if (i === '0' && minInt === 0) i = '';
  i = i.padStart(minInt, '0');
  if (grouped) i = i.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return d ? `${i}.${d}` : i;
}

/** Year, month, day, hours... of an Excel serial date, including the 1900 leap-year quirk. */
function dateParts(serial, date1904) {
  if (!date1904 && serial >= 60 && serial < 61) {
    // Excel's fictitious 29 February 1900.
    const frac = serial - 60;
    return { ...timeOf(frac), y: 1900, mo: 2, d: 29, wd: 3 };
  }
  // Before 1 March 1900, Excel counts one day too many, so use a later epoch.
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : serial < 60 ? Date.UTC(1899, 11, 31) : Date.UTC(1899, 11, 30);
  const ms = Math.round(serial * 86400000);
  const dt = new Date(epoch + ms);
  if (Number.isNaN(dt.getTime())) return null;
  return {
    y: dt.getUTCFullYear(), mo: dt.getUTCMonth() + 1, d: dt.getUTCDate(), wd: dt.getUTCDay(),
    h: dt.getUTCHours(), mi: dt.getUTCMinutes(), s: dt.getUTCSeconds(), ms: dt.getUTCMilliseconds(),
  };
}

function timeOf(frac) {
  const total = Math.round(frac * 86400000);
  return {
    h: Math.floor(total / 3600000), mi: Math.floor(total / 60000) % 60, s: Math.floor(total / 1000) % 60, ms: total % 1000,
  };
}

const pad = (n, w = 2) => String(n).padStart(w, '0');

function formatDate(serial, parts, date1904) {
  const p = dateParts(serial, date1904);
  if (!p) return null;
  const hasAmPm = parts.some((t) => t.date === 'ampm');
  // Elapsed hours ([h]) count as an hour for deciding what "mm" means.
  const dateTokens = parts.map((t, k) => ({ t, k, v: t.date ?? t.elapsed }))
    .filter(({ v }) => v && v !== 'ampm');
  let out = '';
  parts.forEach((t, k) => {
    if (t.lit !== undefined) { out += t.lit; return; }
    if (t.elapsed) {
      const total = Math.abs(serial);
      if (t.elapsed === 'h') out += Math.floor(total * 24);
      else if (t.elapsed === 'm') out += Math.floor(total * 1440);
      else out += Math.floor(total * 86400);
      return;
    }
    if (t.num !== undefined) {
      // Fractions of a second after "ss", as in "mm:ss.0".
      const digits = t.num.replace(/[^0]/g, '').length;
      out += t.num.startsWith('.') ? `.${pad(Math.floor(p.ms / 10 ** (3 - Math.min(3, digits))), digits)}` : t.num;
      return;
    }
    if (!t.date) return;
    const v = t.date;
    if (v === 'ampm') { out += t.short ? (p.h < 12 ? 'A' : 'P') : (p.h < 12 ? 'AM' : 'PM'); return; }
    if (v[0] === 'y') { out += v.length <= 2 ? pad(p.y % 100) : String(p.y); return; }
    if (v[0] === 'd') {
      out += [String(p.d), pad(p.d), DAYS[p.wd].slice(0, 3)][v.length - 1] ?? DAYS[p.wd];
      return;
    }
    if (v[0] === 'h') {
      const h = hasAmPm ? ((p.h + 11) % 12) + 1 : p.h;
      out += v.length >= 2 ? pad(h) : String(h);
      return;
    }
    if (v[0] === 's') { out += v.length >= 2 ? pad(p.s) : String(p.s); return; }
    // "m" is minutes right after an hour or right before seconds, otherwise the month.
    const at = dateTokens.findIndex((x) => x.k === k);
    const prev = dateTokens[at - 1]?.v ?? '';
    const next = dateTokens[at + 1]?.v ?? '';
    if (v.length <= 2 && (prev[0] === 'h' || next[0] === 's')) {
      out += v.length === 2 ? pad(p.mi) : String(p.mi);
      return;
    }
    out += [String(p.mo), pad(p.mo), MONTHS[p.mo - 1].slice(0, 3), MONTHS[p.mo - 1], MONTHS[p.mo - 1][0]][v.length - 1] ?? MONTHS[p.mo - 1];
  });
  return out;
}

/**
 * Text Excel would show for number `n` in format `code` (or built-in `numFmtId`).
 * Falls back to the plain value when the format is General or not understood.
 */
function formatValue(n, numFmtId, code, date1904 = false) {
  if (!Number.isFinite(n)) return String(n);
  const fmt = code ?? BUILTIN[numFmtId] ?? null;
  if (!fmt || /^general$/i.test(fmt.trim())) return general(n);
  const secs = sections(fmt);
  let section = secs[0];
  let value = n;
  if (n < 0 && secs.length > 1 && secs[1] !== '') { section = secs[1]; value = -n; } else if (n === 0 && secs.length > 2 && secs[2] !== '') section = secs[2];
  const parts = tokenize(section);
  if (!parts) return general(n);
  if (parts.some((t) => t.date || t.elapsed)) {
    if (n < 0) return general(n); // Excel shows ##### for negative dates
    return formatDate(n, parts, date1904) ?? general(n);
  }
  const nums = parts.filter((t) => t.num !== undefined);
  if (nums.length !== 1 || /\//.test(section)) {
    // Text-only sections, fractions and several number blocks: plain value.
    if (!nums.length && parts.some((t) => t.text)) return parts.map((t) => (t.text ? general(n) : t.lit ?? '')).join('');
    if (!nums.length) return parts.map((t) => t.lit ?? '').join('') || general(n);
    return general(n);
  }
  const percents = parts.filter((t) => t.percent).length;
  value *= 100 ** percents;
  const sign = value < 0 && section === secs[0] ? '-' : '';
  const body = formatNumber(Math.abs(value), nums[0].num);
  // Padding from "_(" only aligns columns in Excel; it is not part of the value.
  return (sign + parts.map((t) => {
    if (t.num !== undefined) return body;
    if (t.percent) return '%';
    if (t.text) return general(n);
    return t.lit ?? '';
  }).join('')).trim();
}

module.exports = { formatValue, dateParts, BUILTIN };
