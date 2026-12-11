'use strict';
// Expected strings are what Excel (en-US) shows for each value and format.
const test = require('node:test');
const assert = require('node:assert');
const { formatValue } = require('../src/engine/numfmt');

const f = (n, code, id = 164, d1904 = false) => formatValue(n, id, code, d1904);

test('plain and built-in number formats', () => {
  assert.strictEqual(f(1234.5, null, 0), '1234.5');
  assert.strictEqual(f(0.1 + 0.2, null, 0), '0.3');
  assert.strictEqual(f(1234.5, null, 1), '1235');
  assert.strictEqual(f(1234.5, null, 2), '1234.50');
  assert.strictEqual(f(1234567.891, null, 4), '1,234,567.89');
  assert.strictEqual(f(0.15, null, 9), '15%');
  assert.strictEqual(f(0.1234, null, 10), '12.34%');
  assert.strictEqual(f(12345, null, 11), '1.23E+04');
  assert.strictEqual(f(-1234, null, 37), '(1,234)');
  // Accounting formats pad with "* " to the column width; the text itself has no gap.
  assert.strictEqual(f(1200, null, 44), '$1,200.00');
  assert.strictEqual(f(-1200, null, 44), '$(1,200.00)');
  assert.strictEqual(f(0, null, 44), '$-');
});

test('custom number formats', () => {
  assert.strictEqual(f(1200, '"$"#,##0.00'), '$1,200.00');
  assert.strictEqual(f(1200, '[$€-407] #,##0.00'), '€ 1,200.00');
  assert.strictEqual(f(-5, '#,##0;[Red]-#,##0'), '-5');
  assert.strictEqual(f(-5, '0.0;(0.0)'), '(5.0)');
  assert.strictEqual(f(0, '0.0;(0.0);"zero"'), 'zero');
  assert.strictEqual(f(1.005, '0.00'), '1.01');
  assert.strictEqual(f(2.5, '0'), '3');
  assert.strictEqual(f(0.5, '#.00'), '.50');
  assert.strictEqual(f(1.5, '0.##'), '1.5');
  assert.strictEqual(f(1234567, '#,##0,"K"'), '1,235K');
  assert.strictEqual(f(7, '000'), '007');
  assert.strictEqual(f(3, '0 "items"'), '3 items');
  assert.strictEqual(f(42, 'General'), '42');
  assert.strictEqual(f(-42, 'General;(General)'), '(42)');
  assert.strictEqual(f(150, '[>100]"big";"small"'), '150', 'conditions fall back to the plain value');
  assert.strictEqual(f(0.25, '# ?/?'), '0.25', 'fractions fall back to the plain value');
});

test('dates and times', () => {
  assert.strictEqual(f(46101, 'yyyy-mm-dd'), '2026-03-20');
  assert.strictEqual(f(46101, 'm/d/yyyy'), '3/20/2026');
  assert.strictEqual(f(46101, 'dd mmm yyyy'), '20 Mar 2026');
  assert.strictEqual(f(46101, 'dddd, mmmm d'), 'Friday, March 20');
  assert.strictEqual(f(46101, null, 14), '2026-03-20');
  assert.strictEqual(f(46101.75, null, 22), '2026-03-20 18:00');
  assert.strictEqual(f(0.75, 'h:mm AM/PM'), '6:00 PM');
  assert.strictEqual(f(0.5 + 30 / 1440, 'hh:mm:ss'), '12:30:00');
  assert.strictEqual(f(1.5, '[h]:mm'), '36:00');
  assert.strictEqual(f(46101, 'mmm-yy'), 'Mar-26');
});

test('dates in early 1900 follow Excel, including its 29 February 1900', () => {
  assert.strictEqual(f(1, 'yyyy-mm-dd'), '1900-01-01');
  assert.strictEqual(f(59, 'yyyy-mm-dd'), '1900-02-28');
  assert.strictEqual(f(60, 'yyyy-mm-dd'), '1900-02-29');
  assert.strictEqual(f(61, 'yyyy-mm-dd'), '1900-03-01');
  assert.strictEqual(f(0, 'yyyy-mm-dd', 164, true), '1904-01-01');
  assert.strictEqual(f(1, 'yyyy-mm-dd', 164, true), '1904-01-02');
});
