'use strict';
const test = require('node:test');
const assert = require('node:assert');
const { mapRows } = require('../src/engine/formula');
const { RowMap } = require('../src/engine/rowmap');

// One row inserted above row 3 of sheet S: rows 3.. move down by one.
const insertAt3 = new RowMap([null, 1, 2, 4, 5], 1);
const move = (formula) => mapRows(formula, 'S', (name) => (name === 'S' ? insertAt3 : null));

test('references pushed past the last row behave like Excel', () => {
  assert.strictEqual(move('A1048576'), '#REF!');
  assert.strictEqual(move('$B$1048576+1'), '#REF!+1');
  assert.strictEqual(move('SUM(A2:A1048576)'), 'SUM(A2:A1048576)');
  assert.strictEqual(move('SUM(A5:A1048576)'), 'SUM(A6:A1048576)');
  assert.strictEqual(move('SUM(1048576:1048576)'), 'SUM(#REF!)');
  assert.strictEqual(move('SUM(5:1048576)'), 'SUM(6:1048576)');
  assert.strictEqual(move('A1048575'), 'A1048576');
});
