'use strict';

/**
 * Maps old row numbers to new ones. `table[old]` is the new row, or null if the row is gone.
 * Rows past the end of the data keep their distance from the last row.
 */
class RowMap {
  constructor(table, tail, grow = null) {
    this.grow = grow; // old last row of a list -> new last row, after rows were appended
    this.table = table; // index 0 unused
    this.max = table.length - 1;
    this.tail = tail; // new = old + tail for old > max
  }

  cell(row) {
    return row > this.max ? row + this.tail : this.table[row];
  }

  start(row) {
    for (let r = row; r <= this.max; r++) if (this.table[r] !== null) return this.table[r];
    return Math.max(row, this.max + 1) + this.tail;
  }

  end(row, first = row) {
    // Ranges covering several rows of a list stretch over rows appended to it.
    if (this.grow?.has(row) && first < row) return this.grow.get(row);
    if (row > this.max) return row + this.tail;
    for (let r = row; r >= 1; r--) if (this.table[r] !== null) return this.table[r];
    return 0;
  }

  /** A copy for charts, highlighting and the like, which should follow appended rows. */
  growing(grow) {
    return new RowMap(this.table, this.tail, grow);
  }

  get moves() {
    if (this.tail !== 0) return true;
    for (let r = 1; r <= this.max; r++) if (this.table[r] !== r) return true;
    return false;
  }
}

module.exports = { RowMap };
