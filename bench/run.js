'use strict';
// Times compare and merge on large workbooks: node bench/run.js DIR [--two]
const fs = require('node:fs');
const path = require('node:path');
const { compareFiles } = require('../src/engine/compare');
const { mergeResult } = require('../src/engine/apply');

const dir = process.argv[2];
const two = process.argv.includes('--two');
const read = (n) => new Uint8Array(fs.readFileSync(path.join(dir, n)));
const [mine, theirs, base] = [read('mine.xlsx'), read('theirs.xlsx'), two ? null : read('base.xlsx')];
const mb = () => `${Math.round(process.memoryUsage().rss / 1e6)} MB`;

let t = performance.now();
const result = compareFiles(mine, theirs, base);
const items = result.sheets.flatMap((s) => s.items);
console.log(`compare: ${((performance.now() - t) / 1000).toFixed(2)} s, ${items.length} differences, rss ${mb()}`);

const choices = Object.fromEntries(items.map((i) => [i.id, i.def ?? 'theirs']));
t = performance.now();
// The app saves from the comparison it already has, so time only that step.
const out = mergeResult(result, mine, choices);
console.log(`save:    ${((performance.now() - t) / 1000).toFixed(2)} s, ${(out.length / 1e6).toFixed(2)} MB out, rss ${mb()}`);
if (process.env.BENCH_OUT) fs.writeFileSync(process.env.BENCH_OUT, out);
