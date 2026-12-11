'use strict';
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const log = require('../src/app/log');

test('the log never records file paths', () => {
  assert.strictEqual(log.scrub('open C:\\Users\\ana\\Desktop\\budget 2026.xlsx failed'), 'open <path> 2026.xlsx failed');
  assert.strictEqual(log.scrub('at \\\\server\\share\\x.xlsx'), 'at <path>');
  assert.strictEqual(log.scrub("ENOENT: '/Users/ana/q.xlsx'"), "ENOENT: '<path>'");
  assert.strictEqual(log.scrub('at apply.js:12 (/home/ana/app/src/x.js:3:1)'), 'at apply.js:12 (<path>)');
  assert.strictEqual(log.scrub('compare 3-way: 12 KB / 14 KB'), 'compare 3-way: 12 KB / 14 KB');
});

test('the log writes lines and starts over after 1 MB', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-log-'));
  try {
    const file = log.init(dir);
    log.info('hello');
    log.error('boom', 'Error: x\n    at C:\\a\\b.js:1:1');
    const text = fs.readFileSync(file, 'utf8');
    assert.match(text, /INFO  hello\n/);
    assert.match(text, /ERROR boom\n {2}Error: x\n {6}at <path>\n/);
    fs.appendFileSync(file, 'x'.repeat(1024 * 1024 + 1));
    log.init(dir);
    assert.ok(fs.existsSync(path.join(dir, 'sheetmerge.old.log')));
    assert.ok(!fs.existsSync(file) || fs.statSync(file).size === 0);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
