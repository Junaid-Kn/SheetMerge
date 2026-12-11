'use strict';
// A small log for diagnosing problems. It records sizes, timings, counts and error
// details, never file names, paths or cell contents, so it is safe to attach to a
// bug report. One file, moved aside when it passes 1 MB.
const fs = require('node:fs');
const path = require('node:path');

const MAX_BYTES = 1024 * 1024;
let file = null;

function init(dir) {
  try {
    fs.mkdirSync(dir, { recursive: true });
    file = path.join(dir, 'sheetmerge.log');
    if (fs.existsSync(file) && fs.statSync(file).size > MAX_BYTES) {
      fs.renameSync(file, path.join(dir, 'sheetmerge.old.log'));
    }
  } catch {
    file = null; // logging must never stop the app
  }
  return file;
}

/** Removes anything that looks like a file path from text bound for the log. */
function scrub(text) {
  return String(text)
    .replace(/[A-Za-z]:\\[^\s"'<>|]*/g, '<path>')
    .replace(/\\\\[^\s"'<>|]+/g, '<path>')
    .replace(/(^|[\s"'(])\/(?:Users|home|tmp|var|mnt|Volumes)\/[^\s"')]*/g, '$1<path>');
}

function write(level, message, detail) {
  if (!file) return;
  let line = `${new Date().toISOString()} ${level} ${scrub(message)}`;
  if (detail) line += `\n  ${scrub(detail).split('\n').join('\n  ')}`;
  try { fs.appendFileSync(file, `${line}\n`); } catch { /* ignore */ }
}

module.exports = {
  init,
  scrub,
  info: (message, detail) => write('INFO ', message, detail),
  error: (message, detail) => write('ERROR', message, detail),
  get file() { return file; },
};
