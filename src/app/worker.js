'use strict';
// Does the file work off the main thread so the window never freezes.
const { parentPort } = require('node:worker_threads');
const fs = require('node:fs/promises');
const { compareFiles, summarize } = require('../engine/compare');
const { mergeResult } = require('../engine/apply');
const { UserError } = require('../engine/workbook');

let session = null;

const bytesOf = async (file) => new Uint8Array(await fs.readFile(file));

const operations = {
  async compare({ mine, theirs, base }) {
    session = null;
    const bytes = [await bytesOf(mine), await bytesOf(theirs), base ? await bytesOf(base) : null];
    const result = compareFiles(...bytes);
    session = { bytes, result };
    return summarize(result);
  },

  async merge({ choices, out }) {
    if (!session) throw new UserError('Compare the files again before saving.');
    // Merging edits the comparison, so rebuild it if it was used already.
    const result = session.result ?? compareFiles(...session.bytes);
    session.result = null;
    const merged = mergeResult(result, session.bytes[0], choices);
    const temp = `${out}.partial`;
    await fs.writeFile(temp, merged);
    await fs.rename(temp, out);
    return out;
  },
};

parentPort.on('message', async ({ id, op, args }) => {
  try {
    parentPort.postMessage({ id, value: await operations[op](args) });
  } catch (err) {
    let message = err.message;
    if (err.code === 'EBUSY' || err.code === 'EPERM') message = 'That file is open in another program. Close it and try again.';
    else if (err.code === 'ENOENT') message = 'A file could not be found. It may have been moved.';
    else if (!(err instanceof UserError)) message = `Something went wrong, and nothing was saved. (${err.message})`;
    parentPort.postMessage({ id, error: message });
  }
});
