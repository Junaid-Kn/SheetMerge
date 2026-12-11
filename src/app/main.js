'use strict';
const { app, BrowserWindow, dialog, ipcMain, shell, Menu } = require('electron');
const path = require('node:path');
const fs = require('node:fs');
const { Worker } = require('node:worker_threads');

const EXTENSIONS = ['.xlsx', '.xlsm'];
let window = null;
let worker = null;
let nextId = 0;
const waiting = new Map();
let compared = null; // the paths used by the current comparison
let saved = null; // the last merged file written

function startWorker() {
  const w = new Worker(path.join(__dirname, 'worker.js'), { resourceLimits: { maxOldGenerationSizeMb: 4096 } });
  w.on('message', ({ id, value, error }) => {
    const entry = waiting.get(id);
    waiting.delete(id);
    if (!entry) return;
    if (error) entry.reject(new Error(error));
    else entry.resolve(value);
  });
  const fail = (err) => {
    // Running out of memory is the usual reason; anything else is a bug worth reporting.
    const message = !err || err.code === 'ERR_WORKER_OUT_OF_MEMORY'
      ? 'These files were too large to process.'
      : `Something went wrong, and nothing was saved. (${err.message})`;
    for (const entry of waiting.values()) entry.reject(new Error(message));
    waiting.clear();
    if (worker === w) worker = null;
  };
  w.on('error', fail);
  w.on('exit', () => fail(null));
  return w;
}

function ask(op, args) {
  worker ??= startWorker();
  const id = ++nextId;
  return new Promise((resolve, reject) => {
    waiting.set(id, { resolve, reject });
    worker.postMessage({ id, op, args });
  });
}

/** Errors go back as data so the window can show the message as written. */
const handle = (channel, fn) => ipcMain.handle(channel, async (_event, ...args) => {
  try {
    return { value: await fn(...args) };
  } catch (err) {
    return { error: err.message };
  }
});

const same = (a, b) => {
  const norm = (p) => {
    let real = path.resolve(p);
    try { real = fs.realpathSync.native(real); } catch { /* does not exist yet */ }
    return process.platform === 'linux' ? real : real.toLowerCase();
  };
  return norm(a) === norm(b);
};

handle('pick', async () => {
  const r = await dialog.showOpenDialog(window, {
    properties: ['openFile'],
    filters: [{ name: 'Excel workbooks', extensions: ['xlsx', 'xlsm'] }],
  });
  return r.canceled ? null : r.filePaths[0];
});

handle('compare', async ({ mine, theirs, base }) => {
  for (const file of [mine, theirs, base].filter(Boolean)) {
    if (typeof file !== 'string' || !EXTENSIONS.includes(path.extname(file).toLowerCase())) {
      throw new Error('Please choose .xlsx or .xlsm files.');
    }
  }
  if (same(mine, theirs)) throw new Error('You picked the same file twice.');
  if (base && (same(base, mine) || same(base, theirs))) {
    throw new Error('The original must be a different file from both copies.');
  }
  compared = null;
  const summary = await ask('compare', { mine, theirs, base });
  compared = { mine, theirs, base };
  return summary;
});

handle('save', async (choices) => {
  if (!compared) throw new Error('Compare the files first.');
  const ext = path.extname(compared.mine).toLowerCase();
  const name = `${path.basename(compared.mine, path.extname(compared.mine))} (merged)${ext}`;
  const r = await dialog.showSaveDialog(window, {
    title: 'Save the merged workbook',
    defaultPath: path.join(path.dirname(compared.mine), name),
    filters: [{ name: 'Excel workbook', extensions: [ext.slice(1)] }],
  });
  if (r.canceled) return null;
  let out = r.filePath;
  if (path.extname(out).toLowerCase() !== ext) {
    out += ext;
    // The save dialog only asked about replacing the name without the extension.
    if (fs.existsSync(out)) throw new Error(`"${path.basename(out)}" already exists. Save again and choose another name.`);
  }
  if (Object.values(compared).some((p) => p && same(p, out))) {
    throw new Error('Choose a new name. Your original files are never overwritten.');
  }
  saved = await ask('merge', { choices, out });
  return saved;
});

handle('open-saved', async () => { if (saved) { const e = await shell.openPath(saved); if (e) throw new Error(e); } });
handle('show-saved', async () => { if (saved) shell.showItemInFolder(saved); });

/** Workbook paths among command-line arguments (from Explorer, a shortcut or a terminal). */
function workbookArgs(argv) {
  return argv.slice(1)
    .filter((a) => !a.startsWith('-') && EXTENSIONS.includes(path.extname(a).toLowerCase()))
    .map((a) => path.resolve(a))
    .filter((a) => { try { return fs.statSync(a).isFile(); } catch { return false; } });
}

let pendingFiles = workbookArgs(process.argv);
let pageReady = false;

/** Hands files to the page, which puts them in the empty boxes. */
function openFiles(paths) {
  if (!paths.length) return;
  if (!window || !pageReady) { pendingFiles.push(...paths); return; }
  window.webContents.send('open-files', paths);
}

function createWindow() {
  window = new BrowserWindow({
    width: 1100,
    height: 760,
    minWidth: 760,
    minHeight: 560,
    show: false,
    icon: path.join(__dirname, 'icon.png'),
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, sandbox: true },
  });
  window.once('ready-to-show', () => window.show());
  // The window only ever shows the app's own page.
  window.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  window.webContents.on('will-navigate', (event) => event.preventDefault());
  window.webContents.once('did-finish-load', () => {
    pageReady = true;
    const files = pendingFiles;
    pendingFiles = [];
    openFiles(files);
  });
  window.loadFile(path.join(__dirname, 'index.html'));
}

if (!app.requestSingleInstanceLock()) app.quit();
else {
  // Opening more files (e.g. "Compare with SheetMerge" on a second file) reuses this window.
  app.on('second-instance', (_event, argv) => {
    if (window) { if (window.isMinimized()) window.restore(); window.focus(); }
    openFiles(workbookArgs(argv));
  });
  app.whenReady().then(() => {
    Menu.setApplicationMenu(null);
    createWindow();
    app.on('activate', () => { if (!BrowserWindow.getAllWindows().length) createWindow(); });
  });
  app.on('window-all-closed', () => app.quit());
}
