'use strict';
const { app, BrowserWindow, dialog, ipcMain, shell, Menu } = require('electron');
const path = require('node:path');
const fs = require('node:fs');
const os = require('node:os');
const { Worker } = require('node:worker_threads');
const log = require('./log');

const EXTENSIONS = ['.xlsx', '.xlsm'];
let window = null;
let worker = null;
let nextId = 0;
const waiting = new Map();
let compared = null; // the paths used by the current comparison
let saved = null; // the last merged file written

function startWorker() {
  const w = new Worker(path.join(__dirname, 'worker.js'), { resourceLimits: { maxOldGenerationSizeMb: 4096 } });
  w.on('message', ({ id, value, error, detail }) => {
    const entry = waiting.get(id);
    waiting.delete(id);
    if (!entry) return;
    if (error) entry.reject(Object.assign(new Error(error), { detail }));
    else entry.resolve(value);
  });
  const fail = (err) => {
    // Running out of memory is the usual reason; anything else is a bug worth reporting.
    const message = !err || err.code === 'ERR_WORKER_OUT_OF_MEMORY'
      ? 'These files were too large to process.'
      : `Something went wrong, and nothing was saved. (${err.message})`;
    if (waiting.size || err) log.error(`worker stopped: ${err?.code ?? 'exit'}`, err?.stack);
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
    log.error(`${channel} failed: ${err.message}`, err.detail);
    return { error: err.message };
  }
});

const sizeOf = (file) => { try { return fs.statSync(file).size; } catch { return -1; } };
const kb = (bytes) => `${Math.round(bytes / 1024)} KB`;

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
  const started = Date.now();
  const summary = await ask('compare', { mine, theirs, base });
  compared = { mine, theirs, base };
  const items = summary.sheets.reduce((n, s) => n + s.items.length, 0);
  log.info(`compare ${base ? '3-way' : '2-way'}: ${[mine, theirs, base].filter(Boolean).map((f) => kb(sizeOf(f))).join(' / ')}, `
    + `${summary.sheets.length} sheets, ${items} differences, ${summary.warnings.length} warnings, ${Date.now() - started} ms`);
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
  const started = Date.now();
  const taken = Object.values(choices).filter((c) => c === 'theirs').length;
  const result = await ask('merge', { choices, out });
  saved = result.out;
  log.info(`save: ${taken} changes taken, ${kb(result.bytes)} written, ${Date.now() - started} ms`);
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

const REPO = 'https://github.com/Junaid-Kn/SheetMerge';

/** LICENSE.md ships next to the app (extraResources); in development it is in the project. */
function licenseFile() {
  const packaged = path.join(process.resourcesPath ?? '', 'LICENSE.md');
  return fs.existsSync(packaged) ? packaged : path.join(__dirname, '..', '..', 'LICENSE.md');
}

function showAbout() {
  dialog.showMessageBox(window, {
    type: 'info',
    title: 'About SheetMerge',
    message: `SheetMerge ${app.getVersion()}`,
    detail: 'Merge two copies of an Excel workbook without breaking it.\n\n'
      + 'Free for individuals, charities, schools and small businesses '
      + '(PolyForm Noncommercial 1.0.0 or PolyForm Small Business 1.0.0). '
      + 'Larger companies need a commercial license.\n\n'
      + `Copyright (c) 2026 Junaid-Kn\n${REPO}\n\n`
      + `Electron ${process.versions.electron}, Node ${process.versions.node}`,
    buttons: ['OK', 'View license'],
    defaultId: 0,
    noLink: true,
  }).then(({ response }) => { if (response === 1) shell.openPath(licenseFile()); });
}

function showShortcuts() {
  dialog.showMessageBox(window, {
    type: 'none',
    title: 'Keyboard shortcuts',
    message: 'Keyboard shortcuts',
    detail: [
      'While reviewing differences:',
      '  N or F8          Next undecided difference',
      '  P or Shift+F8    Previous undecided difference',
      '  M                Keep mine (selected difference)',
      '  T                Take theirs (selected difference)',
      '  Ctrl+Z / Ctrl+Y  Undo / redo a decision',
      '  Ctrl+S           Save the merged copy',
      '',
      'Anywhere:',
      '  Ctrl+Plus / Ctrl+Minus / Ctrl+0   Zoom in / out / reset',
    ].join('\n'),
    buttons: ['OK'],
    noLink: true,
  });
}

function buildMenu() {
  return Menu.buildFromTemplate([
    {
      label: '&File',
      submenu: [{ role: 'quit', label: 'E&xit' }],
    },
    // No Undo/Redo here: Ctrl+Z / Ctrl+Y undo decisions in the review screen, and a
    // menu shortcut would take those keys before the page sees them.
    { label: '&Edit', submenu: [{ role: 'copy' }, { role: 'selectAll' }] },
    {
      label: '&View',
      submenu: [{ role: 'resetZoom' }, { role: 'zoomIn' }, { role: 'zoomOut' }, { type: 'separator' }, { role: 'togglefullscreen' }],
    },
    {
      label: '&Help',
      submenu: [
        { label: 'Keyboard shortcuts', click: showShortcuts },
        { label: 'User guide and project page', click: () => shell.openExternal(`${REPO}#readme`) },
        { label: 'Report a problem…', click: () => shell.openExternal(`${REPO}/issues/new/choose`) },
        { type: 'separator' },
        { label: 'License', click: () => shell.openPath(licenseFile()) },
        { label: 'Commercial license for companies', click: () => shell.openExternal(`${REPO}/blob/main/LICENSE.md#commercial-enterprise-license`) },
        { type: 'separator' },
        { label: 'About SheetMerge', click: showAbout },
      ],
    },
  ]);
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
    log.init(app.getPath('logs'));
    log.info(`start: SheetMerge ${app.getVersion()}, Electron ${process.versions.electron}, `
      + `${os.platform()} ${os.release()} ${os.arch()}, ${Math.round(os.totalmem() / 2 ** 30)} GB memory`);
    Menu.setApplicationMenu(buildMenu());
    createWindow();
    app.on('activate', () => { if (!BrowserWindow.getAllWindows().length) createWindow(); });
  });
  app.on('window-all-closed', () => app.quit());
}
