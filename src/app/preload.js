'use strict';
const { contextBridge, ipcRenderer, webUtils } = require('electron');

const call = (channel) => async (...args) => {
  const { value, error } = await ipcRenderer.invoke(channel, ...args);
  if (error) throw new Error(error);
  return value;
};

contextBridge.exposeInMainWorld('sheetmerge', {
  pick: call('pick'),
  compare: call('compare'),
  save: call('save'),
  openSaved: call('open-saved'),
  showSaved: call('show-saved'),
  pathOf: (file) => webUtils.getPathForFile(file),
  onOpenFiles: (callback) => ipcRenderer.on('open-files', (_event, paths) => callback(paths)),
});
