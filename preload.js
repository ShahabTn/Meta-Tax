const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('api', {
  call: (name, arg) => ipcRenderer.invoke(name, arg),
  onProgress: f => ipcRenderer.on('progress', (_e, t) => f(t))
});
