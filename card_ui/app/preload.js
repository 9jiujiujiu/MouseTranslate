const { contextBridge, ipcRenderer } = require('electron')

contextBridge.exposeInMainWorld('bridge', {
  onCard: (cb) => ipcRenderer.on('card', (e, data) => cb(data)),
  copy: (text) => ipcRenderer.send('copy', text),
  close: () => ipcRenderer.send('close'),
  pick: (word) => ipcRenderer.send('pick', word),
  onWheel: (cb) => ipcRenderer.on('wheel', (e, d) => cb(d)),
})
