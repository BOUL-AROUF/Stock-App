const { contextBridge, ipcRenderer } = require('electron');

// Expose safe APIs to renderer
contextBridge.exposeInMainWorld('electronAPI', {
    send: (channel, data) => ipcRenderer.send(channel, data),
    on: (channel, func) => ipcRenderer.on(channel, (event, ...args) => func(...args)),
    invoke: (channel, data) => ipcRenderer.invoke(channel, data)
});

// Optionally expose Node.js modules (like XLSX) if needed
try {
    contextBridge.exposeInMainWorld('XLSX', require('xlsx'));
} catch (e) {
    // XLSX not installed or not needed
}