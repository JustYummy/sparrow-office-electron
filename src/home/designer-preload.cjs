const { contextBridge, ipcRenderer } = require("electron");
contextBridge.exposeInMainWorld("project", {
  run: (cmd, data) => ipcRenderer.invoke("designer", cmd, data),
  focus: (fn) => ipcRenderer.on("designer-focus", (_, id) => fn(id)),
  status: (fn) => ipcRenderer.on("designer-status", (_, text) => fn(text)),
});
