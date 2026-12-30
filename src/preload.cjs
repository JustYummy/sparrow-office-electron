const { ipcRenderer, contextBridge } = require("electron");
contextBridge.exposeInMainWorld("templateSave",()=>ipcRenderer.invoke("save-template"));
contextBridge.exposeInMainWorld("templateFocus",id=>ipcRenderer.send("template-focus",id));
contextBridge.exposeInMainWorld("windowControls", {
  mac: process.platform === "darwin",
  placePanel: (px) => ipcRenderer.send("place-panel", px),
  toggle: () => ipcRenderer.invoke("toggle-assistant"),
});
contextBridge.exposeInMainWorld("__TAURI__", {
  core: { invoke: (cmd, args) => ipcRenderer.invoke("office", cmd, args) },
  dialog: { message: (text) => ipcRenderer.invoke("office", "message", text) },
  event: { listen: async () => () => {} },
});
