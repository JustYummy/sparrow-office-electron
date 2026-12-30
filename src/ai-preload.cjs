const { contextBridge, ipcRenderer } = require("electron");
contextBridge.exposeInMainWorld("assistant", {
  progress: (listener) => {
    ipcRenderer.on("assistant-progress", (_, event) => listener(event));
  },
  call: (name, args) => ipcRenderer.invoke("assistant", name, args),
});
