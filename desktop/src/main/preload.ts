import { contextBridge, ipcRenderer } from "electron";

contextBridge.exposeInMainWorld("relesson", {
  getBackend: () => ipcRenderer.invoke("backend:info"),
  onReady: (callback: (payload: unknown) => void) => {
    ipcRenderer.on("backend:ready", (_event, payload) => callback(payload));
  },
  onError: (callback: (payload: unknown) => void) => {
    ipcRenderer.on("backend:error", (_event, payload) => callback(payload));
  },
  reveal: (target: string) => ipcRenderer.invoke("dialog:reveal", target),
});
