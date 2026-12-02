import { contextBridge, ipcRenderer } from "electron";

contextBridge.exposeInMainWorld("relesson", {
  getBackend: () => ipcRenderer.invoke("backend:info"),
  onReady: (callback: (payload: unknown) => void) => {
    ipcRenderer.on("backend:ready", (_event, payload) => callback(payload));
  },
  onError: (callback: (payload: unknown) => void) => {
    ipcRenderer.on("backend:error", (_event, payload) => callback(payload));
  },
  onDataChanged: (callback: () => void) => {
    ipcRenderer.on("data:changed", () => callback());
  },
  onChatStatus: (callback: (payload: { id: string; text: string }) => void) => {
    ipcRenderer.on("chat:status", (_event, payload) => callback(payload));
  },
  onFrameNavigated: (callback: (payload: { url: string }) => void) => {
    ipcRenderer.on("frame:navigated", (_event, payload) => callback(payload));
  },
  onRefreshRequest: (callback: () => void) => {
    ipcRenderer.on("app:refresh", () => callback());
  },
  sendChat: (payload: { id: string; text: string; history: unknown[] }) =>
    ipcRenderer.invoke("chat:send", payload),
  getSettings: () => ipcRenderer.invoke("settings:get"),
  saveSettings: (input: { baseUrl?: string; model?: string; apiKey?: string }) =>
    ipcRenderer.invoke("settings:save", input),
  clearKey: () => ipcRenderer.invoke("settings:clear-key"),
  reveal: (target: string) => ipcRenderer.invoke("dialog:reveal", target),
});
