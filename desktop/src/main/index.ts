import { app, BrowserWindow, ipcMain, Menu, shell } from "electron";
import { appendFileSync, mkdirSync } from "node:fs";
import path from "node:path";
import { BackendHandle, defaultDirs, pageUrl, startBackend } from "./backend";
import { ChatMessage, runChat } from "./chat";
import { SettingsStore } from "./settings";

app.setName("ReLesson");

const userData = app.getPath("userData");
const dirs = defaultDirs(userData);
mkdirSync(path.join(userData, "logs"), { recursive: true });

let mainWindow: BrowserWindow | null = null;
let backend: BackendHandle | null = null;
const settings = new SettingsStore(userData);

function log(line: string): void {
  const text = `[${new Date().toISOString()}] ${line}`;
  try {
    appendFileSync(dirs.logFile, text + "\n");
  } catch {
    /* 忽略日志写失败 */
  }
  console.log(text);
}

function resolveBackendLocation() {
  // 打包态：resources/backend/relesson-backend(.exe)；开发态：仓库里的 lesson.py
  const binaryName = process.platform === "win32" ? "relesson-backend.exe" : "relesson-backend";
  const packaged = path.join(process.resourcesPath, "backend", binaryName);
  const devScript = path.resolve(__dirname, "..", "..", "..", "lesson.py");
  return { binaryPath: packaged, scriptPath: devScript };
}

async function bootBackend(): Promise<BackendHandle> {
  const { binaryPath, scriptPath } = resolveBackendLocation();
  log(`启动后端：${binaryPath} / ${scriptPath}`);
  const handle = await startBackend({
    binaryPath,
    scriptPath,
    dataDir: dirs.dataDir,
    exportDir: dirs.exportDir,
    galleryFile: dirs.galleryFile,
    logFile: dirs.logFile,
  });
  handle.onLog((line) => log(`[backend] ${line}`));
  log(`后端就绪：${handle.baseUrl}`);
  return handle;
}

function buildMenu(): void {
  const template: Electron.MenuItemConstructorOptions[] = [
    {
      label: "文件",
      submenu: [
        { label: "打开数据目录", click: () => shell.openPath(userData) },
        { label: "打开总览页", click: () => backend && shell.openExternal(pageUrl(backend.baseUrl, backend.token)) },
        { type: "separator" },
        { role: "quit", label: "退出" },
      ],
    },
    {
      label: "视图",
      submenu: [
        { label: "刷新页面", accelerator: "CmdOrCtrl+R", click: () => mainWindow?.webContents.reload() },
        { role: "toggleDevTools", label: "开发者工具" },
        { type: "separator" },
        { role: "resetZoom", label: "实际大小" },
        { role: "zoomIn", label: "放大" },
        { role: "zoomOut", label: "缩小" },
      ],
    },
    {
      label: "帮助",
      submenu: [
        { label: `版本 ${app.getVersion()}`, enabled: false },
        { label: "打开日志", click: () => shell.openPath(dirs.logFile) },
      ],
    },
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

function createWindow(): void {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 860,
    minWidth: 1024,
    minHeight: 700,
    title: "ReLesson",
    backgroundColor: "#f5f6f8",
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });
  mainWindow.loadFile(path.join(__dirname, "..", "renderer", "index.html"));
  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    if (url.startsWith("http://127.0.0.1:")) return { action: "allow" };
    shell.openExternal(url);
    return { action: "deny" };
  });
  mainWindow.on("closed", () => {
    mainWindow = null;
  });
}

const lock = app.requestSingleInstanceLock();
if (!lock) {
  app.quit();
} else {
  app.on("second-instance", () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
    }
  });

  app.whenReady().then(async () => {
    buildMenu();
    createWindow();
    try {
      backend = await bootBackend();
      mainWindow?.webContents.send("backend:ready", {
        baseUrl: backend.baseUrl,
        token: backend.token,
        pageUrl: pageUrl(backend.baseUrl, backend.token),
        userData,
      });
    } catch (error) {
      log(`后端启动失败：${String(error)}`);
      mainWindow?.webContents.send("backend:error", {
        message: String(error),
        logFile: dirs.logFile,
      });
    }
  });
}

ipcMain.handle("backend:info", async () => {
  if (backend) {
    return {
      ready: true,
      baseUrl: backend.baseUrl,
      token: backend.token,
      pageUrl: pageUrl(backend.baseUrl, backend.token),
      userData,
    };
  }
  return { ready: false, userData, logFile: dirs.logFile };
});

ipcMain.handle("settings:get", async () => settings.summary());

ipcMain.handle("settings:save", async (_event, input: { baseUrl?: string; model?: string; apiKey?: string }) => {
  return settings.save(input || {});
});

ipcMain.handle("settings:clear-key", async () => settings.clearKey());

ipcMain.handle(
  "chat:send",
  async (_event, payload: { id: string; text: string; history: ChatMessage[] }) => {
    if (!backend) return { ok: false, error: "本地服务还没就绪，稍等一下再试" };
    const id = payload?.id || "-";
    try {
      const result = await runChat(
        { backendBase: backend.baseUrl, token: backend.token, settings },
        Array.isArray(payload?.history) ? payload.history : [],
        String(payload?.text || ""),
        (status) => mainWindow?.webContents.send("chat:status", { id, text: status }),
      );
      mainWindow?.webContents.send("data:changed");
      return { ok: true, ...result };
    } catch (error) {
      return { ok: false, error: String(error) };
    }
  },
);

ipcMain.handle("dialog:reveal", async (_event, target: string) => {
  if (typeof target === "string" && target.startsWith(userData)) {
    await shell.openPath(target);
    return { ok: true };
  }
  return { ok: false };
});

app.on("window-all-closed", () => {
  app.quit();
});

app.on("before-quit", async () => {
  if (backend) {
    const current = backend;
    backend = null;
    await current.close();
  }
});
