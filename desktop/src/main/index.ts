import { app, BrowserWindow, ipcMain, Menu, shell } from "electron";
import { appendFileSync, mkdirSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { BackendHandle, defaultDirs, pageUrl, startBackend } from "./backend";
import { ChatMessage, runChat } from "./chat";
import { SettingsStore } from "./settings";

// 本地家用工具：绕开 Chromium 沙箱与 GPU，避免个别机器上"点了没窗口"
app.commandLine.appendSwitch("no-sandbox");
app.commandLine.appendSwitch("disable-gpu");
app.disableHardwareAcceleration();
app.setName("ReLesson");

// ── 尽早写诊断日志：双击没窗口时，用户可以把 main.log 发过来 ──
// 必须用 Electron 的 userData（macOS 上是 ~/Library/Application Support/ReLesson）：
// macOS 没有 APPDATA 变量，退回 os.tmpdir() 的话日志会藏在临时目录里找不到。
function fallbackUserData(): string {
  if (process.platform === "darwin") {
    return path.join(os.homedir(), "Library", "Application Support", "ReLesson");
  }
  return path.join(process.env.APPDATA || os.tmpdir(), "ReLesson");
}

let userData = "";
let userDataFromElectron = true;
try {
  userData = app.getPath("userData");
} catch (error) {
  userDataFromElectron = false;
  userData = fallbackUserData();
}
try {
  mkdirSync(path.join(userData, "logs"), { recursive: true });
} catch {
  /* 忽略 */
}
const bootFile = path.join(userData, "logs", "main.log");

function bootLog(line: string): void {
  const text = `[${new Date().toISOString()}] ${line}\n`;
  try {
    appendFileSync(bootFile, text);
  } catch {
    /* 忽略 */
  }
  try {
    console.log(text.trim());
  } catch {
    /* 忽略 */
  }
}

process.on("uncaughtException", (error) => {
  bootLog(`uncaughtException: ${error?.stack || String(error)}`);
});
process.on("unhandledRejection", (reason) => {
  bootLog(`unhandledRejection: ${String(reason)}`);
});

bootLog(
  `=== 启动 ReLesson ${app.getVersion()}（packaged=${app.isPackaged}, electron=${process.versions.electron}, platform=${process.platform}）===`,
);
if (!userDataFromElectron) {
  bootLog(`getPath(userData) 失败，退到 ${userData}`);
}
bootLog(`userData=${userData}`);
bootLog(`resourcesPath=${process.resourcesPath}`);

const dirs = defaultDirs(userData);

let mainWindow: BrowserWindow | null = null;
let backend: BackendHandle | null = null;
const settings = new SettingsStore(userData);

function log(line: string): void {
  bootLog(line);
}

function resolveBackendLocation() {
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
  try {
    const ping = await fetch(`${handle.baseUrl}/api/ping`, {
      headers: { "X-ReLesson-Token": handle.token },
    });
    log(`后端自检 /api/ping -> ${ping.status}`);
  } catch (error) {
    log(`后端自检失败：${String(error)}`);
  }
  return handle;
}

function buildMenu(): void {
  const template: Electron.MenuItemConstructorOptions[] = [];
  if (process.platform === "darwin") {
    // macOS 惯例：应用菜单（关于/隐藏/退出）、编辑菜单（复制粘贴）、窗口菜单
    template.push({ role: "appMenu" });
  }
  template.push({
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
        { label: "刷新页面", accelerator: "CmdOrCtrl+R", click: () => mainWindow?.webContents.send("app:refresh") },
        { role: "toggleDevTools", label: "开发者工具" },
        { type: "separator" },
        { role: "resetZoom", label: "实际大小" },
        { role: "zoomIn", label: "放大" },
        { role: "zoomOut", label: "缩小" },
      ],
    });
  if (process.platform === "darwin") {
    template.push({ role: "editMenu" }, { role: "windowMenu" });
  }
  template.push({
    label: "帮助",
    submenu: [
      { label: `版本 ${app.getVersion()}`, enabled: false },
      { label: "打开日志", click: () => shell.openPath(bootFile) },
    ],
  });
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

function createWindow(): void {
  const indexPath = path.join(__dirname, "..", "renderer", "index.html");
  const preloadPath = path.join(__dirname, "preload.js");
  log(`创建窗口：index=${indexPath} preload=${preloadPath}`);

  mainWindow = new BrowserWindow({
    width: 1400,
    height: 900,
    minWidth: 1024,
    minHeight: 700,
    show: false,
    title: "ReLesson",
    backgroundColor: "#f5f6f8",
    webPreferences: {
      preload: preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });

  mainWindow.once("ready-to-show", () => {
    log("窗口 ready-to-show，显示");
    mainWindow?.show();
    mainWindow?.focus();
  });

  mainWindow.webContents.on("did-fail-load", (_event, code, description, url) => {
    log(`页面加载失败 code=${code} ${description} ${url}`);
  });
  mainWindow.webContents.on("render-process-gone", (_event, details) => {
    log(`渲染进程退出：${JSON.stringify(details)}`);
  });
  mainWindow.webContents.on("preload-error", (_event, preloadPathValue, error) => {
    log(`preload 出错 ${preloadPathValue}: ${String(error)}`);
  });
  mainWindow.webContents.on("console-message", (_event, level, message) => {
    if (level >= 2) log(`[renderer] ${message}`);
  });
  // 记住内嵌页面当前地址：外壳是 file://，读不到 iframe 的 location，
  // 但主进程能收到子页面导航事件；「刷新」用它原地刷新，不会跳回老师列表。
  mainWindow.webContents.on(
    "did-frame-navigate",
    (_event, url, _httpCode, _httpStatus, isMainFrame) => {
      if (isMainFrame) return;
      if (!url.startsWith("http://127.0.0.1:")) return;
      log(`内嵌页面导航：${url}`);
      mainWindow?.webContents.send("frame:navigated", { url });
    },
  );

  mainWindow.loadFile(indexPath).catch((error) => {
    log(`loadFile 失败：${String(error)}`);
  });

  // 调试用：设置 RELESSON_SHOT=<png 路径> 时，页面加载完自动截图，便于远程排查
  mainWindow.webContents.on("did-finish-load", () => {
    const shot = process.env.RELESSON_SHOT;
    if (!shot) return;
    setTimeout(async () => {
      try {
        const image = await mainWindow?.webContents.capturePage();
        if (image) {
          require("node:fs").writeFileSync(shot, image.toPNG());
          log(`截图已保存：${shot}`);
        }
      } catch (error) {
        log(`截图失败：${String(error)}`);
      }
    }, 4000);
  });

  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    if (url.startsWith("http://127.0.0.1:")) return { action: "allow" };
    shell.openExternal(url);
    return { action: "deny" };
  });
  mainWindow.on("closed", () => {
    log("窗口已关闭");
    mainWindow = null;
  });
}

const lock = app.requestSingleInstanceLock();
log(`单实例锁：${lock}`);
if (!lock) {
  bootLog("已有实例在运行，退出");
  app.quit();
} else {
  app.on("second-instance", () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
    }
  });

  app
    .whenReady()
    .then(async () => {
      log("app ready");
      try {
        buildMenu();
        createWindow();
      } catch (error) {
        log(`创建窗口失败：${String(error)}`);
        const { dialog } = require("electron") as typeof import("electron");
        dialog.showErrorBox("ReLesson 启动失败", `${String(error)}\n\n日志：${bootFile}`);
      }
      try {
        backend = await bootBackend();
        log("向后端发送 ready");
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
          logFile: bootFile,
        });
      }
    })
    .catch((error) => {
      log(`whenReady 失败：${String(error)}`);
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
  return { ready: false, userData, logFile: bootFile };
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

app.on("activate", () => {
  if (!mainWindow) createWindow();
});

app.on("window-all-closed", () => {
  app.quit();
});

let shuttingDown = false;
app.on("before-quit", (event) => {
  const current = backend;
  backend = null;
  if (!current || shuttingDown) return;
  // Electron 不会等待 async 监听器，直接退出会把还在收尾的后端丢在后面，
  // 所以先拦下这次退出，等后端真正结束（含 PyInstaller 的子进程）再退出。
  event.preventDefault();
  shuttingDown = true;
  void current.close().finally(() => app.quit());
});
