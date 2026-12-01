interface BackendInfo {
  ready: boolean;
  pageUrl?: string;
  baseUrl?: string;
  token?: string;
  userData?: string;
  logFile?: string;
}

declare global {
  interface Window {
    relesson?: {
      getBackend: () => Promise<BackendInfo>;
      onReady: (callback: (payload: BackendInfo) => void) => void;
      onError: (callback: (payload: { message: string; logFile: string }) => void) => void;
      reveal: (target: string) => Promise<{ ok: boolean }>;
    };
  }
}

const frame = document.getElementById("page") as HTMLIFrameElement;
const status = document.getElementById("status") as HTMLDivElement;
const meta = document.getElementById("meta") as HTMLSpanElement;
const errorBox = document.getElementById("error") as HTMLDivElement;
const errorText = document.getElementById("error-text") as HTMLPreElement;
const openLog = document.getElementById("open-log") as HTMLButtonElement;
const reload = document.getElementById("reload") as HTMLButtonElement;
const folders = document.getElementById("folders") as HTMLButtonElement;

let currentPageUrl = "";
let userData = "";

function showPage(info: BackendInfo): void {
  if (!info.pageUrl) return;
  currentPageUrl = info.pageUrl;
  frame.src = info.pageUrl;
  status.textContent = "已连接本地服务";
  status.classList.add("ok");
  userData = info.userData || "";
  meta.textContent = info.baseUrl ? `${info.baseUrl} · 数据：${info.userData}` : "";
  errorBox.hidden = true;
}

function showError(message: string, logFile: string): void {
  status.textContent = "本地服务未连接";
  status.classList.remove("ok");
  errorText.textContent = message;
  errorBox.hidden = false;
  openLog.onclick = () => {
    if (window.relesson) void window.relesson.reveal(logFile);
  };
}

reload.onclick = () => {
  if (currentPageUrl) frame.src = currentPageUrl;
};
folders.onclick = () => {
  if (window.relesson && userData) void window.relesson.reveal(userData);
};

if (window.relesson) {
  window.relesson.onReady(showPage);
  window.relesson.onError(({ message, logFile }) => showError(message, logFile));
  void window.relesson.getBackend().then((info) => {
    if (info.ready) showPage(info);
  });
} else {
  status.textContent = "请在桌面应用中打开（当前是普通网页）";
}
