interface BackendInfo {
  ready: boolean;
  pageUrl?: string;
  baseUrl?: string;
  token?: string;
  userData?: string;
  logFile?: string;
}

interface SettingsInfo {
  baseUrl: string;
  model: string;
  hasKey: boolean;
}

interface ChatItem {
  role: "user" | "assistant";
  content: string;
}

declare global {
  interface Window {
    relesson?: {
      getBackend: () => Promise<BackendInfo>;
      onReady: (callback: (payload: BackendInfo) => void) => void;
      onError: (callback: (payload: { message: string; logFile: string }) => void) => void;
      onDataChanged: (callback: () => void) => void;
      onChatStatus: (callback: (payload: { id: string; text: string }) => void) => void;
      onFrameNavigated: (callback: (payload: { url: string }) => void) => void;
      onRefreshRequest: (callback: () => void) => void;
      sendChat: (payload: { id: string; text: string; history: unknown[] }) => Promise<{
        ok: boolean;
        reply?: string;
        history?: unknown[];
        error?: string;
      }>;
      getSettings: () => Promise<SettingsInfo>;
      saveSettings: (input: { baseUrl?: string; model?: string; apiKey?: string }) => Promise<SettingsInfo>;
      clearKey: () => Promise<SettingsInfo>;
      reveal: (target: string) => Promise<{ ok: boolean }>;
    };
  }
}

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

const frame = $<HTMLIFrameElement>("page");
const status = $<HTMLDivElement>("status");
const meta = $<HTMLSpanElement>("meta");
const errorBox = $<HTMLDivElement>("error");
const errorText = $<HTMLPreElement>("error-text");
const openLog = $<HTMLButtonElement>("open-log");
const reload = $<HTMLButtonElement>("reload");
const homeButton = $<HTMLButtonElement>("home");
const folders = $<HTMLButtonElement>("folders");
const chatToggle = $<HTMLButtonElement>("chat-toggle");
const chatPanel = $<HTMLElement>("chat");
const chatBody = $<HTMLDivElement>("chat-body");
const chatText = $<HTMLTextAreaElement>("chat-text");
const chatSend = $<HTMLButtonElement>("chat-send");
const chatClear = $<HTMLButtonElement>("chat-clear");
const settingsOpen = $<HTMLButtonElement>("settings-open");
const settingsBox = $<HTMLDivElement>("settings");
const setBase = $<HTMLInputElement>("set-base");
const setModel = $<HTMLInputElement>("set-model");
const setKey = $<HTMLInputElement>("set-key");
const setSave = $<HTMLButtonElement>("set-save");
const setCancel = $<HTMLButtonElement>("set-cancel");
const setClear = $<HTMLButtonElement>("set-clear");

let currentPageUrl = "";
let frameUrl = "";
let userData = "";
let history: unknown[] = [];
let items: ChatItem[] = [];

function showPage(info: BackendInfo): void {
  if (!info.pageUrl) return;
  currentPageUrl = info.pageUrl;
  frameUrl = "";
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

function cleanError(raw?: string): string {
  const text = String(raw || "未知错误").replace(/^Error:\s*/, "").trim();
  return text || "未知错误";
}

function renderChat(): void {
  chatBody.innerHTML = "";
  if (items.length === 0) {
    const hint = document.createElement("div");
    hint.className = "hint";
    hint.textContent =
      "可以直接说：「11月26号下午2点到4点 数学 张三 初二」「11月3号到5号路费120」「新建一个老师李四」「切到李四」";
    chatBody.appendChild(hint);
    return;
  }
  for (const item of items) {
    const bubble = document.createElement("div");
    bubble.className = `bubble ${item.role}`;
    bubble.textContent = item.content;
    chatBody.appendChild(bubble);
  }
  chatBody.scrollTop = chatBody.scrollHeight;
}

async function send(): Promise<void> {
  const text = chatText.value.trim();
  if (!text || !window.relesson) return;
  chatText.value = "";
  items.push({ role: "user", content: text });
  const pendingIndex = items.length;
  items.push({ role: "assistant", content: "…" });
  renderChat();
  chatSend.disabled = true;
  const id = String(Date.now());
  try {
    const result = await window.relesson.sendChat({ id, text, history });
    if (result.ok) {
      items[pendingIndex] = { role: "assistant", content: result.reply || "已处理" };
      history = Array.isArray(result.history) ? result.history : history;
    } else {
      items[pendingIndex] = { role: "assistant", content: `出错了：${cleanError(result.error)}` };
    }
  } catch (error) {
    items[pendingIndex] = { role: "assistant", content: `出错了：${cleanError(String(error))}` };
  } finally {
    chatSend.disabled = false;
    renderChat();
    refreshFrame();
  }
}

function refreshFrame(): void {
  // 刷新当前内嵌页面（可能已经进到某位老师的课时表），拿不到地址才回主页
  const target = frameUrl || currentPageUrl;
  if (target) frame.src = target;
}

function openSettings(): void {
  if (!window.relesson) return;
  void window.relesson.getSettings().then((info) => {
    setBase.value = info.baseUrl;
    setModel.value = info.model;
    setKey.value = "";
    setKey.placeholder = info.hasKey ? "已保存（留空表示不修改）" : "填入你的 API Key";
    settingsBox.hidden = false;
  });
}

// 页面加载成功后一定收起错误遮罩，避免旧错误挡住内容
frame.addEventListener("load", () => {
  if (frame.src && frame.src.indexOf("127.0.0.1") >= 0) {
    errorBox.hidden = true;
  }
});

reload.onclick = refreshFrame;
homeButton.onclick = () => {
  frameUrl = "";
  if (currentPageUrl) frame.src = currentPageUrl;
};
folders.onclick = () => {
  if (window.relesson && userData) void window.relesson.reveal(userData);
};
chatToggle.onclick = () => {
  chatPanel.classList.toggle("hidden");
};
chatClear.onclick = () => {
  items = [];
  history = [];
  renderChat();
};
chatSend.onclick = () => void send();
chatText.addEventListener("keydown", (event) => {
  if (event.key === "Enter" && (event.ctrlKey || event.metaKey)) {
    event.preventDefault();
    void send();
  }
});
settingsOpen.onclick = openSettings;
setCancel.onclick = () => {
  settingsBox.hidden = true;
};
setClear.onclick = () => {
  if (!window.relesson) return;
  void window.relesson.clearKey().then(() => {
    setKey.placeholder = "填入你的 API Key";
    setKey.value = "";
  });
};
setSave.onclick = () => {
  if (!window.relesson) return;
  void window.relesson
    .saveSettings({ baseUrl: setBase.value, model: setModel.value, apiKey: setKey.value })
    .then((info) => {
      setKey.value = "";
      setKey.placeholder = info.hasKey ? "已保存（留空表示不修改）" : "填入你的 API Key";
      settingsBox.hidden = true;
    });
};

if (window.relesson) {
  window.relesson.onReady(showPage);
  window.relesson.onError(({ message, logFile }) => showError(message, logFile));
  window.relesson.onDataChanged(() => refreshFrame());
  window.relesson.onFrameNavigated(({ url }) => {
    frameUrl = url;
  });
  window.relesson.onRefreshRequest(() => refreshFrame());
  window.relesson.onChatStatus(({ id, text }) => {
    if (id) status.textContent = text;
  });
  void window.relesson.getBackend().then((info) => {
    if (info.ready) showPage(info);
  });
  void window.relesson.getSettings().then((info) => {
    if (!info.hasKey) {
      status.textContent = "已连接 · 未配置模型（点“设置”可启用对话）";
    }
  });
} else {
  status.textContent = "请在桌面应用中打开（当前是普通网页）";
}

renderChat();
