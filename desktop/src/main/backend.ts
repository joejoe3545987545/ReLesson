import { spawn, ChildProcessWithoutNullStreams } from "node:child_process";
import { existsSync } from "node:fs";
import path from "node:path";
import { randomBytes } from "node:crypto";

export interface BackendOptions {
  /** 开发态：lesson.py 的绝对路径；打包态不需要 */
  scriptPath?: string;
  /** 打包态：sidecar 可执行文件路径 */
  binaryPath?: string;
  /** 指定 Python 可执行文件（优先于自动探测） */
  pythonPath?: string;
  dataDir: string;
  exportDir: string;
  galleryFile: string;
  logFile?: string;
  /** 额外参数 */
  extraArgs?: string[];
}

export interface BackendHandle {
  baseUrl: string;
  token: string;
  port: number;
  proc: ChildProcessWithoutNullStreams;
  close: () => Promise<void>;
  onLog: (listener: (line: string) => void) => void;
}

export function pythonCandidates(explicit?: string): string[] {
  const list = [explicit, process.env.RE_LESSON_PYTHON];
  if (process.platform === "win32") {
    list.push("python", "py");
  } else {
    // macOS 上 python3 常常是系统自带的裸 Python（没有 openpyxl），
    // 先试 python（Homebrew / setup-python / 用户环境通常带依赖），再退到 python3。
    list.push("python", "python3", "/usr/bin/python3", "/opt/homebrew/bin/python3");
  }
  const seen = new Set<string>();
  return list.filter((item): item is string => {
    if (!item || seen.has(item)) return false;
    seen.add(item);
    return true;
  });
}

function buildArgs(options: BackendOptions, token: string): string[] {
  return [
    "serve",
    "--port", "0",
    "--token", token,
    "--print-ready",
    "--data-dir", options.dataDir,
    "--export-dir", options.exportDir,
    "--gallery-file", options.galleryFile,
    ...(options.extraArgs ?? []),
  ];
}

function spawnOnce(
  command: string,
  args: string[],
  token: string,
  timeoutMs: number,
): Promise<BackendHandle> {
  const proc = spawn(command, args, {
    windowsHide: true,
    env: { ...process.env, PYTHONIOENCODING: "utf-8", PYTHONUNBUFFERED: "1" },
  });
  const listeners: Array<(line: string) => void> = [];

  return new Promise<BackendHandle>((resolve, reject) => {
    let buffer = "";
    let settled = false;
    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      proc.kill();
      reject(new Error(`后端启动超时（${timeoutMs}ms）`));
    }, timeoutMs);

    const fail = (error: Error) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      proc.kill();
      reject(error);
    };

    proc.stdout.setEncoding("utf8");
    proc.stderr.setEncoding("utf8");
    proc.on("error", fail);
    proc.on("exit", (code) => fail(new Error(`后端进程退出（code=${code}）`)));

    proc.stdout.on("data", (chunk: string) => {
      buffer += chunk;
      let index = buffer.indexOf("\n");
      while (index >= 0) {
        const line = buffer.slice(0, index).trim();
        buffer = buffer.slice(index + 1);
        for (const listener of listeners) listener(line);
        if (!settled && line.startsWith("{")) {
          try {
            const payload = JSON.parse(line) as { ready?: boolean; port?: number; token?: string };
            if (payload.ready && payload.port) {
              settled = true;
              clearTimeout(timer);
              const handle: BackendHandle = {
                baseUrl: `http://127.0.0.1:${payload.port}`,
                token: payload.token || token,
                port: payload.port,
                proc,
                close: () =>
                  new Promise<void>((done) => {
                    if (proc.exitCode !== null) return done();
                    proc.once("exit", () => done());
                    proc.kill();
                    setTimeout(() => {
                      if (proc.exitCode === null) proc.kill("SIGKILL");
                      done();
                    }, 3000);
                  }),
                onLog: (listener) => listeners.push(listener),
              };
              resolve(handle);
            }
          } catch {
            /* 普通日志行 */
          }
        }
        index = buffer.indexOf("\n");
      }
    });

    proc.stderr.on("data", (chunk: string) => {
      const text = String(chunk).trim();
      if (text) for (const listener of listeners) listener(text);
    });
  });
}

/** 启动 Python 后端并等待它输出 ready 行（{ready,port,token}）。 */
export async function startBackend(options: BackendOptions, timeoutMs = 20000): Promise<BackendHandle> {
  const token = randomBytes(16).toString("hex");
  const binaryName = process.platform === "win32" ? "relesson-backend.exe" : "relesson-backend";

  if (options.binaryPath && existsSync(options.binaryPath)) {
    return spawnOnce(options.binaryPath, buildArgs(options, token), token, timeoutMs);
  }
  if (!options.scriptPath) {
    throw new Error("没有找到后端程序（既没有 sidecar，也没有 lesson.py）");
  }
  const errors: string[] = [];
  for (const interpreter of pythonCandidates(options.pythonPath)) {
    try {
      return await spawnOnce(interpreter, [options.scriptPath, ...buildArgs(options, token)], token, timeoutMs);
    } catch (error) {
      errors.push(`${interpreter}: ${String(error)}`);
    }
  }
  throw new Error(
    `找不到可用的 Python（尝试了 ${pythonCandidates(options.pythonPath).join(", ")}）\n` + errors.join("\n"),
  );
}

export function pageUrl(baseUrl: string, token: string): string {
  return `${baseUrl}/?token=${encodeURIComponent(token)}`;
}

export function defaultDirs(userDataDir: string) {
  return {
    dataDir: path.join(userDataDir, "data"),
    exportDir: path.join(userDataDir, "exports"),
    galleryFile: path.join(userDataDir, "课时表总览.html"),
    logFile: path.join(userDataDir, "logs", "backend.log"),
  };
}
