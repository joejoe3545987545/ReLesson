import { chmodSync, copyFileSync, existsSync, rmSync } from "node:fs";
import path from "node:path";

/**
 * 返回冒烟测试要用的后端二进制路径；仓库里没有构建产物时返回 undefined，
 * 调用方应退回直接跑 lesson.py 的 python 模式。
 *
 * 为什么要复制一份：PyInstaller 单文件启动时必须先把内嵌内容解压到系统临时目录。
 * 从某些受限路径（例如 DSH 工作区）直接执行会报
 * "[PYI-xxxx:ERROR] Could not create temporary directory!"，
 * 而同一份文件复制到普通目录后再执行就正常。复制到冒烟自己的临时目录既绕开这个坑，
 * 也顺带避免 Windows 上正在运行的 exe 被占用导致构建失败。
 */
export function resolveSmokeBackend(repoRoot, tmpDir) {
  const binaryName = process.platform === "win32" ? "relesson-backend.exe" : "relesson-backend";
  const candidate = path.resolve(repoRoot, "..", "dist-backend", binaryName);
  if (!existsSync(candidate)) return undefined;

  const copied = path.join(tmpDir, binaryName);
  copyFileSync(candidate, copied);
  if (process.platform !== "win32") chmodSync(copied, 0o755);
  return copied;
}

/**
 * 删除冒烟用的临时目录。Windows 上刚退出的进程可能还占着 exe 句柄（EPERM），
 * 重试几次；实在删不掉也只是留下一个临时目录，不该让冒烟失败。
 */
export async function removeSmokeDir(dir) {
  for (let attempt = 0; attempt < 10; attempt += 1) {
    try {
      rmSync(dir, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
      return true;
    } catch {
      await new Promise((resolve) => setTimeout(resolve, 300));
    }
  }
  console.warn("临时目录未能删除（可忽略）:", dir);
  return false;
}
