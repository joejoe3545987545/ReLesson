import { mkdtempSync, existsSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";
import { removeSmokeDir, resolveSmokeBackend } from "./sidecar.mjs";

const require = createRequire(import.meta.url);
const here = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(here, "..");
const backendModule = require(path.join(repoRoot, "dist", "main", "backend.js"));

const tmp = mkdtempSync(path.join(tmpdir(), "relesson-smoke-"));
const scriptPath = path.resolve(repoRoot, "..", "lesson.py");
if (!existsSync(scriptPath)) {
  console.error("找不到 lesson.py：", scriptPath);
  process.exit(1);
}

// 优先冒烟测试「真正要发布的后端二进制」（dist-backend/relesson-backend），
// 它内嵌了 openpyxl，和用户实际运行的完全一致；没有构建产物时才退回 python 脚本。
const binaryPath = resolveSmokeBackend(repoRoot, tmp);
if (binaryPath) console.log("后端二进制:", binaryPath);
else console.log("后端二进制: 未构建，退回 python 脚本");

const handle = await backendModule.startBackend({
  binaryPath,
  scriptPath,
  dataDir: path.join(tmp, "data"),
  exportDir: path.join(tmp, "exports"),
  galleryFile: path.join(tmp, "page.html"),
});

let failures = 0;
const check = (name, ok, extra = "") => {
  if (ok) {
    console.log("  ok   " + name);
  } else {
    failures += 1;
    console.log("  FAIL " + name + (extra ? " → " + extra : ""));
  }
};

try {
  const ping = await fetch(`${handle.baseUrl}/api/ping`, {
    headers: { "X-ReLesson-Token": handle.token },
  });
  check("后端 ping", ping.ok, String(ping.status));

  const denied = await fetch(`${handle.baseUrl}/api/ping`);
  check("无令牌被拒", denied.status === 403, String(denied.status));

  const add = await fetch(`${handle.baseUrl}/api/tool`, {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-ReLesson-Token": handle.token },
    body: JSON.stringify({
      name: "add_lesson_text",
      arguments: { text: "11月26号下午2点到3点 数学 张三 初二" },
    }),
  });
  const added = await add.json();
  check("工具加课时", add.ok && added.ok && (added.records || []).length === 1, JSON.stringify(added).slice(0, 160));

  // 名字紧跟年级（括号里写年级）也要认出来：毛俊杰(初三) 曾经会报「没认出学生名字」
  const paren = await fetch(`${handle.baseUrl}/api/tool`, {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-ReLesson-Token": handle.token },
    body: JSON.stringify({
      name: "add_lesson_text",
      arguments: { text: "11月27号上午9点到10点 英语 毛俊杰(初三)" },
    }),
  });
  const parenBody = await paren.json();
  const parenRecord = (parenBody.records || [])[0] || {};
  check(
    "名字紧跟括号年级",
    paren.ok && parenBody.ok && (parenRecord.students || []).join() === "毛俊杰" && parenRecord.grade === "初三",
    JSON.stringify(parenBody).slice(0, 200),
  );

  const lessonsFile = path.join(tmp, "data", "lessons.json");
  check("数据已落盘", existsSync(lessonsFile));
  if (existsSync(lessonsFile)) {
    const payload = JSON.parse(readFileSync(lessonsFile, "utf8"));
    check("记录条数", (payload.records || []).length === 2, String((payload.records || []).length));
  }
} finally {
  await handle.close();
  await removeSmokeDir(tmp);
}

if (failures > 0) {
  console.error(`\n${failures} 项失败`);
  process.exit(1);
}
console.log("\nsidecar smoke 全过");
