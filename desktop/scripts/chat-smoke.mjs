import { createRequire } from "node:module";
import { mkdtempSync, existsSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { removeSmokeDir, resolveSmokeBackend } from "./sidecar.mjs";

const require = createRequire(import.meta.url);
const here = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(here, "..");
const backendModule = require(path.join(repoRoot, "dist", "main", "backend.js"));
const chatModule = require(path.join(repoRoot, "dist", "main", "chat.js"));

const tmp = mkdtempSync(path.join(tmpdir(), "relesson-chat-"));
const scriptPath = path.resolve(repoRoot, "..", "lesson.py");
// 有构建好的 sidecar 就用它（和发布版一致，内嵌 openpyxl），否则退回 python 脚本
const binaryPath = resolveSmokeBackend(repoRoot, tmp);
const handle = await backendModule.startBackend({
  binaryPath,
  scriptPath,
  dataDir: path.join(tmp, "data"),
  exportDir: path.join(tmp, "exports"),
  galleryFile: path.join(tmp, "page.html"),
});

let failures = 0;
const check = (name, ok, extra = "") => {
  if (ok) console.log("  ok   " + name);
  else {
    failures += 1;
    console.log("  FAIL " + name + (extra ? " → " + extra : ""));
  }
};

// 假的模型服务：第一轮模拟「按学生拆成两次工具调用」，第二轮给出结论。
// 同一个时间段（14:00-15:00 数学）的两名同学必须被后端合成一条记录。
const calls = [];
let requestCount = 0;
const realFetch = globalThis.fetch;
globalThis.fetch = async (url, init) => {
  const text = String(url);
  if (text.includes("/chat/completions")) {
    calls.push(JSON.parse(String(init.body)));
    requestCount += 1;
    if (requestCount === 1) {
      return new Response(
        JSON.stringify({
          choices: [
            {
              message: {
                content: "",
                tool_calls: [
                  {
                    id: "call_1",
                    type: "function",
                    function: {
                      name: "add_lesson_text",
                      arguments: JSON.stringify({ text: "11月26号下午2点到3点 数学 张三 初二" }),
                    },
                  },
                  {
                    id: "call_2",
                    type: "function",
                    function: {
                      name: "add_lesson_text",
                      arguments: JSON.stringify({ text: "11月26号下午2点到3点 数学 李四 初三" }),
                    },
                  },
                ],
              },
            },
          ],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } },
      );
    }
    return new Response(
      JSON.stringify({ choices: [{ message: { content: "记好了：11月26号 14:00-15:00 数学 张三、李四（同一节课）。" } }] }),
      { status: 200, headers: { "Content-Type": "application/json" } },
    );
  }
  return realFetch(url, init);
};

const fakeSettings = {
  summary: () => ({ baseUrl: "http://fake.local/v1", model: "fake-model", hasKey: true }),
  apiKey: () => "sk-fake",
};

// 按接口规则检查：role=tool 必须是对前面某条 assistant.tool_calls 的回应，
// 而且 assistant 声明的每个 id 都要有对应回应。
function toolPairsValid(messages) {
  const open = new Map();
  for (const message of messages) {
    if (message.role === "tool") {
      if (!open.has(message.tool_call_id)) return false;
      open.delete(message.tool_call_id);
      continue;
    }
    if (open.size > 0) return false;
    if (message.role === "assistant" && Array.isArray(message.tool_calls)) {
      for (const call of message.tool_calls) open.set(call.id, true);
    }
  }
  return open.size === 0;
}

try {
  const deps = { backendBase: handle.baseUrl, token: handle.token, settings: fakeSettings };
  const result = await chatModule.runChat(
    deps,
    [],
    "帮我记一下 11月26号下午2点到3点 数学 张三 初二",
  );
  check("模型给了结论", typeof result.reply === "string" && result.reply.includes("记好了"), result.reply);
  check("调用了工具轮次", calls.length >= 2, String(calls.length));
  const toolMessage = calls[1].messages.find((m) => m.role === "tool");
  check("工具结果回灌给模型", Boolean(toolMessage) && toolMessage.content.includes("records"), String(toolMessage?.content).slice(0, 80));
  check("首轮请求的工具配对正确", toolPairsValid(calls[0].messages));
  const toolMessages = calls[1].messages.filter((m) => m.role === "tool");
  check(
    "模型拆成两次调用，后端返回合并提示",
    toolMessages.length === 2 && toolMessages[1].content.includes("并入"),
    toolMessages.map((m) => m.content).join(" | ").slice(0, 260),
  );

  // 第二轮：带着上一轮历史继续问。旧实现会把 assistant.tool_calls 过滤掉只留 tool 消息，
  // 接口直接 400：Messages with role 'tool' must be a response to a preceding message with 'tool_calls'。
  calls.length = 0;
  await chatModule.runChat(deps, result.history, "那这条是几点的课？");
  check("第二轮带上了工具上下文", calls[0].messages.some((m) => m.role === "tool"), String(calls[0].messages.length));
  check("第二轮工具配对正确", toolPairsValid(calls[0].messages), JSON.stringify(calls[0].messages.map((m) => m.role)));

  // 旧版本存下来的坏历史（孤立 tool 消息）要被丢掉，不能原样发给模型
  calls.length = 0;
  await chatModule.runChat(
    deps,
    [
      { role: "tool", tool_call_id: "d2aa85e8-d07f-4cea-810c-099b3143f309", content: "{}" },
      { role: "user", content: "确认" },
    ],
    "确认",
  );
  check("孤立 tool 消息被丢掉", calls[0].messages.every((m) => m.role !== "tool"), JSON.stringify(calls[0].messages.map((m) => m.role)));

  const lessonsFile = path.join(tmp, "data", "lessons.json");
  check("课时已落盘", existsSync(lessonsFile));
  const records = existsSync(lessonsFile) ? JSON.parse(readFileSync(lessonsFile, "utf8")).records : [];
  check("记录条数 1", records.length === 1, String(records.length));
  check("内容正确", records[0]?.subject === "数学" && records[0]?.date === "2026-11-26", JSON.stringify(records[0] || {}).slice(0, 120));
  check(
    "同一节课的两名学生合在一条记录",
    records[0]?.students?.join(",") === "张三,李四" && records[0]?.grade === "初二",
    JSON.stringify(records[0] || {}).slice(0, 160),
  );
} finally {
  globalThis.fetch = realFetch;
  await handle.close();
  await removeSmokeDir(tmp);
}

if (failures > 0) {
  console.error(`\n${failures} 项失败`);
  process.exit(1);
}
console.log("\nchat smoke 全过");
