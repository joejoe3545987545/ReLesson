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

  // 课时费规则：配好年级单价 → 建规则 → 应用到当天 → 价格按规则算
  const headers = { "Content-Type": "application/json", "X-ReLesson-Token": handle.token };
  const pricingRes = await fetch(`${handle.baseUrl}/api/pricing`, {
    method: "POST",
    headers,
    body: JSON.stringify({
      tiers: [{ id: "junior", grades: ["初二"], hourly: 100 }],
    }),
  });
  check("设置年级单价", pricingRes.ok, String(pricingRes.status));

  const ruleRes = await fetch(`${handle.baseUrl}/api/pricing-rules`, {
    method: "POST",
    headers,
    body: JSON.stringify({
      action: "create",
      rule: { name: "大班笔试", fixed: true, class_type: "big" },
    }),
  });
  const ruleBody = await ruleRes.json();
  check(
    "新建课时费规则",
    ruleRes.ok && ruleBody.ok && (ruleBody.rules || []).length === 1,
    JSON.stringify(ruleBody).slice(0, 200),
  );
  const ruleId = (ruleBody.rules || [])[0]?.id;

  const dayRes = await fetch(`${handle.baseUrl}/api/lessons`, {
    method: "POST",
    headers,
    body: JSON.stringify({ action: "set_day_rule", date: "2026-11-26", rule: ruleId }),
  });
  const dayBody = await dayRes.json();
  check(
    "当天所有课换规则",
    dayRes.ok && dayBody.ok && dayBody.count === 1,
    JSON.stringify(dayBody).slice(0, 200),
  );
  const dayPrice = (dayBody.prices || {})[Object.keys(dayBody.prices || {})[0]] || {};
  check(
    "价格按规则算",
    dayPrice.total === 100 && dayPrice.rule && dayPrice.rule.name === "大班笔试",
    JSON.stringify(dayPrice).slice(0, 200),
  );

  // 规则里填「每节课金额」：不看时长/人数，直接按金额算
  const amountRuleRes = await fetch(`${handle.baseUrl}/api/pricing-rules`, {
    method: "POST",
    headers,
    body: JSON.stringify({
      action: "create",
      rule: { name: "面试按节", class_type: "big", amount: 260 },
    }),
  });
  const amountRuleBody = await amountRuleRes.json();
  const amountRule = (amountRuleBody.rules || []).find((r) => r.name === "面试按节") || {};
  check("新建带金额的规则", amountRuleRes.ok && amountRule.amount === 260, JSON.stringify(amountRuleBody).slice(0, 200));
  const amountDayRes = await fetch(`${handle.baseUrl}/api/lessons`, {
    method: "POST",
    headers,
    body: JSON.stringify({ action: "set_day_rule", date: "2026-11-26", rule: amountRule.id }),
  });
  const amountDayBody = await amountDayRes.json();
  const amountPrice = (amountDayBody.prices || {})[Object.keys(amountDayBody.prices || {})[0]] || {};
  check(
    "规则金额直接当课时费",
    amountDayBody.ok && amountPrice.total === 260,
    JSON.stringify(amountPrice).slice(0, 200),
  );

  // 小班课按年级设每小时课时费：这节初二是 1 小时 → 150
  const gradedRuleRes = await fetch(`${handle.baseUrl}/api/pricing-rules`, {
    method: "POST",
    headers,
    body: JSON.stringify({
      action: "create",
      rule: {
        name: "小班按年级",
        class_type: "small",
        fixed: true,
        rates: [{ grade: "初中", hourly: 150 }, { grade: "高中", hourly: 180 }],
      },
    }),
  });
  const gradedRuleBody = await gradedRuleRes.json();
  const gradedRule = (gradedRuleBody.rules || []).find((r) => r.name === "小班按年级") || {};
  check(
    "新建按年级单价规则",
    gradedRuleRes.ok && (gradedRule.rates || []).length === 2 && gradedRule.rates[0].hourly === 150,
    JSON.stringify(gradedRuleBody).slice(0, 240),
  );
  const gradedDayRes = await fetch(`${handle.baseUrl}/api/lessons`, {
    method: "POST",
    headers,
    body: JSON.stringify({ action: "set_day_rule", date: "2026-11-26", rule: gradedRule.id }),
  });
  const gradedDayBody = await gradedDayRes.json();
  const gradedPrice = (gradedDayBody.prices || {})[Object.keys(gradedDayBody.prices || {})[0]] || {};
  check(
    "按年级单价算课时费",
    gradedDayBody.ok && gradedPrice.hourly === 150 && gradedPrice.total === 150,
    JSON.stringify(gradedPrice).slice(0, 240),
  );

  // 老师的默认规则：设好以后新记的课自动带上
  const defaultRuleRes = await fetch(`${handle.baseUrl}/api/pricing`, {
    method: "POST",
    headers,
    body: JSON.stringify({
      tiers: [{ id: "junior", grades: ["初二"], hourly: 100 }],
      default_rule: gradedRule.id,
    }),
  });
  const defaultRuleBody = await defaultRuleRes.json();
  check(
    "设置默认课时费规则",
    defaultRuleRes.ok && defaultRuleBody.ok && defaultRuleBody.default_rule === gradedRule.id,
    JSON.stringify(defaultRuleBody).slice(0, 200),
  );
  const defaultSayRes = await fetch(`${handle.baseUrl}/api/lessons`, {
    method: "POST",
    headers,
    body: JSON.stringify({ action: "say", text: "11月28号上午9点到10点 英语 李四 初二" }),
  });
  const defaultSayBody = await defaultSayRes.json();
  check(
    "新课时自动带默认规则",
    defaultSayRes.ok && (defaultSayBody.records || [])[0]?.rule === gradedRule.id,
    JSON.stringify(defaultSayBody).slice(0, 240),
  );

  // 「佚名」是正常学生名，不能被人名清洗吃掉
  const anonRes = await fetch(`${handle.baseUrl}/api/tool`, {
    method: "POST",
    headers,
    body: JSON.stringify({
      name: "add_lesson_text",
      arguments: { text: "11月30号上午9点到10点 数学 佚名 初二" },
    }),
  });
  const anonBody = await anonRes.json();
  check(
    "佚名也能记进去",
    anonRes.ok && anonBody.ok && (anonBody.records || [])[0]?.students?.join() === "佚名",
    JSON.stringify(anonBody).slice(0, 240),
  );

  const lessonsFile = path.join(tmp, "data", "lessons.json");
  check("数据已落盘", existsSync(lessonsFile));
  if (existsSync(lessonsFile)) {
    const payload = JSON.parse(readFileSync(lessonsFile, "utf8"));
    check("记录条数", (payload.records || []).length === 4, String((payload.records || []).length));
    check(
      "规则写在记录里",
      (payload.records || []).some((rec) => rec.rule === gradedRule.id),
      JSON.stringify((payload.records || []).map((rec) => rec.rule)),
    );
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
