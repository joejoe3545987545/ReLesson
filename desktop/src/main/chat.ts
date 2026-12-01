import { SettingsStore } from "./settings";

export interface ChatMessage {
  role: "system" | "user" | "assistant" | "tool";
  content: string;
  tool_calls?: unknown;
  tool_call_id?: string;
}

interface ToolCall {
  id: string;
  type: "function";
  function: { name: string; arguments: string };
}

interface ChatDeps {
  backendBase: string;
  token: string;
  settings: SettingsStore;
}

const TOOLS = [
  {
    type: "function",
    function: {
      name: "add_lesson_text",
      description: "用一句中文记录课时，例如「11月26号下午2点到4点 数学 张三 初二」。",
      parameters: {
        type: "object",
        properties: {
          text: { type: "string", description: "包含日期、时间、科目、学生、年级的整句话" },
          force: { type: "boolean", description: "时间与已有记录重叠时是否强制写入" },
        },
        required: ["text"],
      },
    },
  },
  {
    type: "function",
    function: {
      name: "add_expense_text",
      description: "用一句中文记录路费或住宿，例如「11月3号到5号路费120」「11月4号住宿200」。",
      parameters: {
        type: "object",
        properties: { text: { type: "string" } },
        required: ["text"],
      },
    },
  },
  {
    type: "function",
    function: {
      name: "list_lessons",
      description: "按日期区间查询课时记录（含课时费）。",
      parameters: {
        type: "object",
        properties: {
          from: { type: "string", description: "开始日期 YYYY-MM-DD，可省略" },
          to: { type: "string", description: "结束日期 YYYY-MM-DD，可省略" },
        },
      },
    },
  },
  {
    type: "function",
    function: {
      name: "summarize",
      description: "统计某段时间的课时数、时长和课时费。",
      parameters: {
        type: "object",
        properties: {
          from: { type: "string" },
          to: { type: "string" },
        },
      },
    },
  },
  {
    type: "function",
    function: {
      name: "delete_lessons",
      description: "删除某段日期的课时；confirm=false 时只预览要删哪些。",
      parameters: {
        type: "object",
        properties: {
          text: { type: "string", description: "例如「11月26号的删除」" },
          confirm: { type: "boolean" },
        },
        required: ["text"],
      },
    },
  },
  {
    type: "function",
    function: {
      name: "get_pricing",
      description: "查看当前课时费规则。",
      parameters: { type: "object", properties: {} },
    },
  },
  {
    type: "function",
    function: {
      name: "expense_summary",
      description: "查看报销（路费/住宿）汇总。",
      parameters: { type: "object", properties: {} },
    },
  },
];

async function callTool(deps: ChatDeps, name: string, args: unknown): Promise<string> {
  const response = await fetch(`${deps.backendBase}/api/tool`, {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-ReLesson-Token": deps.token },
    body: JSON.stringify({ name, arguments: args ?? {} }),
  });
  const text = await response.text();
  return response.ok ? text : JSON.stringify({ ok: false, status: response.status, body: text });
}

export async function runChat(
  deps: ChatDeps,
  history: ChatMessage[],
  userText: string,
  onStatus?: (text: string) => void,
): Promise<{ reply: string; history: ChatMessage[] }> {
  const key = deps.settings.apiKey();
  if (!key) {
    throw new Error("还没有配置模型 API Key（设置 → 模型）");
  }
  const conf = deps.settings.summary();
  const messages: ChatMessage[] = [
    {
      role: "system",
      content:
        "你是 ReLesson 的记账助手。用户可以让你记录课时、路费、住宿，或者查询统计。" +
        "需要数据时必须调用工具，不要自己编造金额或条数。" +
        "记录前如果信息不足（缺日期、时间、科目、金额），先问清楚再调用工具。" +
        "日期按 YYYY-MM-DD 传给工具。回答用简体中文，简短、直接。",
    },
    ...history,
    { role: "user", content: userText },
  ];

  let reply = "";
  for (let round = 0; round < 6; round += 1) {
    onStatus?.(round === 0 ? "思考中…" : "继续处理…");
    const response = await fetch(`${conf.baseUrl.replace(/\/$/, "")}/chat/completions`, {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: `Bearer ${key}` },
      body: JSON.stringify({ model: conf.model, messages, tools: TOOLS, temperature: 0.2 }),
    });
    if (!response.ok) {
      const body = await response.text();
      throw new Error(`模型接口返回 ${response.status}：${body.slice(0, 300)}`);
    }
    const payload = (await response.json()) as {
      choices?: Array<{ message: { content?: string | null; tool_calls?: ToolCall[] } }>;
    };
    const message = payload.choices?.[0]?.message;
    if (!message) throw new Error("模型没有返回内容");
    messages.push({
      role: "assistant",
      content: message.content ?? "",
      tool_calls: message.tool_calls,
    } as ChatMessage);

    const calls = message.tool_calls ?? [];
    if (calls.length === 0) {
      reply = message.content ?? "";
      break;
    }
    for (const call of calls) {
      onStatus?.(`执行 ${call.function.name}…`);
      let parsed: unknown = {};
      try {
        parsed = JSON.parse(call.function.arguments || "{}");
      } catch {
        parsed = {};
      }
      const result = await callTool(deps, call.function.name, parsed);
      messages.push({ role: "tool", tool_call_id: call.id, content: result });
    }
  }

  const clean = messages.filter(
    (item) => item.role !== "system" && !(item.role === "assistant" && !item.content && item.tool_calls),
  );
  return { reply: reply || "已经处理好了。", history: clean };
}
