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
      description:
        "用一句中文记录课时，例如「11月26号下午2点到4点 数学 张三 初二」。" +
        "多个学生一起上同一节课时，必须把他们写在同一个 text 里（如「数学 张三、李四、王五 初二」），" +
        "只调用一次；不要按学生或年级拆成多次调用。",
      parameters: {
        type: "object",
        properties: {
          text: { type: "string", description: "包含日期、时间、科目、学生、年级的整句话；同一节课的多个学生写在同一句里" },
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
  {
    type: "function",
    function: {
      name: "list_teachers",
      description: "查看所有老师及其课时/报销统计，也能确认当前老师是谁。",
      parameters: { type: "object", properties: {} },
    },
  },
  {
    type: "function",
    function: {
      name: "add_teacher",
      description: "新建一位老师（课时和报销独立管理）。",
      parameters: {
        type: "object",
        properties: { name: { type: "string", description: "老师名字" } },
        required: ["name"],
      },
    },
  },
  {
    type: "function",
    function: {
      name: "select_teacher",
      description: "切换当前老师，之后的课时/报销都记到这位老师名下。",
      parameters: {
        type: "object",
        properties: { teacher: { type: "string", description: "老师名字或 id" } },
        required: ["teacher"],
      },
    },
  },
  {
    type: "function",
    function: {
      name: "rename_teacher",
      description: "给老师改名。",
      parameters: {
        type: "object",
        properties: {
          teacher: { type: "string", description: "老师名字或 id" },
          name: { type: "string", description: "新名字" },
        },
        required: ["teacher", "name"],
      },
    },
  },
  {
    type: "function",
    function: {
      name: "delete_teacher",
      description: "删除老师（数据移到回收站）；confirm=false 时只预览要删什么。",
      parameters: {
        type: "object",
        properties: {
          teacher: { type: "string", description: "老师名字或 id" },
          confirm: { type: "boolean" },
        },
        required: ["teacher"],
      },
    },
  },
];

function toolCallIds(message: ChatMessage): string[] {
  const calls = Array.isArray(message.tool_calls) ? (message.tool_calls as ToolCall[]) : [];
  return calls.map((call) => call?.id).filter((id): id is string => Boolean(id));
}

/**
 * 把历史记录整理成模型接口能接受的样子。
 *
 * 接口对工具消息的要求是「role=tool 必须是对前面某条 assistant.tool_calls 的回应」，
 * 所以要么把 assistant（带 tool_calls）和它的全部 tool 回应一起留着，要么整组丢掉；
 * 只留一半就会 400：Messages with role 'tool' must be a response to a preceding
 * message with 'tool_calls'。
 */
export function sanitizeHistory(history: ChatMessage[]): ChatMessage[] {
  const kept: ChatMessage[] = [];
  for (let index = 0; index < history.length; index += 1) {
    const message = history[index];
    if (!message || message.role === "system" || message.role === "tool") continue;

    const ids = message.role === "assistant" ? toolCallIds(message) : [];
    if (ids.length === 0) {
      kept.push(message);
      continue;
    }

    const answers = new Map<string, ChatMessage>();
    let cursor = index + 1;
    while (cursor < history.length && history[cursor]?.role === "tool") {
      const id = history[cursor].tool_call_id ?? "";
      if (ids.includes(id) && !answers.has(id)) answers.set(id, history[cursor]);
      cursor += 1;
    }
    if (answers.size === ids.length) {
      kept.push(message);
      for (const id of ids) kept.push(answers.get(id) as ChatMessage);
    }
    index = cursor - 1;
  }
  return kept;
}

async function callTool(deps: ChatDeps, name: string, args: unknown): Promise<string> {  const response = await fetch(`${deps.backendBase}/api/tool`, {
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
        "用户可能管理多位老师：课时/报销工具默认作用于「当前老师」，要换人先调用 select_teacher 或 list_teachers 确认。" +
        "记录前如果信息不足（缺日期、时间、科目、金额），先问清楚再调用工具。" +
        "同一时间段（如 8 点到 10 点）一起上课的多名学生属于同一节课：一条记录、一次 add_lesson_text 调用，" +
        "把所有学生写在同一句里；即使学生年级不同也不要按学生或年级拆成多条，年级按句中最先出现的记。" +
        "「佚名」「匿名」是正常的学生名（表示没填真名），照常用工具记录，不要拒收。" +
        "新增或删除老师后，提醒用户回「老师列表」主页查看。" +
        "日期按 YYYY-MM-DD 传给工具。回答用简体中文，简短、直接。",
    },
    ...sanitizeHistory(history),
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

  // 回传给渲染进程的历史里保留完整的「assistant.tool_calls + tool 回应」，
  // 下一轮才能接着上下文；不完整的工具组由 sanitizeHistory 在下一次请求前丢掉。
  const clean = sanitizeHistory(messages.filter((item) => item.role !== "system"));
  return { reply: reply || "已经处理好了。", history: clean };
}
