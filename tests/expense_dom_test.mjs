// 报销面板前端回归测试：用假 DOM 跑总览页里的 EXPENSE 代码块。
// 用法：node lesson-tracker/tests/expense_dom_test.mjs
import { readFileSync } from 'node:fs';
import { createContext, runInContext } from 'node:vm';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const here = dirname(fileURLToPath(import.meta.url));
const gallery = process.env.RE_LESSON_GALLERY || join(here, '..', '..', '课时表总览.html');

let passed = 0;
const failures = [];
function check(name, ok, detail) {
  if (ok) { passed += 1; console.log('  ok   ' + name); }
  else { failures.push(name + (detail ? ' → ' + detail : '')); console.log('  FAIL ' + name + (detail ? ' → ' + detail : '')); }
}

function makeInput(value) { return { value: String(value ?? '') }; }
function makePickButton(key, mode) {
  return {
    textContent: '',
    getAttribute(name) {
      if (name === 'data-key') return key;
      if (name === 'data-mode') return mode;
      return null;
    },
  };
}

function loadBlock(data) {
  const html = readFileSync(gallery, 'utf8');
  const begin = html.indexOf('/* EXPENSE-BEGIN */');
  const end = html.indexOf('/* EXPENSE-END */');
  if (begin < 0 || end < 0) throw new Error('总览页里找不到 EXPENSE 标记');
  const confirmBegin = html.indexOf('/* SAY-CONFIRM-BEGIN */');
  const confirmEnd = html.indexOf('/* SAY-CONFIRM-END */');
  if (confirmBegin < 0) throw new Error('总览页里找不到 SAY-CONFIRM 标记');
  const pickBegin = html.indexOf('/* CALPICK-BEGIN */');
  const pickEnd = html.indexOf('/* CALPICK-END */');
  if (pickBegin < 0) throw new Error('总览页里找不到 CALPICK 标记');
  const block = html.slice(pickBegin, pickEnd) + '\n' + html.slice(begin, end) + '\n' + html.slice(confirmBegin, confirmEnd);
  const elements = {
    panel: { innerHTML: '' },
    toast: { textContent: '', style: {} },
    'say-confirm': { innerHTML: '', style: { display: 'none' } },
    calpick: { innerHTML: '', style: { display: 'none', left: '', top: '' } },
  };
  const inputs = {};
  const rows = new Map();
  const pickButtons = new Map();
  // 日期浮层是 fixed 定位，靠 window 的 scroll/resize 事件重新贴回按钮；
  // 这里给个能收集监听器的假 window，方便测「滚动后浮层跟着走」。
  const listeners = {};
  const fakeWindow = {
    innerWidth: 1200,
    innerHeight: 800,
    addEventListener(type, fn) { (listeners[type] = listeners[type] || []).push(fn); },
  };
  const fire = (type) => (listeners[type] || []).forEach((fn) => fn());
  const calls = { toasts: [], posts: [], reloads: 0, opened: [], responseQueue: [], response: { ok: true, warnings: [] } };
  const document = {
    getElementById(id) { return elements[id] || inputs[id] || null; },
    querySelector(sel) {
      const row = /\.exp-row\[data-id="([^"]+)"\]/.exec(sel);
      if (row) return rows.get(row[1]) || null;
      const pick = /\.date-pick\[data-key="([^"]+)"\]/.exec(sel);
      if (pick) return pickButtons.get(pick[1]) || null;
      return null;
    },
    addEventListener() {},
  };
  const sandbox = {
    document,
    window: fakeWindow,
    location: { reload() { calls.reloads += 1; } },
    DATA: { expenses: data, expenseLinks: { master: '' } },
    money(v) { return '¥' + Number(v).toFixed(2).replace(/\.00$/, ''); },
    esc(v) { return String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); },
    showToast(text) { calls.toasts.push(text); },
    apiBase() { return ''; },
    openViaServer(url) { calls.opened.push(url); },
    fetch(url, opts) {
      calls.posts.push({ url, body: JSON.parse(opts.body) });
      const response = calls.responseQueue.length ? calls.responseQueue.shift() : calls.response;
      return Promise.resolve({ json: () => Promise.resolve(response) });
    },
    console,
  };
  createContext(sandbox);
  runInContext(block, sandbox, { filename: 'expense.js' });
  return {
    sandbox, elements, inputs, rows, calls, fire, listeners,
    confirmBox: elements['say-confirm'],
    calpick: elements.calpick,
    setPickButton: (key, btn) => pickButtons.set(key, btn),
  };
}

const sample = [
  { id: 'E20261103-01', kind: 'travel', from: '2026-11-03', to: '2026-11-05', amount: 100, note: '杭州来回' },
  { id: 'E20261104-01', kind: 'lodging', date: '2026-11-04', amount: 20, note: '汉庭' },
];

// 1. 面板渲染
{
  const { sandbox, elements } = loadBlock(sample);
  sandbox.renderExpensePanel();
  const html = elements.panel.innerHTML;
  check('渲染出报销标题', html.indexOf('<h2>报销</h2>') >= 0);
  check('路费合计卡片', html.indexOf('路费 · 1 条') >= 0, html.slice(0, 400));
  check('住宿合计卡片', html.indexOf('住宿 · 1 晚') >= 0);
  check('合计 120', html.indexOf('¥120') >= 0);
  check('按月分组', html.indexOf('2026 年 11 月') >= 0);
  check('两条记录都渲染', (html.match(/class="exp-row"/g) || []).length === 2);
  check('路费跨 3 天提示', html.indexOf('3 天') >= 0);
  check('住宿显示 1 晚', html.indexOf('1 晚') >= 0);
  check('有新增路费表单', html.indexOf('添加路费') >= 0 && html.indexOf('data-key="new-travel"') >= 0);
  check('有新增住宿表单', html.indexOf('添加住宿') >= 0 && html.indexOf('data-key="new-lodging"') >= 0);
  check('路费行日期用日历按钮', html.indexOf('data-key="row:E20261103-01"') >= 0 && html.indexOf('11-03 ~ 11-05（3 天）') >= 0, html.slice(0, 600));
  check('住宿行日期用日历按钮', html.indexOf('data-key="row:E20261104-01"') >= 0 && html.indexOf('11-04') >= 0);
  check('备注已填充', html.indexOf('杭州来回') >= 0);
}

// 2. 空状态
{
  const { sandbox, elements } = loadBlock([]);
  sandbox.renderExpensePanel();
  check('空状态提示', elements.panel.innerHTML.indexOf('还没有报销记录') >= 0);
  check('空状态也有合计', elements.panel.innerHTML.indexOf('¥0') >= 0);
}

const tick = () => new Promise((r) => setTimeout(r, 0));

// 3. 编辑行 → 保存请求（日期用日历选）
{
  const { sandbox, rows, calls, setPickButton } = loadBlock(sample);
  sandbox.renderExpensePanel();
  rows.set('E20261103-01', {
    getAttribute: () => 'travel',
    querySelector: (sel) => ({
      '.amount': makeInput('150.5'),
      '.note': makeInput('改到周末'),
    }[sel]),
  });
  setPickButton('row:E20261103-01', makePickButton('row:E20261103-01', 'range'));
  sandbox.openPickerFor({ getAttribute: (n) => ({ 'data-key': 'row:E20261103-01', 'data-mode': 'range' }[n] || null) });
  sandbox.pickerPick('2026-11-04');
  sandbox.pickerPick('2026-11-06');
  sandbox.applyPicker();
  sandbox.saveExpenseRow('E20261103-01');
  await tick();
  const post = calls.posts[0];
  check('保存走 /api/expenses', post && post.url === '/api/expenses', post && post.url);
  check('保存动作 save', post && post.body.action === 'save');
  check('保存带编号', post && post.body.expense.id === 'E20261103-01');
  check('保存带日历选的新日期', post && post.body.expense.from === '2026-11-04' && post.body.expense.to === '2026-11-06', JSON.stringify(post && post.body.expense));
  check('保存带新金额', post && post.body.expense.amount === '150.5');
  check('保存后刷新页面', calls.reloads === 1, String(calls.reloads));
}

// 4. 住宿行保存（日历选一天）
{
  const { sandbox, rows, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  rows.set('E20261104-01', {
    getAttribute: () => 'lodging',
    querySelector: (sel) => ({
      '.amount': makeInput('25'),
      '.note': makeInput(''),
    }[sel]),
  });
  sandbox.openPickerFor({ getAttribute: (n) => ({ 'data-key': 'row:E20261104-01', 'data-mode': 'day' }[n] || null) });
  sandbox.pickerPick('2026-11-05');
  sandbox.applyPicker();
  sandbox.saveExpenseRow('E20261104-01');
  await tick();
  const post = calls.posts[0];
  check('住宿保存用 date', post && post.body.expense.date === '2026-11-05' && !post.body.expense.from, JSON.stringify(post && post.body.expense));
  check('住宿保存金额', post && post.body.expense.amount === '25');
}

// 4b. 路费只选一天：起止同一天
{
  const { sandbox, rows, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  rows.set('E20261103-01', {
    getAttribute: () => 'travel',
    querySelector: (sel) => ({ '.amount': makeInput('30'), '.note': makeInput('') }[sel]),
  });
  sandbox.openPickerFor({ getAttribute: (n) => ({ 'data-key': 'row:E20261103-01', 'data-mode': 'range' }[n] || null) });
  sandbox.pickerPick('2026-11-07');
  sandbox.applyPicker();
  sandbox.saveExpenseRow('E20261103-01');
  await tick();
  const post = calls.posts[0];
  check('路费只选一天 → 起止都是那天', post && post.body.expense.from === '2026-11-07' && post.body.expense.to === '2026-11-07', JSON.stringify(post && post.body.expense));
}

// 5. 删除（页面内两次点击确认，不用浏览器弹窗）
{
  const { sandbox, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  sandbox.deleteExpenseRow('E20261103-01');
  await tick();
  check('第一次点删除只提示确认', calls.posts.length === 0 && calls.toasts.some((t) => t.indexOf('再点一次') >= 0), String(calls.toasts));
  sandbox.deleteExpenseRow('E20261103-01');
  await tick();
  const post = calls.posts[0];
  check('再点一次才真的删', post && post.body.action === 'delete' && post.body.id === 'E20261103-01', JSON.stringify(post && post.body));
  check('删除后刷新', calls.reloads === 1);
}
{
  const { sandbox, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  sandbox.deleteExpenseRow('E20261103-01');
  sandbox.deleteExpenseRow('E20261104-01'); // 换一条 → 重新计数，不删
  check('换一条记录不会误删', calls.posts.length === 0, String(calls.posts.length));
}

// 6. 新增路费（日期用日历选范围）
{
  const { sandbox, inputs, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  inputs['new-travel-amount'] = makeInput('88');
  inputs['new-travel-note'] = makeInput('地铁');
  sandbox.openPickerFor({ getAttribute: (n) => ({ 'data-key': 'new-travel', 'data-mode': 'range' }[n] || null) });
  sandbox.pickerPick('2026-12-01');
  sandbox.pickerPick('2026-12-03');
  sandbox.applyPicker();
  sandbox.addTravel();
  await tick();
  const post = calls.posts[0];
  check('新增路费请求', post && post.body.action === 'save' && post.body.expense.kind === 'travel');
  check('新增路费日期金额', post && post.body.expense.from === '2026-12-01' && post.body.expense.to === '2026-12-03' && post.body.expense.amount === '88', JSON.stringify(post && post.body.expense));
  check('新增后刷新', calls.reloads === 1);
}
{
  const { sandbox, inputs, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  inputs['new-travel-amount'] = makeInput('88');
  sandbox.addTravel();
  check('缺日期不发请求', calls.posts.length === 0);
  check('缺日期给提示', calls.toasts.some((t) => t.indexOf('选日期') >= 0), String(calls.toasts));
}
{
  const { sandbox, inputs, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  inputs['new-travel-amount'] = makeInput('60');
  sandbox.openPickerFor({ getAttribute: (n) => ({ 'data-key': 'new-travel', 'data-mode': 'range' }[n] || null) });
  sandbox.pickerPick('2026-12-05');
  sandbox.applyPicker();
  sandbox.addTravel();
  await tick();
  const post = calls.posts[0];
  check('路费只选一天也能加', post && post.body.expense.from === '2026-12-05' && post.body.expense.to === '2026-12-05', JSON.stringify(post && post.body.expense));
}

// 7. 新增住宿（日历选一天）
{
  const { sandbox, inputs, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  inputs['new-lodging-amount'] = makeInput('199');
  inputs['new-lodging-note'] = makeInput('如家');
  sandbox.openPickerFor({ getAttribute: (n) => ({ 'data-key': 'new-lodging', 'data-mode': 'day' }[n] || null) });
  sandbox.pickerPick('2026-12-02');
  sandbox.applyPicker();
  sandbox.addLodging();
  await tick();
  const post = calls.posts[0];
  check('新增住宿请求', post && post.body.expense.kind === 'lodging' && post.body.expense.date === '2026-12-02', JSON.stringify(post && post.body.expense));
  check('新增住宿金额', post && post.body.expense.amount === '199');
}
{
  const { sandbox, inputs, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  inputs['new-lodging-amount'] = makeInput('199');
  sandbox.addLodging();
  check('住宿缺日期被拦', calls.posts.length === 0 && calls.toasts.length > 0);
}

// 8. 打开报销总表
{
  const { sandbox, calls } = loadBlock(sample);
  sandbox.openExpenseMaster();
  check('打开报销总表走本地服务', calls.opened[0] === '/api/open-expense?master=1', String(calls.opened));
}

// 9. 跨月路费归到开始月份
{
  const { sandbox, elements } = loadBlock([
    { id: 'E20261230-01', kind: 'travel', from: '2026-12-30', to: '2027-01-02', amount: 60, note: '' },
  ]);
  sandbox.renderExpensePanel();
  const html = elements.panel.innerHTML;
  check('跨月路费只渲染一行', (html.match(/class="exp-row"/g) || []).length === 1);
  check('跨月归到开始月份', html.indexOf('2026 年 12 月') >= 0 && html.indexOf('2027 年 1 月') < 0);
}

// 10. 一句话自动识别
{
  const { sandbox, elements, inputs, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  check('有说一句话的输入框', elements.panel.innerHTML.indexOf('id="expense-say"') >= 0);
  check('有识别按钮', elements.panel.innerHTML.indexOf('识别并记录') >= 0);

  inputs['expense-say'] = makeInput('   ');
  sandbox.sayExpense();
  check('空话不发请求', calls.posts.length === 0);
  check('空话给提示', calls.toasts.some((t) => t.indexOf('先说一句') >= 0), String(calls.toasts));
}
{
  const { sandbox, elements, inputs, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  inputs['expense-say'] = makeInput('11月3号到5号路费100，4号酒店20');
  calls.response = {
    ok: true,
    created: [
      { id: 'E20261201-01', kind: 'lodging', date: '2026-12-01', amount: 50, note: '' },
      { id: 'E20261202-01', kind: 'lodging', date: '2026-12-02', amount: 50, note: '' },
    ],
    warnings: ['住宿给了日期段，拆成 2 条'],
  };
  sandbox.sayExpense();
  await tick();
  const post = calls.posts[0];
  check('识别请求带原文', post && post.body.action === 'say' && post.body.text.indexOf('11月3号') >= 0, JSON.stringify(post && post.body));
  check('识别后列表就地更新', elements.panel.innerHTML.indexOf('E20261201-01') >= 0);
  check('识别后弹提示带上警告', calls.toasts.some((t) => t.indexOf('记好了 2 条') >= 0 && t.indexOf('拆成 2 条') >= 0), String(calls.toasts));
}
{
  const { sandbox, inputs, calls } = loadBlock(sample);
  sandbox.renderExpensePanel();
  inputs['expense-say'] = makeInput('听不清的话');
  calls.response = { ok: false, error: '「听不清的话」没说日期——加上「11月3号」这种' };
  sandbox.sayExpense();
  await tick();
  check('识别失败提示原因', calls.toasts.some((t) => t.indexOf('没说日期') >= 0), String(calls.toasts));
}

// 11. 「11月4号酒店删除」：预览 → 确认 → 就地删掉
{
  const { sandbox, elements, inputs, calls, confirmBox } = loadBlock(sample);
  sandbox.renderExpensePanel();
  inputs['expense-say'] = makeInput('11月4号酒店删除');
  calls.responseQueue = [
    {
      ok: true,
      intent: 'delete',
      preview: true,
      message: '会删除 1 条报销，确认后执行',
      count: 1,
      matches: [{ id: 'E20261104-01', kind: 'lodging', date: '2026-11-04', amount: 20, note: '汉庭' }],
    },
    { ok: true, intent: 'delete', deleted: [{ id: 'E20261104-01' }], count: 1, message: '删掉了 1 条报销', warnings: [] },
  ];
  sandbox.sayExpense();
  await tick();
  check('报销删除：第一次不带 confirm', calls.posts[0].body.confirm === undefined, JSON.stringify(calls.posts[0].body));
  check('报销删除：页面内确认框', confirmBox.style.display === 'block' && confirmBox.innerHTML.indexOf('E20261104-01') >= 0, confirmBox.innerHTML);
  check('报销删除：还没真删', calls.posts.length === 1, String(calls.posts.length));
  sandbox.confirmSayDelete();
  await tick();
  check('报销删除：确认后带 confirm', calls.posts.length === 2 && calls.posts[1].body.confirm === true, JSON.stringify(calls.posts));
  check('报销删除：列表就地去掉', elements.panel.innerHTML.indexOf('E20261104-01') < 0);
}
{
  const { sandbox, inputs, calls, confirmBox } = loadBlock(sample);
  sandbox.renderExpensePanel();
  inputs['expense-say'] = makeInput('11月4号酒店删除');
  calls.response = {
    ok: true, intent: 'delete', preview: true, message: '会删除 1 条', count: 1,
    matches: [{ id: 'E20261104-01', kind: 'lodging', date: '2026-11-04', amount: 20, note: '汉庭' }],
  };
  sandbox.sayExpense();
  await tick();
  sandbox.cancelSayDelete();
  check('报销删除：取消就不删', calls.posts.length === 1 && confirmBox.style.display === 'none');
}

// 12. 日期浮层跟着页面滚动（fixed 定位只算一次坐标会「停在原地」）
{
  const { sandbox, elements, setPickButton, fire, listeners } = loadBlock(sample);
  sandbox.renderExpensePanel();
  const rect = { left: 100, top: 500, bottom: 520 };
  const btn = {
    getAttribute: (n) => ({ 'data-key': 'new-travel', 'data-mode': 'range' }[n] || null),
    getBoundingClientRect: () => ({ ...rect }),
  };
  setPickButton('new-travel', btn);
  sandbox.openPickerFor(btn);
  check('日历浮层打开时贴住按钮', elements.calpick.style.top === '526px', elements.calpick.style.top);
  check('注册了滚动监听', (listeners.scroll || []).length > 0, JSON.stringify(Object.keys(listeners)));

  rect.top = 100;
  rect.bottom = 120;  // 页面向下滚了 400px
  fire('scroll');
  check('滚动后浮层跟着上移', elements.calpick.style.top === '126px', elements.calpick.style.top);

  rect.top = -400;
  rect.bottom = -380;  // 按钮被滚出视口
  fire('scroll');
  check('按钮滚出视口就收起浮层', elements.calpick.style.display === 'none', elements.calpick.style.display);
}

console.log('');
console.log(passed + ' passed, ' + failures.length + ' failed');
if (failures.length) {
  for (const f of failures) console.log('  - ' + f);
  process.exit(1);
}
