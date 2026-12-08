// 「规则管理」页签：默认规则选择器、各规则课时占比环形图、兜底单价折叠区。
// 用法：node lesson-tracker/tests/rule_admin_dom_test.mjs
// 需要先用 lesson.py gallery 生成总览页（RE_LESSON_GALLERY 可指定）。
import { readFileSync } from 'node:fs';
import { createContext, runInContext } from 'node:vm';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const gallery = process.env.RE_LESSON_GALLERY || join(here, '..', '..', '课时表总览.html');

let passed = 0;
const failures = [];
function check(name, ok, detail) {
  if (ok) { passed += 1; console.log('  ok   ' + name); }
  else { failures.push(name + (detail ? ' → ' + detail : '')); console.log('  FAIL ' + name + (detail ? ' → ' + detail : '')); }
}
const tick = () => new Promise((resolve) => setTimeout(resolve, 0));

const RULES = [
  { id: 'rbig', name: '大班笔试', fixed: true, class_type: 'big', amount: 0, rates: [], start_from: 2, extra_per_student: 0 },
  { id: 'rsmall', name: '小班加价', fixed: false, class_type: 'small', amount: 0, rates: [], start_from: 2, extra_per_student: 50 }
];
const TIERS = [
  { id: 'primary', name: '小学', grades: ['六年级'], hourly: 80, group: { start_from: 2, extra_per_student: 0 } },
  { id: 'junior', name: '初中', grades: ['初二'], hourly: 100, group: { start_from: 2, extra_per_student: 0 } },
  { id: 'senior', name: '高中', grades: ['高一'], hourly: 120, group: { start_from: 2, extra_per_student: 0 } }
];

const record = (over) => Object.assign(
  { id: 'L', date: '2026-11-13', start: '10:00', end: '12:00', subject: '数学', students: ['张三'], grade: '初二', note: '', mins: 60 },
  over,
);

function load(options = {}) {
  const html = readFileSync(gallery, 'utf8');
  const slice = (startMark, endMark) => {
    const begin = html.indexOf(startMark);
    const end = html.indexOf(endMark);
    if (begin < 0 || end < 0) throw new Error('总览页里找不到标记 ' + startMark);
    return html.slice(begin, end);
  };
  const block = [
    slice('/* LESSON-RULE-BEGIN */', '/* LESSON-RULE-END */'),
    slice('/* RULE-STATS-BEGIN */', '/* RULE-STATS-END */'),
    slice('/* RULES-VIEW-BEGIN */', '/* RULES-VIEW-END */'),
  ].join('\n');
  const calls = { fetches: [], toasts: [], rateLines: 0 };
  const panel = { innerHTML: '', querySelectorAll: () => [] };
  const elements = {
    'default-rule-select': { value: options.selectValue || '' },
    'default-rule-msg': { textContent: '', className: '' },
    'rule-msg': { textContent: '', className: '' }
  };
  const sandbox = {
    document: { getElementById: (id) => (id === 'panel' ? panel : elements[id] || null) },
    location: { protocol: 'http:', reload() { calls.reloaded = true; } },
    PRICING: { tiers: TIERS, rules: RULES, default_rule: options.defaultRule || '' },
    DATA: { records: options.records || [], defaults: { tiers: TIERS } },
    API_URL: '/api/pricing',
    draft: null,
    esc(v) { return String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); },
    money(v) { return v === null || v === undefined ? '待定价' : '¥' + Number(v).toFixed(2).replace(/\.00$/, ''); },
    hours(minutes) { const n = Number(minutes || 0) / 60; return n % 1 === 0 ? String(n) : n.toFixed(2).replace(/0+$/, '').replace(/\.$/, ''); },
    duration(r) { return Number(r && r.mins) || 0; },
    clone(v) { return JSON.parse(JSON.stringify(v)); },
    unmatchedHtml() { return ''; },
    examplePrice() { return '¥200'; },
    updateDraft() {},
    showToast(text) { calls.toasts.push(text); },
    renderRateLine() { calls.rateLines += 1; },
    renderPanel() { calls.panels = (calls.panels || 0) + 1; },
    fetch(url, opts) {
      calls.fetches.push({ url: String(url), body: opts && opts.body ? JSON.parse(opts.body) : null });
      return Promise.resolve({ json: () => Promise.resolve({ ok: true }) });
    },
    console,
  };
  createContext(sandbox);
  runInContext(block, sandbox, { filename: 'rule-admin.js' });
  return { sandbox, calls, panel, elements };
}

const BUCKET_RECORDS = [
  record({ id: 'A', rule: 'rbig', mins: 90 }),
  record({ id: 'B', rule: 'rbig', mins: 30 }),
  record({ id: 'C', rule: 'rsmall', mins: 60 }),
  record({ id: 'D', rule: 'r-gone', mins: 40 }),
  record({ id: 'E', rule: '', mins: 20 })
];

// 1. 分桶：节数 / 小时 / 占比 / 排序
{
  const { sandbox } = load({ records: BUCKET_RECORDS });
  const buckets = sandbox.ruleBuckets(BUCKET_RECORDS);
  check('分桶按小时从多到少', buckets.map((b) => b.key).join(',') === 'rbig,rsmall,__gone__,',
    JSON.stringify(buckets.map((b) => b.key)));
  check('大班两节 2 小时', buckets[0].sessions === 2 && buckets[0].minutes === 120, JSON.stringify(buckets[0]));
  check('小班一节 1 小时', buckets[1].sessions === 1 && buckets[1].minutes === 60, JSON.stringify(buckets[1]));
  check('已删规则单独一桶', buckets[2].label === '规则已删除', JSON.stringify(buckets[2]));
  check('按年级段一桶', buckets[3].label === '按年级段', JSON.stringify(buckets[3]));
  const total = buckets.reduce((sum, b) => sum + b.share, 0);
  check('占比加起来是 1', Math.abs(total - 1) < 1e-9, String(total));
  check('大班占一半', Math.abs(buckets[0].share - 0.5) < 1e-9, String(buckets[0].share));
}

// 2. 环形图
{
  const { sandbox } = load({ records: BUCKET_RECORDS });
  const buckets = sandbox.ruleBuckets(BUCKET_RECORDS);
  const svg = sandbox.donutHtml(buckets);
  check('环形图有 4 段', (svg.match(/<circle/g) || []).length === 4, svg.slice(0, 200));
  check('环形图有 dasharray', svg.indexOf('stroke-dasharray') >= 0);
  check('环形图中心是总小时', svg.indexOf('>4<') >= 0 && svg.indexOf('小时') >= 0, svg.slice(-200));
  check('没有课时时是空态', sandbox.donutHtml([]).indexOf('还没有课时') >= 0);
  const legend = sandbox.ruleLegendHtml(buckets);
  check('图例有规则名和节数', legend.indexOf('大班笔试') >= 0 && legend.indexOf('2 节') >= 0, legend.slice(0, 200));
  check('图例有百分比', legend.indexOf('50%') >= 0, legend);
  check('图例用三种颜色以上', (legend.match(/class="pie-dot"/g) || []).length === 4);
}

// 3. 默认规则选择器
{
  const { sandbox } = load({ defaultRule: 'rbig' });
  const options = sandbox.defaultRuleOptionsHtml();
  check('默认规则选中', options.indexOf('value="rbig" selected') >= 0, options);
  check('有不设默认这一项', options.indexOf('按年级段（不设默认）') >= 0);
  check('规则名带单价摘要', options.indexOf('大班笔试') >= 0, options);

  const dangling = load({ defaultRule: 'r-old' });
  const danglingOptions = dangling.sandbox.defaultRuleOptionsHtml();
  check('默认规则被删时有提示', danglingOptions.indexOf('规则已删除（按年级段）') >= 0, danglingOptions);
}

// 4. 页面 HTML 结构
{
  const { sandbox } = load({ records: BUCKET_RECORDS, defaultRule: 'rsmall' });
  const html = sandbox.ruleAdminHtml();
  check('有规则管理标题', html.indexOf('<h2>规则管理</h2>') >= 0, html.slice(0, 160));
  check('有默认规则下拉', html.indexOf('id="default-rule-select"') >= 0);
  check('有保存默认规则按钮', html.indexOf('saveDefaultRule()') >= 0);
  check('有占比卡片', html.indexOf('各规则课时占比') >= 0 && html.indexOf('class="donut"') >= 0);
  check('兜底单价是折叠的', html.indexOf('<details class="tier-fold"') >= 0
    && html.indexOf('年级段兜底单价') >= 0, html.slice(0, 400));
  check('兜底单价里有保存按钮', html.indexOf('id="save-rules"') >= 0);
  check('显示现在的默认规则', html.indexOf('现在默认：') >= 0 && html.indexOf('小班加价') >= 0, html.slice(0, 600));
}

// 5. 保存默认规则
{
  const { sandbox, calls, elements } = load({ records: BUCKET_RECORDS, defaultRule: '' });
  elements['default-rule-select'].value = 'rbig';
  await sandbox.saveDefaultRule();
  await tick();
  const post = calls.fetches.find((f) => f.body && f.body.default_rule !== undefined);
  check('保存默认规则 POST /api/pricing', Boolean(post) && post.url === '/api/pricing', JSON.stringify(post));
  check('请求体带 default_rule', Boolean(post) && post.body.default_rule === 'rbig', JSON.stringify(post && post.body));
  check('请求体带三段单价', Boolean(post) && Array.isArray(post.body.tiers) && post.body.tiers.length === 3,
    JSON.stringify(post && post.body && post.body.tiers));
  check('保存后内存里也更新了', sandbox.PRICING.default_rule === 'rbig', String(sandbox.PRICING.default_rule));
  check('保存后提示', calls.toasts.join('').indexOf('默认规则已保存') >= 0, JSON.stringify(calls.toasts));
  check('保存后重绘了顶部单价行', calls.rateLines >= 1);
}

// 6. 保存失败不静默
{
  const { sandbox, elements } = load({ records: [], defaultRule: '' });
  elements['default-rule-select'].value = 'nope';
  sandbox.fetch = () => Promise.resolve({ json: () => Promise.resolve({ ok: false, error: '规则不存在' }) });
  await sandbox.saveDefaultRule();
  await tick();
  check('失败时把错误显示出来', elements['default-rule-msg'].textContent.indexOf('规则不存在') >= 0,
    elements['default-rule-msg'].textContent);
  check('失败时内存不改', sandbox.PRICING.default_rule === '', String(sandbox.PRICING.default_rule));
}

console.log('');
console.log(passed + ' passed, ' + failures.length + ' failed');
if (failures.length) {
  for (const f of failures) console.log('  - ' + f);
  process.exit(1);
}
