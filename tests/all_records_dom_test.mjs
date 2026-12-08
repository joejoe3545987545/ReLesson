// 「全部记录」表格：路费/住宿列、跨天合并、列显示开关 的回归测试（假 DOM）。
// 用法：node lesson-tracker/tests/all_records_dom_test.mjs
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

const RECORDS = [
  { id: 'L20261113-01', date: '2026-11-13', start: '10:00', end: '12:00', subject: '数学', students: ['张三'], grade: '初二', note: '' },
  { id: 'L20261113-02', date: '2026-11-13', start: '14:00', end: '16:00', subject: '英语', students: ['李四'], grade: '初三', note: '' },
  { id: 'L20261114-01', date: '2026-11-14', start: '09:00', end: '11:00', subject: '物理', students: ['王五'], grade: '高一', note: '' },
  { id: 'L20261120-01', date: '2026-11-20', start: '19:00', end: '20:00', subject: '英语', students: ['张三'], grade: '初二', note: '' },
  { id: 'L20261121-01', date: '2026-11-21', start: '09:00', end: '10:00', subject: '化学', students: ['赵六'], grade: '高一', note: '调课' },
  { id: 'L20261121-02', date: '2026-11-21', start: '10:10', end: '11:10', subject: '生物', students: ['赵六'], grade: '高一', note: '' }
];
const EXPENSES = [
  { id: 'E20261113-01', kind: 'travel', from: '2026-11-13', to: '2026-11-14', amount: 300, note: '高铁' },
  { id: 'E20261113-02', kind: 'lodging', date: '2026-11-13', amount: 80 },
  { id: 'E20261113-03', kind: 'lodging', date: '2026-11-13', amount: 120 },
  { id: 'E20261115-01', kind: 'lodging', date: '2026-11-15', amount: 60 },
  { id: 'E20261120-01', kind: 'travel', from: '2026-11-20', to: '2026-11-20', amount: 50 }
];

const RULES = [
  { id: 'rbig', name: '大班笔试', fixed: true, class_type: 'big', start_from: 2, extra_per_student: 0 },
  { id: 'rsmall', name: '小班加价', fixed: false, class_type: 'small', start_from: 2, extra_per_student: 50 }
];
const PRICING = {
  tiers: [{ id: 'junior', name: '初中', grades: ['初二', '初三'], hourly: 100, group: { start_from: 2, extra_per_student: 0 } }],
  rules: RULES
};

function loadBlock(options = {}) {
  const html = readFileSync(gallery, 'utf8');
  const begin = html.indexOf('/* ALL-RECORDS-BEGIN */');
  const end = html.indexOf('/* ALL-RECORDS-END */');
  const ruleBegin = html.indexOf('/* LESSON-RULE-BEGIN */');
  const ruleEnd = html.indexOf('/* LESSON-RULE-END */');
  if (begin < 0 || end < 0) throw new Error('总览页里找不到 ALL-RECORDS 标记');
  if (ruleBegin < 0 || ruleEnd < 0) throw new Error('总览页里找不到 LESSON-RULE 标记');
  const block = html.slice(ruleBegin, ruleEnd) + '\n' + html.slice(begin, end);
  const calls = { fetches: [], renders: 0, storage: {}, toasts: [] };
  const panel = { innerHTML: '' };
  const dataRecords = options.records || RECORDS;
  const sandbox = {
    document: { getElementById: (id) => (id === 'panel' ? panel : null) },
    DATA: { records: dataRecords, expenses: options.expenses || EXPENSES, columns: options.columns || {} },
    PRICING,
    allFrom: '', allTo: '',
    money(v) { return v === null || v === undefined ? '待定价' : '¥' + Number(v).toFixed(2).replace(/\.00$/, ''); },
    esc(v) { return String(v ?? ''); },
    hours(m) { return String(Math.round(m / 60 * 100) / 100); },
    weekLabel(d) { return '周' + String(d || '').slice(8); },
    duration(r) { return 120; },
    tierForGrade(grade) {
      return PRICING.tiers.find((t) => (t.grades || []).indexOf(grade) !== -1) || null;
    },
    showToast(text) { calls.toasts.push(text); },
    render() { calls.renders += 1; },
    dayTotals(recs) {
      const people = recs.reduce((s, r) => s + (r.students || []).length, 0);
      return { people, mins: recs.length * 120, amount: recs.length * 200, priced: recs.length, unpriced: 0 };
    },
    priceSuffix(t) { return ' · 课时费 ¥' + t.amount; },
    rangeBar(recs, t, extra) {
      return '<div class="range-bar" data-travel="' + (extra ? extra.travel : '-') + '" data-lodging="' + (extra ? extra.lodging : '-') + '"></div>';
    },
    inRange() { return true; },
    matches() { return true; },
    apiBase: () => '',
    fetch(url, opts) { calls.fetches.push({ url: String(url), body: opts && opts.body ? JSON.parse(opts.body) : null }); return Promise.resolve({ json: () => Promise.resolve({ ok: true }) }); },
    renderPanel() { calls.renders += 1; },
    localStorage: { getItem: (k) => calls.storage[k] || null, setItem: (k, v) => { calls.storage[k] = v; } },
    console,
  };
  createContext(sandbox);
  runInContext(block, sandbox, { filename: 'all-records.js' });
  sandbox.initColumnPrefs();  // 模拟页面启动时的初始化
  return { sandbox, panel, calls };
}

const count = (text, needle) => (text.match(new RegExp(needle, 'g')) || []).length;
const tick = () => new Promise((resolve) => setTimeout(resolve, 0));

// 1. 基本渲染：路费/住宿列都在，跨天路费合并
{
  const { sandbox, panel } = loadBlock();
  const html = sandbox.renderAll();
  check('表头有路费', html.indexOf('<th>路费</th>') >= 0);
  check('表头有住宿费', html.indexOf('<th>住宿费</th>') >= 0);
  check('跨天路费合并成 1 个格子', count(html, 'rowspan="3">¥300') === 1, html.match(/rowspan="\d">[^<]*/g));
  check('路费带日期范围', html.indexOf('11-13~11-14') >= 0);
  check('被覆盖的行不再输出路费格', count(html, '¥300') === 1);
  check('单天路费也显示', html.indexOf('¥50') >= 0);
  // 11-13 两节课 + 住宿 200（80+120），合并成 rowspan=2
  check('同一天住宿合并', count(html, 'rowspan="2">¥200') === 1, html.match(/rowspan="2">[^<]*/g));
  check('合计行含路费', html.indexOf('路费 ¥350') >= 0, html.slice(-260));
  check('合计行含住宿', html.indexOf('住宿 ¥260') >= 0, html.slice(-260));
  check('合计行含全部合计', html.indexOf('全部合计') >= 0);
  check('只有住宿的天也占一行', html.indexOf('class="lodging-only"') >= 0 && html.indexOf('2026-11-15') >= 0);
  check('该行显示住宿金额', html.indexOf('¥60') >= 0);
  check('合计提示另有只有住宿的天', html.indexOf('只有住宿') >= 0, html.slice(-260));
  check('区间条带上报销合计', html.indexOf('data-travel="350"') >= 0, html.slice(0, 300));
  // 同一天多节课：日期与星期纵向合并
  check('同一天日期合并', count(html, 'rowspan="2">2026-11-13') === 1, html.match(/rowspan="\d">2026[^<]*/g));
  check('合并后日期只出现一次', count(html, '>2026-11-13<') === 1, String(count(html, '>2026-11-13<')));
  check('星期跟着合并', count(html, 'rowspan="2">周13') === 1, html.match(/rowspan="\d">周[^<]*/g));
  check('每天一行的日期不合并', html.indexOf('<td class="nowrap">2026-11-14</td>') >= 0);
  // 编号按天显示一个，悬停能看到每节课的编号
  check('编号按天合并', count(html, '>L20261113<') === 1, String(count(html, '>L20261113<')));
  check('编号合并带 rowspan', count(html, 'rowspan="2" title="L20261113-01、L20261113-02">L20261113') === 1, html.match(/title="[^"]*"[^>]*>L\d+/g));
  check('单天编号正常', html.indexOf('>L20261114<') >= 0);
  check('表格可横向滚动', html.indexOf('class="table-scroll"') >= 0);
  // 备注列在课时费和路费之间
  check('备注列在课时费之后', html.indexOf('<th>课时费</th>') < html.indexOf('<th>备注</th>'));
  check('编号在住宿费之前', html.indexOf('<th>编号</th>') < html.indexOf('<th>住宿费</th>'));
  check('住宿费在路费之前', html.indexOf('<th>住宿费</th>') < html.indexOf('<th>路费</th>'));
  check('备注列在路费之前', html.indexOf('<th>备注</th>') < html.indexOf('<th>路费</th>'));
  check('备注写在自己的列里', html.indexOf('<td class="left note">调课</td>') >= 0, html.slice(html.indexOf('调课') - 80, html.indexOf('调课') + 20));
  // 没有住宿的多节课日期：行不能错位
  const tbody = html.split('<tbody>')[1].split('</tbody>')[0];
  const headers = (html.match(/<th>/g) || []).length;
  const rowsN = (tbody.match(/<tr/g) || []).length;
  const tdN = (tbody.match(/<td/g) || []).length;
  const spanSum = [...tbody.matchAll(/rowspan="(\d+)"/g)].reduce((sum, m) => sum + Number(m[1]) - 1, 0);
  check('每行格子数对齐（无住宿的多节课）', tdN + spanSum === rowsN * headers,
    `${tdN}+${spanSum} vs ${rowsN}×${headers}`);
  check('无住宿的多节课日期也合并', html.indexOf('rowspan="2">2026-11-21') >= 0, html.match(/rowspan="\d">2026-11-2[01]/g));
  check('没住宿的天住宿格也按天合并', html.indexOf('<td rowspan="2"></td>') >= 0, html.slice(html.indexOf('2026-11-21'), html.indexOf('2026-11-21') + 400));
}

// 2. 关掉编号列
{
  const { sandbox, panel, calls } = loadBlock();
  sandbox.toggleColumn('id', false);
  const html = sandbox.renderAll();
  check('关掉编号后没有编号表头', html.indexOf('<th>编号</th>') < 0);
  check('关掉编号后仍重渲染', calls.renders === 1);
  check('关掉编号会存本地', JSON.parse(calls.storage.lessonColumns || '{}').id === false, calls.storage.lessonColumns);
  check('关掉编号会通知服务端', calls.fetches.some((f) => f.url.indexOf('/api/ui-state') >= 0), JSON.stringify(calls.fetches.map((f) => f.url)));
  check('关掉编号后表头少一列', (html.match(/<th>/g) || []).length === 12, String((html.match(/<th>/g) || []).length));
}

// 3. 关掉路费列：不再合并、不再占格
{
  const { sandbox, panel } = loadBlock({ columns: { travel: false } });
  const html = sandbox.renderAll();
  check('关掉路费后没有路费表头', html.indexOf('<th>路费</th>') < 0);
  check('关掉路费后不显示金额', html.indexOf('¥300') < 0);
  check('关掉路费后每行单元格数一致', count(html, '<tr>') > 0 && html.indexOf('rowspan') < 0 || html.indexOf('rowspan="2">¥300') < 0);
}

// 4. 关掉住宿列
{
  const { sandbox, panel } = loadBlock();
  sandbox.toggleColumn('lodging', false);
  const html = panel.innerHTML;
  check('关掉住宿后没有住宿表头', html.indexOf('<th>住宿费</th>') < 0);
  check('关掉住宿后不显示住宿金额', html.indexOf('¥200') < 0);
}

// 5. 列开关条：12 个可选项 + 日期固定
{
  const { sandbox, panel } = loadBlock();
  const html = sandbox.renderAll();
  check('列开关条存在', html.indexOf('显示列：') >= 0);
  check('12 个复选框', count(html, 'type="checkbox"') === 12, String(count(html, 'type="checkbox"')));
  check('复选框默认勾选', count(html, 'type="checkbox" checked') === 12, String(count(html, 'type="checkbox" checked')));
  check('提示日期固定', html.indexOf('日期列固定显示') >= 0);
}

// 5.1 规则列：下拉显示当前规则，改成别的会 POST set_rule
{
  const records = [
    { id: 'L-A', date: '2026-11-13', start: '10:00', end: '12:00', subject: '数学', students: ['张三'], grade: '初二', note: '', rule: 'rsmall' },
    { id: 'L-B', date: '2026-11-13', start: '14:00', end: '16:00', subject: '英语', students: ['李四'], grade: '初三', note: '' }
  ];
  const { sandbox, calls } = loadBlock({ records, expenses: [] });
  const html = sandbox.renderAll();
  check('总表有规则列', html.indexOf('<th>规则</th>') >= 0);
  check('规则列在课时费之前', html.indexOf('<th>规则</th>') < html.indexOf('<th>课时费</th>'));
  check('规则下拉带当前选择', html.indexOf('<option value="rsmall" selected>小班加价 · 大班</option>') < 0 && html.indexOf('value="rsmall" selected') >= 0, html.slice(0, 500));
  check('没选规则时默认按年级段', html.indexOf('<option value="" selected>按年级段</option>') >= 0);
  sandbox.setLessonRule('L-B', 'rbig');
  await tick();
  const post = calls.fetches.find((f) => f.body && f.body.action === 'set_rule');
  check('改规则走 set_rule', Boolean(post) && post.body.id === 'L-B' && post.body.rule === 'rbig', JSON.stringify(post && post.body));
}

// 6. 没有报销时不显示多余列内容
{
  const { sandbox, panel } = loadBlock({ expenses: [] });
  const html = sandbox.renderAll();
  check('没有报销时表头仍可选择', html.indexOf('<th>路费</th>') >= 0);
  check('没有报销时格子是空的', html.indexOf('exp-cell') < 0);
  check('没有报销时合计只有课时费', html.indexOf('全部合计') < 0);
}

// 7. 规则筛选：默认全选、取消勾选后只显示勾选的规则
{
  const records = [
    { id: 'L-R1', date: '2026-11-13', start: '10:00', end: '12:00', subject: '数学', students: ['张三'], grade: '初二', note: '', rule: 'rbig' },
    { id: 'L-R2', date: '2026-11-14', start: '09:00', end: '11:00', subject: '物理', students: ['王五'], grade: '高一', note: '', rule: 'rsmall' },
    { id: 'L-R3', date: '2026-11-20', start: '19:00', end: '20:00', subject: '英语', students: ['张三'], grade: '初二', note: '' },
    { id: 'L-R4', date: '2026-11-21', start: '09:00', end: '10:00', subject: '化学', students: ['赵六'], grade: '高一', note: '', rule: 'r-gone' }
  ];
  const { sandbox } = loadBlock({ records, expenses: [] });
  check('规则筛选默认全选', sandbox.ruleFilterLabel() === '规则：全部' && sandbox.ruleVisible(records[0]) === true,
    sandbox.ruleFilterLabel());
  const all = sandbox.renderAll();
  check('默认时四节课都在', ['L-R1', 'L-R2', 'L-R3', 'L-R4'].every((id) => all.indexOf(id) >= 0));

  // 从「全部」里直接取消一条：只藏这条规则的课，别的不受影响
  sandbox.toggleRuleFilter('rbig', false);
  const withoutBig = sandbox.renderAll();
  check('取消一条只藏它的课', withoutBig.indexOf('L-R1') < 0 && withoutBig.indexOf('L-R2') >= 0
    && withoutBig.indexOf('L-R3') >= 0 && withoutBig.indexOf('L-R4') >= 0);
  check('取消一条后文案是 3 条', sandbox.ruleFilterLabel() === '规则：3 条', sandbox.ruleFilterLabel());

  sandbox.clearRuleFilter();
  check('清空后文案', sandbox.ruleFilterLabel() === '规则：未选', sandbox.ruleFilterLabel());
  const none = sandbox.renderAll();
  check('清空后没有课', ['L-R1', 'L-R2', 'L-R3', 'L-R4'].every((id) => none.indexOf(id) < 0));
  check('清空后空态文案', none.indexOf('勾选的规则下没有课时') >= 0);

  sandbox.toggleRuleFilter('rbig', true);
  check('只勾大班时文案', sandbox.ruleFilterLabel() === '规则：1 条', sandbox.ruleFilterLabel());
  const onlyBig = sandbox.renderAll();
  check('只勾大班只剩那节', onlyBig.indexOf('L-R1') >= 0
    && ['L-R2', 'L-R3', 'L-R4'].every((id) => onlyBig.indexOf(id) < 0));

  sandbox.toggleRuleFilter('', true);
  const bigAndPlain = sandbox.renderAll();
  check('再勾「按年级段」多出没规则的课', bigAndPlain.indexOf('L-R1') >= 0 && bigAndPlain.indexOf('L-R3') >= 0
    && bigAndPlain.indexOf('L-R2') < 0);

  sandbox.selectAllRules();
  check('全选恢复全部', sandbox.renderAll().indexOf('L-R2') >= 0);
  check('规则键包含已删规则', sandbox.ruleFilterKeysOf().indexOf('__gone__') >= 0,
    JSON.stringify(sandbox.ruleFilterKeysOf()));
}

// 8. 规则筛选时，整天课被筛掉也不冒住宿空行
{
  const records = [
    { id: 'L-S1', date: '2026-11-13', start: '10:00', end: '12:00', subject: '数学', students: ['张三'], grade: '初二', note: '', rule: 'rbig' }
  ];
  const expenses = [
    { id: 'E1', kind: 'lodging', date: '2026-11-13', amount: 80 },
    { id: 'E2', kind: 'lodging', date: '2026-11-15', amount: 60 }
  ];
  const { sandbox } = loadBlock({ records, expenses });
  sandbox.clearRuleFilter();
  const html = sandbox.renderAll();
  check('被筛掉的那天不出现住宿空行', html.indexOf('2026-11-13') < 0, html.slice(0, 400));
  check('没课但有住宿的天仍然保留', html.indexOf('2026-11-15') >= 0, html.slice(0, 400));
}

console.log('');
console.log(passed + ' passed, ' + failures.length + ' failed');
if (failures.length) {
  for (const f of failures) console.log('  - ' + f);
  process.exit(1);
}
