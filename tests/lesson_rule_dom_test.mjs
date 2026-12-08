// 课时费规则（命名规则库）的回归测试：算价、规则下拉、当天规则条、大班课列名。
// 用法：node lesson-tracker/tests/lesson_rule_dom_test.mjs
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
  { id: 'rbig', name: '大班笔试', fixed: true, class_type: 'big', amount: 0, start_from: 2, extra_per_student: 0 },
  { id: 'rsmall', name: '小班加价', fixed: false, class_type: 'small', amount: 0, start_from: 2, extra_per_student: 50 },
  { id: 'rbigopen', name: '大班不固定', fixed: false, class_type: 'big', amount: 0, start_from: 1, extra_per_student: 30 },
  { id: 'ramount', name: '大班 150/时', fixed: false, class_type: 'big', amount: 150, start_from: 2, extra_per_student: 0 },
  { id: 'rgrade', name: '按段小班', fixed: false, class_type: 'small', amount: 0,
    rates: [{ grade: '初中', hourly: 150 }, { grade: '高中', hourly: 180 }], start_from: 2, extra_per_student: 50 }
];
const TIERS = [
  { id: 'primary', name: '小学', grades: ['六年级'], hourly: 80, group: { start_from: 2, extra_per_student: 0 } },
  { id: 'junior', name: '初中', grades: ['初二', '初三'], hourly: 100, group: { start_from: 2, extra_per_student: 0 } },
  { id: 'senior', name: '高中', grades: ['高一'], hourly: 200, group: { start_from: 2, extra_per_student: 0 } },
];

function load(options = {}) {
  const html = readFileSync(gallery, 'utf8');
  const begin = html.indexOf('/* LESSON-RULE-BEGIN */');
  const end = html.indexOf('/* LESSON-RULE-END */');
  if (begin < 0 || end < 0) throw new Error('总览页里找不到 LESSON-RULE 标记');
  const block = html.slice(begin, end);
  const calls = { fetches: [], toasts: [], renders: 0 };
  const elements = { 'day-rule-select': { value: options.dayRuleValue || '' } };
  const sandbox = {
    document: { getElementById: (id) => elements[id] || null },
    PRICING: { tiers: TIERS, rules: options.rules || RULES },
    DATA: { records: options.records || [], token: '' },
    currentDate: options.currentDate || '2026-11-13',
    money(v) { return v === null || v === undefined ? '待定价' : '¥' + Number(v).toFixed(2).replace(/\.00$/, ''); },
    esc(v) { return String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); },
    duration(r) {
      const p = (t) => { const s = String(t).split(':'); return Number(s[0]) * 60 + Number(s[1]); };
      return p(r.end) - p(r.start);
    },
    tierForGrade(grade) {
      for (const tier of TIERS) {
        if ((tier.grades || []).indexOf(grade) !== -1) return tier;
      }
      return null;
    },
    showToast(text) { calls.toasts.push(text); },
    render() { calls.renders += 1; },
    apiBase: () => '',
    fetch(url, opts) {
      calls.fetches.push({ url: String(url), body: opts && opts.body ? JSON.parse(opts.body) : null });
      return Promise.resolve({ json: () => Promise.resolve({ ok: true, message: 'ok', prices: {} }) });
    },
    console,
  };
  createContext(sandbox);
  runInContext(block, sandbox, { filename: 'lesson-rule.js' });
  return { sandbox, calls, elements };
}

const record = (over = {}) => Object.assign(
  { id: 'L20261113-01', date: '2026-11-13', start: '14:00', end: '16:00', subject: '数学', students: ['张三', '李四', '王五'], grade: '初二', note: '' },
  over,
);

// 1. 不选规则 = 老算法（年级段的起始人数/加价，这里都是 0）
{
  const { sandbox } = load();
  const r = sandbox.priceOf(record());
  check('没选规则按年级段算', r.total === 200 && r.extra === 0, JSON.stringify(r));
  check('没选规则不带规则信息', r.rule === null && r.ruleMissing === false, JSON.stringify(r));
}

// 2. 小班规则：第 2 人起每人 +50，3 人 → 加 2 份
{
  const { sandbox } = load();
  const r = sandbox.priceOf(record({ rule: 'rsmall' }));
  check('小班规则按人头加价', r.base === 200 && r.extra === 100 && r.total === 300, JSON.stringify(r));
  check('小班规则人数照实算', r.headcount === 3, String(r.headcount));
}

// 3. 固定规则：不加人头；仍按 单价×时长
{
  const { sandbox } = load();
  const r = sandbox.priceOf(record({ rule: 'rbig' }));
  check('固定规则不加人头费', r.total === 200 && r.extra === 0, JSON.stringify(r));
  check('固定规则带规则信息', r.rule && r.rule.name === '大班笔试' && r.rule.fixed === true, JSON.stringify(r.rule));
}

// 4. 大班课：整班算 1 组，就算规则不固定、起始人数是 1 也不加人头
{
  const { sandbox } = load();
  const r = sandbox.priceOf(record({ rule: 'rbigopen' }));
  check('大班课按 1 组算', r.headcount === 1 && r.extra === 0 && r.total === 200, JSON.stringify(r));
  const one = sandbox.priceOf(record({ rule: 'rbigopen', students: ['笔试'] }));
  check('大班课填内容也是 1 组', one.headcount === 1 && one.total === 200, JSON.stringify(one));
  const many = sandbox.priceOf(record({ rule: 'rbigopen', students: ['张三', '李四', '王五'] }));
  check('大班课多人也不加钱', many.extra === 0 && many.total === 200, JSON.stringify(many));
}

// 4.1 规则写了「每节课金额」：不看时长、不看人数，也不要求填年级
{
  const { sandbox } = load();
  const fixedByAmount = sandbox.priceOf(record({ rule: 'ramount' }));
  check('规则金额是每小时单价', fixedByAmount.total === 300 && fixedByAmount.extra === 0, JSON.stringify(fixedByAmount));
  const short = sandbox.priceOf(record({ rule: 'ramount', start: '14:00', end: '15:00' }));
  check('规则金额按时长折算', short.total === 150, JSON.stringify(short));
  const noGrade = sandbox.priceOf(record({ rule: 'ramount', grade: '' }));
  check('填了金额没年级也能算', noGrade.total === 300 && !noGrade.reason, JSON.stringify(noGrade));
  const manyPeople = sandbox.priceOf(record({ rule: 'ramount', students: ['甲', '乙', '丙'] }));
  check('大班按金额也不按人头', manyPeople.total === 300 && manyPeople.extra === 0, JSON.stringify(manyPeople));
}

// 4.2 小班课按小学/初中/高中设每小时课时费：有这个段就用，没有回落到年级段单价
{
  const { sandbox } = load();
  const g2 = sandbox.priceOf(record({ rule: 'rgrade' }));
  check('按段取单价（初二 → 初中 150）', g2.base === 300 && g2.total === 400, JSON.stringify(g2));
  check('按段单价来源标成规则单价', g2.tier === '规则单价', String(g2.tier));
  const g3 = sandbox.priceOf(record({ rule: 'rgrade', grade: '高一' }));
  check('按段取单价（高一 → 高中 180）', g3.base === 360 && g3.total === 460, JSON.stringify(g3));
  const fallback = sandbox.priceOf(record({ rule: 'rgrade', grade: '六年级' }));
  check('没设的段回落到年级段', fallback.base === 160 && fallback.tier === '小学' && fallback.total === 260,
    JSON.stringify(fallback));
  const summary = sandbox.ruleShortText(sandbox.ruleById('rgrade'));
  check('规则摘要写按段', summary.indexOf('按段') >= 0 && summary.indexOf('150') >= 0, summary);
  const hint = sandbox.ruleHintText(sandbox.ruleById('rgrade'));
  check('规则提示列出每个段', hint.indexOf('初中') >= 0 && hint.indexOf('高中') >= 0 && hint.indexOf('180') >= 0, hint);
  const bigAmountShort = sandbox.ruleShortText(sandbox.ruleById('ramount'));
  check('大班金额规则摘要不变', bigAmountShort.indexOf('¥150/时') >= 0, bigAmountShort);
}

// 5. 规则被删除：回退年级段，并标记 ruleMissing
{
  const { sandbox } = load();
  const r = sandbox.priceOf(record({ rule: 'deleted-rule' }));
  check('规则删了回退年级段', r.total === 200 && r.rule === null && r.ruleMissing === true, JSON.stringify(r));
}

// 6. 缺年级/未归类/未设单价 仍然「待定价」
{
  const { sandbox } = load();
  check('缺年级待定价', sandbox.priceOf(record({ grade: '' })).total === null);
  check('未归类待定价', sandbox.priceOf(record({ grade: '高三' })).total === null);
}

// 7. 规则下拉：选中态、规则已删除提示、改选触发 set_rule
{
  const { sandbox, calls } = load({ records: [record({ rule: 'rsmall' })] });
  const html = sandbox.ruleSelectHtml({ id: 'L1', rule: 'rsmall' });
  check('规则下拉带 data-id', html.indexOf('data-id="L1"') >= 0, html);
  check('规则下拉选中当前规则', html.indexOf('value="rsmall" selected') >= 0, html);
  const missing = sandbox.ruleSelectHtml({ id: 'L2', rule: 'gone' });
  check('删除的规则有提示', missing.indexOf('规则已删除') >= 0 && missing.indexOf('missing') >= 0, missing);
  sandbox.setLessonRule('L20261113-01', 'rbig');
  await tick();
  const post = calls.fetches.find((f) => f.body && f.body.action === 'set_rule');
  check('单节改规则 POST set_rule', Boolean(post) && post.body.id === 'L20261113-01' && post.body.rule === 'rbig', JSON.stringify(post && post.body));
}

// 8. 当天规则条：全同 / 各自不同 / 应用
{
  const allSame = [record({ id: 'A', rule: 'rsmall' }), record({ id: 'B', rule: 'rsmall' })];
  check('当天规则全同取该值', load({ records: allSame }).sandbox.dayRuleValue(allSame) === 'rsmall');
  const mixed = [record({ id: 'A', rule: 'rsmall' }), record({ id: 'B', rule: '' })];
  check('当天规则不同标记 mixed', load({ records: mixed }).sandbox.dayRuleValue(mixed) === '__mixed__');
  check('没有记录时返回空', load({ records: [] }).sandbox.dayRuleValue([]) === '');

  const bar = load({ records: mixed }).sandbox.dayRuleBarHtml(mixed);
  check('当天规则条有下拉和按钮', bar.indexOf('id="day-rule-select"') >= 0 && bar.indexOf('应用到当天') >= 0, bar);
  check('mixed 时显示各自不同', bar.indexOf('各自不同') >= 0, bar);

  const { sandbox, calls } = load({ records: allSame, dayRuleValue: 'rbig' });
  sandbox.applyDayRule();
  await tick();
  const post = calls.fetches.find((f) => f.body && f.body.action === 'set_day_rule');
  check('应用到当天 POST set_day_rule', Boolean(post) && post.body.date === '2026-11-13' && post.body.rule === 'rbig', JSON.stringify(post && post.body));
  check('应用后内存里的课都换成新规则', allSame.every((r) => r.rule === 'rbig'), JSON.stringify(allSame));
}

// 9. 大班课列名：全部大班才显示「授课内容」
{
  const { sandbox } = load();
  check('全大班返回 true', sandbox.recordsAllBigClass([record({ rule: 'rbig' }), record({ rule: 'rbigopen' })]) === true);
  check('混着小班返回 false', sandbox.recordsAllBigClass([record({ rule: 'rbig' }), record({ rule: 'rsmall' })]) === false);
  check('没规则返回 false', sandbox.recordsAllBigClass([record()]) === false);
  check('空列表返回 false', sandbox.recordsAllBigClass([]) === false);
}

console.log('');
console.log(passed + ' passed, ' + failures.length + ' failed');
if (failures.length) {
  for (const f of failures) console.log('  - ' + f);
  process.exit(1);
}
