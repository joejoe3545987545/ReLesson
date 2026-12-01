// 日历（区间选择）交互回归测试：用一个最小假 DOM 跑总览页里的 RANGE-CAL 代码块。
// 重点复现过一个真机 bug：点日期后网格被重建，点击继续冒泡到 document，
// 已脱离文档的 target 被误判成「点在日历外面」，导致日历一关就没法选结束日期。
// 用法：node lesson-tracker/tests/calendar_dom_test.mjs
import { readFileSync } from 'node:fs';
import { createContext, runInContext } from 'node:vm';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const here = dirname(fileURLToPath(import.meta.url));
const gallery = process.env.RE_LESSON_GALLERY || join(here, '..', '..', '课时表总览.html');

class El {
  constructor(tag, attrs = {}, text = '') {
    this.tag = tag;
    this.id = attrs.id || '';
    this.className = attrs.class || '';
    this.attrs = attrs;
    this.dataset = {};
    for (const key of Object.keys(attrs)) {
      if (key.startsWith('data-')) this.dataset[key.slice(5)] = attrs[key];
    }
    this.children = [];
    this.parentEl = null;
    this.textContent = text;
    this.style = { display: '' };
    this.listeners = [];
  }
  get parentElement() { return this.parentEl; }
  get isConnected() {
    let node = this;
    while (node) {
      if (node === DOC.body) return true;
      node = node.parentEl;
    }
    return false;
  }
  contains(node) {
    let cur = node;
    while (cur) {
      if (cur === this) return true;
      cur = cur.parentEl;
    }
    return false;
  }
  closest(sel) {
    let node = this;
    while (node && node.tag) {
      if (sel.startsWith('#') && node.id === sel.slice(1)) return node;
      if (sel.startsWith('.') && node.className.split(/\s+/).includes(sel.slice(1))) return node;
      node = node.parentEl;
    }
    return null;
  }
  appendChild(child) { child.parentEl = this; this.children.push(child); return child; }
  addEventListener(type, fn) { this.listeners.push(fn); }
  get innerHTML() { return ''; }
  set innerHTML(html) {
    for (const child of this.children) child.parentEl = null;
    const made = [];
    const token = /<(\w+)([^>]*)>([\s\S]*?)<\/\1>/g;
    let m;
    while ((m = token.exec(String(html)))) {
      const attrs = {};
      const attrRe = /([\w-]+)="([^"]*)"/g;
      let a;
      while ((a = attrRe.exec(m[2]))) attrs[a[1]] = a[2];
      const el = new El(m[1], attrs, m[3]);
      el.parentEl = this;
      made.push(el);
    }
    this.children = made;
  }
}

const DOC = {
  body: new El('body'),
  listeners: [],
  addEventListener(type, fn) { if (type === 'click') this.listeners.push(fn); },
  fireClick(target) {
    const event = { target, defaultPrevented: false, preventDefault() { this.defaultPrevented = true; } };
    for (const fn of this.listeners) fn(event);
    return event;
  },
  getElementById(id) { return findById(this.body, id); }
};
function findById(root, id) {
  if (root.id === id) return root;
  for (const child of root.children) {
    const hit = findById(child, id);
    if (hit) return hit;
  }
  return null;
}

function buildDom() {
  const body = new El('body');
  DOC.body = body;
  const widget = body.appendChild(new El('div', { class: 'range-widget' }));
  widget.appendChild(new El('button', { class: 'btn range-trigger', id: 'range-trigger' }, '全部时间'));
  const pop = widget.appendChild(new El('div', { class: 'range-pop', id: 'range-pop' }));
  pop.style.display = 'none';
  const head = pop.appendChild(new El('div', { class: 'cal-head' }));
  head.appendChild(new El('button', { class: 'cal-nav', 'data-nav': '-1' }, '‹'));
  head.appendChild(new El('span', { id: 'cal-title' }));
  head.appendChild(new El('button', { class: 'cal-nav', 'data-nav': '1' }, '›'));
  pop.appendChild(new El('div', { class: 'cal-grid', id: 'cal-grid' }));
  const foot = pop.appendChild(new El('div', { class: 'cal-foot' }));
  foot.appendChild(new El('span', { class: 'hint', id: 'cal-hint' }));
  const actions = foot.appendChild(new El('div', { class: 'cal-actions' }));
  actions.appendChild(new El('button', { class: 'btn', id: 'cal-clear' }, '清除'));
  actions.appendChild(new El('button', { class: 'btn', id: 'cal-cancel' }, '取消'));
  actions.appendChild(new El('button', { class: 'btn primary', id: 'cal-apply' }, '确定'));
  return pop;
}

function loadCalendar() {
  const html = readFileSync(gallery, 'utf8');
  const begin = html.indexOf('/* RANGE-CAL-BEGIN */');
  const end = html.indexOf('/* RANGE-CAL-END */');
  if (begin < 0 || end < 0) throw new Error('总览页里找不到 RANGE-CAL 标记，检查 lesson.py 模板');
  const block = html.slice(begin, end + '/* RANGE-CAL-END */'.length);
  DOC.listeners = []; // 每个用例模拟一次全新页面加载
  const pop = buildDom();
  const calls = { renderPanel: 0, syncMasterLink: 0 };
  const sandbox = {
    document: DOC,
    DATA: {
      records: [
        { date: '2026-11-06' }, { date: '2026-11-07' }, { date: '2026-11-13' },
        { date: '2026-11-28' }, { date: '2026-11-29' }
      ]
    },
    allFrom: '',
    allTo: '',
    currentDate: '2026-11-29',
    draftFrom: '',
    draftTo: '',
    renderPanel() { calls.renderPanel += 1; },
    syncMasterLink() { calls.syncMasterLink += 1; },
    console
  };
  createContext(sandbox);
  const api = runInContext(
    block + '\n;({ openCal, closeCal, toggleCal, isCalOpen, renderCal, selectCalDay, shiftCalMonth, applyCal, clearCal, initRangeWidget, onRangeClick, get state() { return { calMonth, calOpen, draftFrom, draftTo, allFrom, allTo }; } })',
    sandbox,
    { filename: 'range-cal.js' }
  );
  return { api, pop, sandbox, calls, doc: DOC };
}

let passed = 0;
const failures = [];
function check(name, ok, detail) {
  if (ok) { passed += 1; console.log('  ok   ' + name); }
  else { failures.push(name + (detail ? ' → ' + detail : '')); console.log('  FAIL ' + name + (detail ? ' → ' + detail : '')); }
}

const dayButtons = (pop) => pop.children.find((c) => c.id === 'cal-grid').children.filter((c) => c.className.includes('cal-day'));
const hintOf = (pop) => pop.children.find((c) => c.className === 'cal-foot').children[0].textContent;
const shown = (pop) => pop.style.display !== 'none';

// --- 1. 打开 / 关闭 ---
{
  const { api, pop } = loadCalendar();
  const trigger = DOC.getElementById('range-trigger');
  DOC.fireClick(trigger);
  check('点日期按钮后日历打开', shown(pop) && api.state.calOpen);
  check('标题是当前月份 2026 年 11 月', DOC.getElementById('cal-title').textContent === '2026 年 11 月',
    DOC.getElementById('cal-title').textContent);
  check('11 月有 30 个日期格', dayButtons(pop).length === 30, String(dayButtons(pop).length));
  check('有课的日期带小圆点', dayButtons(pop).filter((b) => b.className.includes('has-data')).length === 5);
}

// --- 2. 关键回归：点开始日期后日历必须还开着 ---
{
  const { api, pop } = loadCalendar();
  DOC.fireClick(DOC.getElementById('range-trigger'));
  const first = dayButtons(pop).find((b) => b.dataset.iso === '2026-11-06');
  DOC.fireClick(first);
  check('点开始日期后日历仍然打开（回归 bug）', shown(pop) && api.state.calOpen, 'display=' + pop.style.display);
  check('开始日期已记为草稿', api.state.draftFrom === '2026-11-06', api.state.draftFrom);
  check('提示文字变成「再点结束日期」', hintOf(pop).indexOf('再点结束日期') >= 0, hintOf(pop));
}

// --- 3. 再点结束日期 ---
{
  const { api, pop } = loadCalendar();
  DOC.fireClick(DOC.getElementById('range-trigger'));
  DOC.fireClick(dayButtons(pop).find((b) => b.dataset.iso === '2026-11-06'));
  DOC.fireClick(dayButtons(pop).find((b) => b.dataset.iso === '2026-11-13'));
  check('点结束日期后日历仍打开', shown(pop));
  check('草稿区间正确', api.state.draftFrom === '2026-11-06' && api.state.draftTo === '2026-11-13',
    api.state.draftFrom + '~' + api.state.draftTo);
  check('提示显示完整区间', hintOf(pop) === '2026-11-06 ~ 2026-11-13', hintOf(pop));
  check('区间内日期高亮', dayButtons(pop).filter((b) => b.className.includes('in-range')).length === 6);
  check('两端有 edge 样式', dayButtons(pop).filter((b) => b.className.includes('edge')).length === 2);
}

// --- 4. 倒着选会自动对调 ---
{
  const { api, pop } = loadCalendar();
  DOC.fireClick(DOC.getElementById('range-trigger'));
  DOC.fireClick(dayButtons(pop).find((b) => b.dataset.iso === '2026-11-28'));
  DOC.fireClick(dayButtons(pop).find((b) => b.dataset.iso === '2026-11-06'));
  check('先选晚的再选早的会自动对调', api.state.draftFrom === '2026-11-06' && api.state.draftTo === '2026-11-28',
    api.state.draftFrom + '~' + api.state.draftTo);
  check('对调后日历仍打开', shown(pop));
}

// --- 5. 第三次点击开始新区间 ---
{
  const { api, pop } = loadCalendar();
  DOC.fireClick(DOC.getElementById('range-trigger'));
  DOC.fireClick(dayButtons(pop).find((b) => b.dataset.iso === '2026-11-06'));
  DOC.fireClick(dayButtons(pop).find((b) => b.dataset.iso === '2026-11-13'));
  DOC.fireClick(dayButtons(pop).find((b) => b.dataset.iso === '2026-11-28'));
  check('已选完一处后再点 = 重新开始选', api.state.draftFrom === '2026-11-28' && api.state.draftTo === '',
    api.state.draftFrom + '~' + api.state.draftTo);
  check('重新开始后日历仍打开', shown(pop));
}

// --- 6. 翻月保留草稿 ---
{
  const { api, pop } = loadCalendar();
  DOC.fireClick(DOC.getElementById('range-trigger'));
  DOC.fireClick(dayButtons(pop).find((b) => b.dataset.iso === '2026-11-06'));
  const next = pop.children.find((c) => c.className === 'cal-head').children[2];
  DOC.fireClick(next);
  check('翻到下个月', api.state.calMonth.y === 2026 && api.state.calMonth.m === 11, JSON.stringify(api.state.calMonth));
  check('翻月后标题更新', DOC.getElementById('cal-title').textContent === '2026 年 12 月',
    DOC.getElementById('cal-title').textContent);
  check('翻月不影响已选开始日期', api.state.draftFrom === '2026-11-06', api.state.draftFrom);
  check('翻月后日历仍打开', shown(pop));
  const prev = pop.children.find((c) => c.className === 'cal-head').children[0];
  DOC.fireClick(prev);
  DOC.fireClick(prev);
  check('往回翻可以跨年', api.state.calMonth.y === 2026 && api.state.calMonth.m === 9, JSON.stringify(api.state.calMonth));
}

// --- 7. 确定应用 ---
{
  const { api, pop, calls, sandbox } = loadCalendar();
  DOC.fireClick(DOC.getElementById('range-trigger'));
  DOC.fireClick(dayButtons(pop).find((b) => b.dataset.iso === '2026-11-06'));
  DOC.fireClick(dayButtons(pop).find((b) => b.dataset.iso === '2026-11-13'));
  DOC.fireClick(DOC.getElementById('cal-apply'));
  check('确定后日历关闭', !shown(pop) && !api.state.calOpen);
  check('区间写入 allFrom/allTo', api.state.allFrom === '2026-11-06' && api.state.allTo === '2026-11-13',
    api.state.allFrom + '~' + api.state.allTo);
  check('确定后重渲染面板并同步总表链接', calls.renderPanel === 1 && calls.syncMasterLink === 1,
    JSON.stringify(calls));
  check('沙箱全局的 allFrom 同步', sandbox.allFrom === '2026-11-06', sandbox.allFrom);
}

// --- 8. 取消不改已应用区间 ---
{
  const { api, pop, sandbox } = loadCalendar();
  sandbox.allFrom = '2026-11-07';
  sandbox.allTo = '2026-11-20';
  DOC.fireClick(DOC.getElementById('range-trigger'));
  check('打开时草稿来自已应用区间', api.state.draftFrom === '2026-11-07' && api.state.draftTo === '2026-11-20',
    api.state.draftFrom + '~' + api.state.draftTo);
  DOC.fireClick(dayButtons(pop).find((b) => b.dataset.iso === '2026-11-06'));
  DOC.fireClick(DOC.getElementById('cal-cancel'));
  check('取消后关闭', !shown(pop));
  check('取消不改已应用区间', sandbox.allFrom === '2026-11-07' && sandbox.allTo === '2026-11-20',
    sandbox.allFrom + '~' + sandbox.allTo);
}

// --- 9. 清除 ---
{
  const { api, pop, sandbox } = loadCalendar();
  sandbox.allFrom = '2026-11-07';
  sandbox.allTo = '2026-11-20';
  DOC.fireClick(DOC.getElementById('range-trigger'));
  DOC.fireClick(DOC.getElementById('cal-clear'));
  check('清除清空草稿并保持打开', api.state.draftFrom === '' && api.state.draftTo === '' && shown(pop));
  DOC.fireClick(DOC.getElementById('cal-apply'));
  check('清除后确定恢复为全部时间', api.state.allFrom === '' && api.state.allTo === '');
}

// --- 10. 点日历外面关闭 ---
{
  const { api, pop } = loadCalendar();
  const outside = DOC.body.appendChild(new El('div', { class: 'panel' }));
  DOC.fireClick(DOC.getElementById('range-trigger'));
  DOC.fireClick(outside);
  check('点面板空白处关闭日历', !shown(pop) && !api.state.calOpen);
}

// --- 11. 再点按钮可收起 ---
{
  const { api, pop } = loadCalendar();
  const trigger = DOC.getElementById('range-trigger');
  DOC.fireClick(trigger);
  DOC.fireClick(trigger);
  check('再点一次日期按钮收起', !shown(pop) && !api.state.calOpen);
}

// --- 12. 面板重渲染后日历继续显示、草稿不丢 ---
{
  const { api } = loadCalendar();
  DOC.fireClick(DOC.getElementById('range-trigger'));
  DOC.fireClick(dayButtons(DOC.getElementById('range-pop')).find((b) => b.dataset.iso === '2026-11-06'));
  // 模拟 renderPanel 重建面板：整块 DOM 换新，然后 initRangeWidget 把开着的日历重新显示出来
  const fresh = buildDom();
  check('重建后日历默认是关的', !shown(fresh));
  api.initRangeWidget();
  check('重建后日历自动恢复显示', shown(fresh));
  check('重建后草稿还在', api.state.draftFrom === '2026-11-06', api.state.draftFrom);
  DOC.fireClick(dayButtons(fresh).find((b) => b.dataset.iso === '2026-11-13'));
  check('重建后还能继续选结束日期', api.state.draftTo === '2026-11-13' && shown(fresh), api.state.draftTo);
}

console.log('');
console.log(passed + ' passed, ' + failures.length + ' failed');
if (failures.length) {
  for (const f of failures) console.log('  - ' + f);
  process.exit(1);
}
