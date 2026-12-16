// 课时「说一句话」输入框的前端回归测试：假 DOM 跑总览页里的 LESSON-SAY 代码块。
// 注意：确认框是页面内的（不用浏览器 confirm/alert——内嵌预览的 iframe 会拦截模态框）。
// 用法：node lesson-tracker/tests/lesson_say_dom_test.mjs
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

function makeConfirmBox() {
  return { innerHTML: '', textContent: '', style: { display: 'none' } };
}

function loadBlock() {
  const html = readFileSync(gallery, 'utf8');
  const begin = html.indexOf('/* SAY-CONFIRM-BEGIN */');
  const end = html.indexOf('/* LESSON-SAY-END */');
  if (begin < 0 || end < 0) throw new Error('总览页里找不到 SAY-CONFIRM / LESSON-SAY 标记');
  const block = html.slice(begin, end);
  const calls = {
    posts: [], toasts: [], reloads: 0,
    responseQueue: [], response: { ok: true, message: '记好了 1 节', warnings: [] },
  };
  const input = { value: '' };
  const confirmBox = makeConfirmBox();
  const sandbox = {
    document: {
      getElementById: (id) => (id === 'lesson-say' ? input : id === 'say-confirm' ? confirmBox : null),
    },
    location: { reload() { calls.reloads += 1; } },
    DATA: { records: [], pricing: { tiers: [] }, defaults: { tiers: [] }, expenseLinks: {} },
    byDate: new Map(),
    currentDate: null,
    render() { calls.renders = (calls.renders || 0) + 1; },
    showToast(text) { calls.toasts.push(String(text)); },
    money(v) { return '¥' + Number(v).toFixed(2).replace(/\.00$/, ''); },
    esc(v) { return String(v ?? ''); },
    apiBase() { return ''; },
    fetch(url, opts) {
      calls.posts.push({ url, body: JSON.parse(opts.body) });
      const response = calls.responseQueue.length ? calls.responseQueue.shift() : calls.response;
      return Promise.resolve({ json: () => Promise.resolve(response) });
    },
    console,
  };
  createContext(sandbox);
  runInContext(block, sandbox, { filename: 'lesson-say.js' });
  return { sandbox, input, calls, confirmBox };
}

const tick = () => new Promise((r) => setTimeout(r, 0));
const preview = (matches, message) => ({
  ok: true, intent: 'delete', preview: true, message: message || ('会删除 ' + matches.length + ' 条，确认后执行'),
  count: matches.length, matches,
});

// 1. 空输入
{
  const { sandbox, input, calls } = loadBlock();
  input.value = '   ';
  sandbox.sayLesson();
  check('空输入不发请求', calls.posts.length === 0);
  check('空输入给提示', calls.toasts.some((t) => t.indexOf('先说一句') >= 0), String(calls.toasts));
}

// 2. 正常识别
{
  const { sandbox, input, calls } = loadBlock();
  input.value = '  11月3号下午2点到3点半教了张三初二数学  ';
  calls.response = {
    ok: true, message: '记好了 1 节', warnings: [],
    records: [{ id: 'L20261103-01', date: '2026-11-03', start: '14:00', end: '15:30', subject: '数学', students: ['张三'], grade: '初二', note: '' }],
  };
  sandbox.sayLesson();
  await tick();
  const post = calls.posts[0];
  check('请求打到 /api/lessons', post && post.url === '/api/lessons', post && post.url);
  check('带上 say 动作与原文', post && post.body.action === 'say' && post.body.text === '11月3号下午2点到3点半教了张三初二数学', JSON.stringify(post && post.body));
  check('成功后不重载页面', calls.reloads === 0, String(calls.reloads));
  check('成功后新记录进表', sandbox.DATA.records.length === 1 && sandbox.DATA.records[0].id === 'L20261103-01', JSON.stringify(sandbox.DATA.records));
  check('成功后重渲染面板', calls.renders === 1, String(calls.renders));
  check('成功后跳到记录那天', sandbox.currentDate === '2026-11-03', String(sandbox.currentDate));
  check('成功后提示记好了', calls.toasts.some((t) => t.indexOf('记好了') >= 0), String(calls.toasts));
}

// 3. 带警告
{
  const { sandbox, input, calls } = loadBlock();
  input.value = '晚上7点到8点半 教了王五 高一 物理';
  calls.response = { ok: true, message: '记好了 1 节', warnings: ['没说日期，按今天算'] };
  sandbox.sayLesson();
  await tick();
  check('警告一起弹出来', calls.toasts.some((t) => t.indexOf('按今天') >= 0), String(calls.toasts));
}

// 4. 识别失败
{
  const { sandbox, input, calls } = loadBlock();
  input.value = '11月3号教了张三初二数学';
  calls.response = { ok: false, error: '「11月3号教了张三初二数学」没看到上课时间——说「下午2点到3点半」这样' };
  sandbox.sayLesson();
  await tick();
  check('失败提示原因', calls.toasts.some((t) => t.indexOf('没看到上课时间') >= 0), String(calls.toasts));
  check('失败不刷新', calls.reloads === 0, String(calls.reloads));
}

// 5. 服务没开
{
  const { sandbox, input, calls } = loadBlock();
  input.value = '今天下午2点到3点半教了张三初二数学';
  sandbox.fetch = () => Promise.reject(new Error('ECONNREFUSED'));
  sandbox.sayLesson();
  await tick();
  check('服务没开时给提示', calls.toasts.some((t) => t.indexOf('本地服务未启动') >= 0), String(calls.toasts));
}

// 6. 「11月30号的删除」：页面内确认框 → 点「确认删除」才真的删
{
  const { sandbox, input, calls, confirmBox } = loadBlock();
  input.value = '11月30号的删除';
  const matches = [
    { id: 'L20261130-01', date: '2026-11-30', start: '08:00', end: '10:00', subject: '数学', students: ['张三'] },
    { id: 'L20261130-02', date: '2026-11-30', start: '14:00', end: '15:30', subject: '英语', students: ['李四'] },
  ];
  calls.responseQueue = [
    preview(matches),
    { ok: true, intent: 'delete', deleted: matches, count: 2, message: '删掉了 2 条' },
  ];
  sandbox.sayLesson();
  await tick();
  check('删除先出页面内确认框', confirmBox.style.display === 'block', String(confirmBox.style.display));
  check('确认框列出要删的课', confirmBox.innerHTML.indexOf('2026-11-30') >= 0 && confirmBox.innerHTML.indexOf('数学') >= 0, confirmBox.innerHTML);
  check('确认框有确认按钮', confirmBox.innerHTML.indexOf('确认删除 2 条') >= 0, confirmBox.innerHTML);
  check('还没真正删（没发第二次请求）', calls.posts.length === 1, String(calls.posts.length));
  sandbox.confirmSayDelete();
  await tick();
  check('点确认后带 confirm 再发一次', calls.posts.length === 2 && calls.posts[1].body.confirm === true, JSON.stringify(calls.posts));
  check('删完不重载页面', calls.reloads === 0, String(calls.reloads));
  check('删完重渲染面板', calls.renders === 1, String(calls.renders));
  check('删完提示删掉了几条', calls.toasts.some((t) => t.indexOf('删掉了 2 条') >= 0), String(calls.toasts));
}
{
  const { sandbox, input, calls, confirmBox } = loadBlock();
  input.value = '11月30号的删除';
  calls.response = preview([
    { id: 'L20261130-01', date: '2026-11-30', start: '08:00', end: '10:00', subject: '数学', students: ['张三'] },
  ]);
  sandbox.sayLesson();
  await tick();
  sandbox.cancelSayDelete();
  check('点取消后确认框收起', confirmBox.style.display === 'none', String(confirmBox.style.display));
  check('点取消不删', calls.posts.length === 1 && calls.reloads === 0, JSON.stringify(calls.posts));
}
{
  const { sandbox, input, calls, confirmBox } = loadBlock();
  input.value = '11月28号的删除';
  calls.response = { ok: true, intent: 'delete', preview: true, message: '这段时间没有匹配的课时', count: 0, matches: [] };
  sandbox.sayLesson();
  await tick();
  check('没东西可删给提示', calls.toasts.some((t) => t.indexOf('没有匹配') >= 0), String(calls.toasts));
  check('没东西可删不刷新', calls.reloads === 0);
  check('没东西可删不弹确认框', confirmBox.style.display === 'none', String(confirmBox.style.display));
}

// 7. 同一节课的学生被后端并进已有记录：前端必须按 id 更新，不能重复 push 一条
{
  const { sandbox, input, calls } = loadBlock();
  const existing = {
    id: 'L20261103-01', date: '2026-11-03', start: '14:00', end: '15:30',
    subject: '英语', students: ['张三'], grade: '初二', note: '',
  };
  sandbox.DATA.records.push(existing);
  sandbox.byDate.set('2026-11-03', [existing]);
  input.value = '11月3号下午2点到3点半 李四 初二 英语';
  calls.response = {
    ok: true, message: '同一时间段的 1 节已并入新的学生', warnings: ['同一时间段已有这节课（L20261103-01），已把 李四 并入，共 2 人'],
    records: [{ ...existing, students: ['张三', '李四'] }],
  };
  sandbox.sayLesson();
  await tick();
  check('合并学生后不重复加一条', sandbox.DATA.records.length === 1, JSON.stringify(sandbox.DATA.records));
  check('合并学生后学生名单更新', sandbox.DATA.records[0].students.length === 2, JSON.stringify(sandbox.DATA.records[0]));
  check('合并学生后 byDate 也只有一条', sandbox.byDate.get('2026-11-03').length === 1, JSON.stringify(sandbox.byDate.get('2026-11-03')));
  check('合并学生提示弹出来', calls.toasts.some((t) => t.indexOf('并入新的学生') >= 0), String(calls.toasts));
}

console.log('');
console.log(passed + ' passed, ' + failures.length + ' failed');
if (failures.length) {
  for (const f of failures) console.log('  - ' + f);
  process.exit(1);
}
