// 页签状态（#expense 等）回归测试：刷新/重载后要回到原来那个页签。
// 用法：node lesson-tracker/tests/view_state_dom_test.mjs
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

function loadBlock(options = {}) {
  const html = readFileSync(gallery, 'utf8');
  const begin = html.indexOf('/* VIEW-STATE-BEGIN */');
  const end = html.indexOf('/* VIEW-STATE-END */');
  if (begin < 0 || end < 0) throw new Error('总览页里找不到 VIEW-STATE 标记');
  const block = html.slice(begin, end);
  const calls = { renders: 0, hashes: [], fetches: [] };
  const tabs = ['day', 'all', 'expense', 'rules'].map((id) => ({
    dataset: { view: id },
    className: 'tab',
    classList: {
      toggle(name, on) { this.owner.className = on ? 'tab active' : 'tab'; },
    },
  }));
  tabs.forEach((tab) => { tab.classList.owner = tab; });
  const storage = {};
  if (options.session) storage.lessonView = options.session;
  const sandbox = {
    location: { hash: options.hash || '' },
    window: { name: options.name || '' },
    history: { replaceState(_state, _title, url) { calls.hashes.push(url); sandbox.location.hash = url; } },
    sessionStorage: { getItem: (k) => storage[k] || null, setItem: (k, v) => { storage[k] = v; } },
    document: { querySelectorAll: () => tabs },
    DATA: { lastView: options.dataLastView || '' },
    apiBase: () => '',
    view: 'day',
    render() { calls.renders += 1; },
    fetch(url) {
      calls.fetches.push(String(url));
      const payload = options.serverView ? { ok: true, lastView: options.serverView } : { ok: true, lastView: '' };
      return Promise.resolve({ json: () => Promise.resolve(payload), ok: true });
    },
    console,
  };
  if (options.noFetch) delete sandbox.fetch;
  createContext(sandbox);
  runInContext(block, sandbox, { filename: 'view-state.js' });
  return { sandbox, calls, tabs, storage };
}

const tick = () => new Promise((r) => setTimeout(r, 0));

// 1. 没有记忆 → 按天查看
{
  const { sandbox } = loadBlock();
  check('没有记忆默认按天查看', sandbox.viewFromHash() === 'day');
}

// 2. 各种记忆来源
{
  const { sandbox } = loadBlock({ hash: '#expense' });
  check('hash 是 #expense 就回到报销', sandbox.viewFromHash() === 'expense');
}
{
  const { sandbox } = loadBlock({ name: JSON.stringify({ lessonView: 'expense' }) });
  check('window.name 记着也能恢复', sandbox.viewFromHash() === 'expense');
}
{
  const { sandbox } = loadBlock({ session: 'expense' });
  check('sessionStorage 记着也能恢复', sandbox.viewFromHash() === 'expense');
}
{
  const { sandbox } = loadBlock({ dataLastView: 'expense' });
  check('页面内嵌的 lastView 也能恢复', sandbox.viewFromHash() === 'expense');
}
{
  const { sandbox } = loadBlock({ hash: '#all', dataLastView: 'expense' });
  check('本地记忆优先于服务端记忆', sandbox.viewFromHash() === 'all');
}
{
  const { sandbox } = loadBlock({ hash: '#乱写' });
  check('陌生 hash 回落到按天查看', sandbox.viewFromHash() === 'day');
}

// 3. 切页签：写 hash、记 window.name/sessionStorage、通知服务端、重渲染
{
  const { sandbox, calls, tabs, storage } = loadBlock();
  sandbox.setView('expense');
  check('切到报销会写 #expense', calls.hashes[calls.hashes.length - 1] === '#expense', String(calls.hashes));
  check('切页签会重渲染', calls.renders === 1, String(calls.renders));
  check('记进 window.name', JSON.parse(sandbox.window.name).lessonView === 'expense', sandbox.window.name);
  check('记进 sessionStorage', storage.lessonView === 'expense', String(storage.lessonView));
  check('通知服务端', calls.fetches.some((u) => u.indexOf('/api/ui-view?view=expense') >= 0), String(calls.fetches));
  const active = tabs.filter((t) => t.className.indexOf('active') >= 0).map((t) => t.dataset.view);
  check('只有报销按钮高亮', active.length === 1 && active[0] === 'expense', String(active));
}

// 4. 静默切换（启动时用）不改 hash、不重渲染
{
  const { sandbox, calls } = loadBlock({ hash: '#expense' });
  sandbox.setView(sandbox.viewFromHash(), true);
  check('静默恢复不重渲染', calls.renders === 0);
}

// 5. 本地没有任何记忆时，向服务端要上次的页签
{
  const { sandbox, calls } = loadBlock({ serverView: 'expense' });
  sandbox.restoreViewFromServer();
  await tick();
  check('服务端记忆能恢复页签', sandbox.view === 'expense', String(sandbox.view));
  check('恢复后重渲染', calls.renders === 1, String(calls.renders));
}
{
  const { sandbox, calls } = loadBlock({ hash: '#all', serverView: 'expense' });
  sandbox.restoreViewFromServer();
  await tick();
  check('本地有记忆时不问服务端', calls.fetches.length === 0, String(calls.fetches));
  check('保留本地页签', sandbox.view !== 'expense' || sandbox.savedViewMemory() === 'all');
}

console.log('');
console.log(passed + ' passed, ' + failures.length + ' failed');
if (failures.length) {
  for (const f of failures) console.log('  - ' + f);
  process.exit(1);
}
