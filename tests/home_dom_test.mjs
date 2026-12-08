// 老师主页（启动页）的回归测试：卡片渲染、转义、新增/改名/删除请求。
// 用法：node lesson-tracker/tests/home_dom_test.mjs
// 需要 python 才能现场生成主页夹具（RE_LESSON_PYTHON 可指定解释器）。
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { createContext, runInContext } from 'node:vm';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = join(here, '..');
const lessonPy = join(repoRoot, 'lesson.py');
const python = process.env.RE_LESSON_PYTHON || (process.platform === 'win32' ? 'python' : 'python3');

let passed = 0;
const failures = [];
function check(name, ok, detail) {
  if (ok) { passed += 1; console.log('  ok   ' + name); }
  else { failures.push(name + (detail ? ' → ' + detail : '')); console.log('  FAIL ' + name + (detail ? ' → ' + detail : '')); }
}

const tmp = mkdtempSync(join(tmpdir(), 'rel-home-'));
const homeFile = join(tmp, 'home.html');

function generateHome() {
  const env = { ...process.env };
  try {
    execFileSync(python, [
      lessonPy, 'home',
      '--out', homeFile,
      '--data-dir', join(tmp, 'data'),
      '--export-dir', join(tmp, 'exports'),
    ], { cwd: repoRoot, env, stdio: 'pipe' });
  } catch (error) {
    console.error('生成主页夹具失败：' + String(error && error.message));
    console.error('可以用 RE_LESSON_PYTHON=<python 路径> 指定解释器');
    process.exit(1);
  }
  return readFileSync(homeFile, 'utf8');
}

function loadHome(data) {
  const html = generateHome();
  const begin = html.indexOf('/* HOME-BEGIN */');
  const end = html.indexOf('/* HOME-END */');
  if (begin < 0 || end < 0) throw new Error('主页里找不到 HOME-BEGIN/HOME-END 标记');
  const block = html.slice(begin, end);
  const calls = { fetches: [], prompts: [], confirms: [] };
  const elements = {
    'home-data': { textContent: JSON.stringify(data) },
    'teacher-list': { innerHTML: '', addEventListener() {} },
    'home-total': { textContent: '' },
    'toast': { textContent: '', style: {} },
    'teacher-name': { value: '' },
    'add-teacher': { addEventListener() {} },
    'dialog': { hidden: true },
    'dialog-title': { textContent: '' },
    'dialog-message': { textContent: '', style: {} },
    'dialog-input': { value: '', style: {} },
    'dialog-ok': { textContent: '', className: '' },
    'dialog-cancel': { textContent: '' },
    'teacher-view': { hidden: false },
    'rules-view': { hidden: true },
    'open-rules': { style: {}, addEventListener() {} },
    'back-teachers': { style: {}, addEventListener() {} },
    'rule-list': { innerHTML: '' },
    'rules-count': { textContent: '' },
    'rules-error': { textContent: '', style: {} },
    'new-rule-name': { value: '', addEventListener() {} },
    'new-rule-fixed': { checked: false, addEventListener() {} },
    'new-rule-type': segStub('small'),
    'new-rule-type-hint': { textContent: '' },
    'new-rule-amount': { value: '', addEventListener() {} },
    'new-rule-amount-wrap': { style: {} },
    'new-rule-rates': { style: {} },
    'new-rule-rate-rows': fakeRateBox(),
    'new-rule-pay-hint': { textContent: '' },
    'new-rule-from': { value: '2', disabled: false },
    'new-rule-extra': { value: '0', disabled: false },
  };
  const sandbox = {
    document: { getElementById: (id) => elements[id] || null },
    location: { href: '', protocol: 'http:' },
    window: {
      prompt: (label) => { calls.prompts.push(label); return calls.promptAnswer; },
      confirm: (text) => { calls.confirms.push(text); return calls.confirmAnswer !== false; },
    },
    fetch(url, options) {
      calls.fetches.push({ url: String(url), body: options && options.body ? JSON.parse(options.body) : null });
      const isRules = String(url).indexOf('/api/pricing-rules') >= 0;
      return Promise.resolve({
        ok: true,
        status: 200,
        json: () => Promise.resolve(isRules
          ? { ok: true, message: 'ok', rules: calls.nextRules || [], usage: calls.nextUsage || {} }
          : { ok: true, teachers: data.teachers || [] }),
      });
    },
    setTimeout: (fn) => { if (typeof fn === 'function') return 0; return 0; },
    clearTimeout: () => {},
    console,
  };
  createContext(sandbox);
  runInContext(block, sandbox, { filename: 'home.js' });
  return { sandbox, elements, calls };
}

const tick = () => new Promise((resolve) => setTimeout(resolve, 0));

// 班型用的是分段按钮（不是原生 select）：给测试一个最小可用的替身
function segStub(value = 'small') {
  const el = {
    _value: value,
    getAttribute() { return el._value; },
    setAttribute(_name, next) { el._value = next; },
    querySelectorAll() { return []; },
  };
  return el;
}

// 「按年级每小时课时费」的行容器：只实现被用到的几个方法
function fakeRateBox() {
  const box = {
    _rows: [],
    insertAdjacentHTML(_pos, html) {
      if (html.indexOf('rate-empty') >= 0) return null;
      const grade = (html.match(/<option value="([^"]+)" selected>/) || [])[1] || '';
      const hourly = (html.match(/class="rate-hourly"[^>]*value="([^"]*)"/) || [])[1] || '';
      const el = {
        scope: 'new',
        grade: grade,
        hourly: Number(hourly) || 0,
        parentNode: box,
        getAttribute(name) { return name === 'data-scope' ? el.scope : null; },
        querySelector(sel) {
          if (sel === '.rate-grade') return { value: el.grade };
          if (sel === '.rate-hourly') return { value: el.hourly ? String(el.hourly) : '' };
          return null;
        },
      };
      box._rows.push(el);
      return el;
    },
    querySelectorAll(sel) { return sel === '.rate-row' ? box._rows.slice() : []; },
    querySelector() { return null; },
    removeChild(el) {
      const index = box._rows.indexOf(el);
      if (index >= 0) box._rows.splice(index, 1);
    },
  };
  Object.defineProperty(box, 'innerHTML', {
    get() { return ''; },
    set(value) { if (!value) box._rows.length = 0; },
  });
  return box;
}

const fixture = {
  teachers: [
    {
      id: 't0', name: '默认老师', color: '#2f5597', sessions: 31, students: 41, minutes: 3120,
      amount: 3593.75, expenses: 1323.97, expense_count: 4, last_date: '2026-11-29', error: '',
    },
    {
      id: 't1', name: '张三', color: '#c2410c', sessions: 0, students: 0, minutes: 0,
      amount: 0, expenses: 0, expense_count: 0, last_date: '', error: '',
    },
  ],
  token: '',
};

try {
  // 1. 卡片渲染：统计、按钮、空状态
  {
    const { sandbox, elements } = loadHome(fixture);
    const html = sandbox.cardHtml(fixture.teachers[0]);
    check('卡片有名字', html.indexOf('默认老师') >= 0);
    check('卡片有节数', html.indexOf('31') >= 0);
    check('卡片有课时费', html.indexOf('¥3,593.75') >= 0, html.slice(0, 120));
    check('卡片有报销', html.indexOf('¥1,323.97') >= 0);
    check('卡片有最近上课', html.indexOf('2026年11月29日') >= 0, html.slice(0, 200));
    check('卡片有三个操作', (html.match(/data-action=/g) || []).length === 3);
    check('进入按钮带老师 id', html.indexOf('data-action="enter" data-id="t0"') >= 0);
    check('没有记录时显示还没有记录', sandbox.cardHtml(fixture.teachers[1]).indexOf('还没有记录') >= 0);

    sandbox.renderHome(fixture.teachers);
    check('渲染两位老师', elements['teacher-list'].innerHTML.split('class="card"').length - 1 === 2);
    check('合计显示两位老师', elements['home-total'].textContent.indexOf('2 位老师') === 0,
      elements['home-total'].textContent);
    check('合计节数', elements['home-total'].textContent.indexOf('31 节') >= 0,
      elements['home-total'].textContent);

    sandbox.renderHome([]);
    check('空名单显示空状态', elements['teacher-list'].innerHTML.indexOf('还没有老师') >= 0);
    check('空名单合计', elements['home-total'].textContent === '还没有老师', elements['home-total'].textContent);
  }

  // 2. 名字转义：不能把用户输入当 HTML
  {
    const { sandbox } = loadHome(fixture);
    const html = sandbox.cardHtml({ id: 't9', name: '<b>坏</b>', color: '#333', sessions: 0 });
    check('名字里的标签被转义', html.indexOf('<b>坏</b>') < 0 && html.indexOf('&lt;b&gt;') >= 0, html.slice(0, 160));
  }

  // 3. 进入链接：带老师 id，有 token 时带 token
  {
    const plain = loadHome(fixture);
    check('进入链接', plain.sandbox.teacherLink('t1') === '/t/t1/', plain.sandbox.teacherLink('t1'));
    const withToken = loadHome({ ...fixture, token: 't0k' });
    check('进入链接带 token', withToken.sandbox.teacherLink('t1') === '/t/t1/?token=t0k',
      withToken.sandbox.teacherLink('t1'));
    withToken.sandbox.enterTeacher('t1');
    check('进入老师会跳转', withToken.sandbox.location.href === '/t/t1/?token=t0k', withToken.sandbox.location.href);
  }

  // 4. 新增 / 改名 / 删除
  {
    const { sandbox, elements, calls } = loadHome(fixture);
    check('对话框初始收起', elements['dialog'].hidden === true);
    elements['teacher-name'].value = '李四';
    const pending = sandbox.addTeacher();
    check('新增会发请求', calls.fetches.length === 1);
    check('新增请求体', JSON.stringify(calls.fetches[0].body) === JSON.stringify({ action: 'create', name: '李四' }),
      JSON.stringify(calls.fetches[0].body));
    check('新增接口地址', calls.fetches[0].url === '/api/teachers', calls.fetches[0].url);
    await pending;
    await tick();

    // 改名用页面内对话框：Electron 里 window.prompt 会被忽略
    const renaming = sandbox.renameTeacher('t1', '张三');
    check('改名弹出页面内对话框', elements['dialog'].hidden === false);
    check('改名对话框标题', elements['dialog-title'].textContent === '给老师改名',
      elements['dialog-title'].textContent);
    check('改名对话框预填原名', elements['dialog-input'].value === '张三', elements['dialog-input'].value);
    check('没有用 window.prompt', calls.prompts.length === 0);
    elements['dialog-input'].value = '王五';
    sandbox.dialogConfirm();
    await renaming;
    const rename = calls.fetches[calls.fetches.length - 1];
    check('改名请求体', rename.body.action === 'rename' && rename.body.id === 't1' && rename.body.name === '王五',
      JSON.stringify(rename.body));
    check('改完对话框收起', elements['dialog'].hidden === true);

    const beforeCancel = calls.fetches.length;
    const renaming2 = sandbox.renameTeacher('t1', '王五');
    sandbox.dialogCancel();
    await renaming2;
    check('取消改名不请求', calls.fetches.length === beforeCancel);

    const deleting = sandbox.deleteTeacher('t1', '张三', 3);
    check('删除弹出页面内对话框', elements['dialog'].hidden === false);
    check('删除对话框有说明', elements['dialog-message'].textContent.indexOf('张三') >= 0
      && elements['dialog-message'].textContent.indexOf('trash') >= 0,
      elements['dialog-message'].textContent);
    sandbox.dialogCancel();
    await deleting;
    check('取消删除不请求', calls.fetches.length === beforeCancel);

    const deleting2 = sandbox.deleteTeacher('t1', '张三', 3);
    sandbox.dialogConfirm();
    await deleting2;
    const deletion = calls.fetches[calls.fetches.length - 1];
    check('删除请求体', deletion.body.action === 'delete' && deletion.body.id === 't1' && deletion.body.confirm === true,
      JSON.stringify(deletion.body));
  }

  // 5. 失败时不静默：抓不到服务要提示
  {
    const { sandbox, elements } = loadHome(fixture);
    sandbox.fetch = () => Promise.reject(new Error('boom'));
    elements['teacher-name'].value = '李四';
    await sandbox.addTeacher();
    await tick();
    check('请求失败有提示', elements['toast'].textContent.indexOf('操作失败') === 0, elements['toast'].textContent);
  }

  // 6. 课时费规则面板：渲染、新建、固定/大班/金额时禁用加价项、删除确认
  {
    const withRules = Object.assign({}, fixture, {
      pricingRules: {
        rules: [
          { id: 'rbig', name: '大班笔试', fixed: true, class_type: 'big', amount: 300, start_from: 2, extra_per_student: 0 },
          { id: 'rsmall', name: '小班加价', fixed: false, class_type: 'small', amount: 0, start_from: 2, extra_per_student: 50 },
          { id: 'rgrade', name: '按段小班', fixed: false, class_type: 'small', amount: 0,
            rates: [{ grade: '初中', hourly: 150 }, { grade: '高中', hourly: 180 }], start_from: 2, extra_per_student: 50 },
        ],
        usage: { rbig: 3 },
        error: '',
      },
    });
    const { sandbox, elements, calls } = loadHome(withRules);
    sandbox.showRules(true);
    check('切到规则面板', elements['rules-view'].hidden === false && elements['teacher-view'].hidden === true);
    check('规则条数徽标', elements['rules-count'].textContent === '3 条', elements['rules-count'].textContent);
    check('规则卡片渲染', elements['rule-list'].innerHTML.indexOf('大班笔试') >= 0
      && elements['rule-list'].innerHTML.indexOf('小班加价') >= 0, elements['rule-list'].innerHTML.slice(0, 120));
    check('规则卡片显示使用中', elements['rule-list'].innerHTML.indexOf('使用中：<b>3</b> 节课') >= 0,
      elements['rule-list'].innerHTML.slice(0, 400));
    check('金额规则显示金额', elements['rule-list'].innerHTML.indexOf('value="300"') >= 0,
      elements['rule-list'].innerHTML.slice(0, 600));
    check('班型用分段按钮而不是下拉', elements['rule-list'].innerHTML.indexOf('class="seg" id="rule-type-rbig"') >= 0
      && elements['rule-list'].innerHTML.indexOf('<select id="rule-type-rbig"') < 0,
      elements['rule-list'].innerHTML.slice(0, 600));
    check('大班课的分段按钮是选中态',
      elements['rule-list'].innerHTML.indexOf('data-value="big" onclick="setRuleType(\'rbig\', \'big\')"') >= 0
      || elements['rule-list'].innerHTML.indexOf('class="seg-btn active" data-value="big"') >= 0,
      elements['rule-list'].innerHTML.slice(0, 700));
    check('固定/大班的规则加价项禁用',
      elements['rule-list'].innerHTML.indexOf('id="rule-from-rbig" value="2" disabled') >= 0,
      elements['rule-list'].innerHTML.slice(0, 900));
    check('小班规则加价项可编辑',
      elements['rule-list'].innerHTML.indexOf('id="rule-from-rsmall" value="2">') >= 0,
      elements['rule-list'].innerHTML.slice(0, 900));
    check('按段规则摘要写按段', elements['rule-list'].innerHTML.indexOf('按段 ¥150~180/时') >= 0,
      elements['rule-list'].innerHTML.slice(0, 1200));
    check('按段规则卡片列出年级段行',
      elements['rule-list'].innerHTML.indexOf('class="rate-row" data-scope="rgrade"') >= 0
      && elements['rule-list'].innerHTML.indexOf('value="180"') >= 0,
      elements['rule-list'].innerHTML.slice(0, 1600));
    check('小班卡片的每小时金额框收起',
      elements['rule-list'].innerHTML.indexOf('id="rule-amount-wrap-rgrade" style="display:none"') >= 0,
      elements['rule-list'].innerHTML.slice(0, 1200));
    check('大班卡片显示每小时金额框',
      elements['rule-list'].innerHTML.indexOf('id="rule-amount-wrap-rbig">') >= 0,
      elements['rule-list'].innerHTML.slice(0, 1200));    sandbox.showRules(false);
    check('返回老师列表', elements['rules-view'].hidden === true && elements['teacher-view'].hidden === false);

    // 新建：勾固定 → 加价项禁用；取消 → 恢复
    elements['new-rule-name'].value = '面试大班';
    elements['new-rule-fixed'].checked = true;
    sandbox.setRuleType('new', 'big');
    check('勾固定后新建表单的加价项禁用',
      elements['new-rule-from'].disabled === true && elements['new-rule-extra'].disabled === true);
    elements['new-rule-fixed'].checked = false;
    sandbox.setRuleType('new', 'small');
    check('取消固定且小班时恢复可编辑',
      elements['new-rule-from'].disabled === false && elements['new-rule-extra'].disabled === false);
    sandbox.setRuleType('new', 'big');
    check('分段按钮切到大班并写回状态', elements['new-rule-type'].getAttribute() === 'big');
    check('只选大班课也禁用加价项',
      elements['new-rule-from'].disabled === true && elements['new-rule-extra'].disabled === true);
    sandbox.setRuleType('new', 'small');
    check('切回小班后加价项恢复',
      elements['new-rule-from'].disabled === false && elements['new-rule-extra'].disabled === false);
    elements['new-rule-amount'].value = '260';
    sandbox.syncRuleInputs('new');
    check('填了每小时金额不影响人头加价（小班）',
      elements['new-rule-from'].disabled === false && elements['new-rule-extra'].disabled === false);
    elements['new-rule-amount'].value = '';

    // 新建：金额带进请求体
    calls.nextRules = [{ id: 'rnew', name: '面试大班', fixed: false, class_type: 'big', amount: 260, start_from: 2, extra_per_student: 0 }];
    sandbox.setRuleType('new', 'big');
    elements['new-rule-amount'].value = '260';
    await sandbox.createRule();
    await tick();
    const createPost = calls.fetches.find((f) => f.body && f.body.action === 'create');
    check('新建规则请求体',
      Boolean(createPost) && createPost.url.indexOf('/api/pricing-rules') >= 0
      && createPost.body.rule.name === '面试大班' && createPost.body.rule.class_type === 'big'
      && createPost.body.rule.amount === 260,
      JSON.stringify(createPost && createPost.body));
    check('新建后清空名字和金额',
      elements['new-rule-name'].value === '' && elements['new-rule-amount'].value === '');
    check('新建后列表刷新', elements['rule-list'].innerHTML.indexOf('面试大班') >= 0, elements['rule-list'].innerHTML.slice(0, 200));

    // 空名字不请求
    const before = calls.fetches.length;
    await sandbox.createRule();
    check('空名字不发请求', calls.fetches.length === before && elements['toast'].textContent.indexOf('先给规则起个名字') >= 0,
      elements['toast'].textContent);
  }

  // 6.1 小班课按年级设每小时课时费：加行、删行、带进请求体
  {
    const { sandbox, elements, calls } = loadHome(fixture);
    const box = elements['new-rule-rate-rows'];
    sandbox.showRules(true);
    sandbox.refreshRateEmpty('new');
    sandbox.syncRuleInputs('new');
    check('小班课默认显示按年级区、收起金额框',
      elements['new-rule-rates'].style.display === '' && elements['new-rule-amount-wrap'].style.display === 'none',
      JSON.stringify([elements['new-rule-rates'].style, elements['new-rule-amount-wrap'].style]));

    sandbox.addRateRow('new');
    sandbox.addRateRow('new');
    check('加行自动挑还没用过的年级段', box._rows.length === 2 && box._rows[0].grade === '小学' && box._rows[1].grade === '初中',
      JSON.stringify(box._rows.map((row) => row.grade)));
    box._rows[0].grade = '初中';
    box._rows[0].hourly = 150;
    box._rows[1].grade = '高中';
    box._rows[1].hourly = 180;
    const read = sandbox.readRateRows('new');
    check('读回填好的段单价',
      read.length === 2 && read[0].grade === '初中' && read[0].hourly === 150 && read[1].hourly === 180,
      JSON.stringify(read));

    elements['new-rule-name'].value = '小班按段';
    calls.nextRules = [{ id: 'rnew', name: '小班按段', fixed: false, class_type: 'small', amount: 0,
      rates: read, start_from: 2, extra_per_student: 0 }];
    await sandbox.createRule();
    await tick();
    const createPost = calls.fetches.find((f) => f.body && f.body.action === 'create');
    check('新建请求体带按段单价', Boolean(createPost)
      && createPost.body.rule.rates.length === 2
      && createPost.body.rule.rates[0].grade === '初中'
      && createPost.body.rule.rates[0].hourly === 150,
      JSON.stringify(createPost && createPost.body));
    check('新建后清空年级行', box._rows.length === 0, JSON.stringify(box._rows.length));

    sandbox.addRateRow('new');
    sandbox.removeRateRow({ parentNode: box._rows[0] });
    check('删行能删掉', box._rows.length === 0, JSON.stringify(box._rows.length));

    sandbox.setRuleType('new', 'big');
    check('切到大班课收起按年级区、显示金额框',
      elements['new-rule-rates'].style.display === 'none' && elements['new-rule-amount-wrap'].style.display === '',
      JSON.stringify([elements['new-rule-rates'].style, elements['new-rule-amount-wrap'].style]));
    check('大班课的说明文案跟着换', elements['new-rule-pay-hint'].textContent.indexOf('整班') >= 0,
      elements['new-rule-pay-hint'].textContent);
    sandbox.setRuleType('new', 'small');
    check('切回小班课说明文案跟着换',
      elements['new-rule-pay-hint'].textContent.indexOf('小学') >= 0
      && elements['new-rule-pay-hint'].textContent.indexOf('初中') >= 0,
      elements['new-rule-pay-hint'].textContent);
  }

  // 7. 删除规则：弹确认框，提示还有几节课在用
  {
    const withRules = Object.assign({}, fixture, {
      pricingRules: {
        rules: [{ id: 'rbig', name: '大班笔试', fixed: true, class_type: 'big', start_from: 2, extra_per_student: 0 }],
        usage: { rbig: 2 },
        error: '',
      },
    });
    const { sandbox, elements, calls } = loadHome(withRules);
    sandbox.showRules(true);
    const deleting = sandbox.deleteRule('rbig');
    check('规则删除有确认框', elements['dialog'].hidden === false
      && elements['dialog-title'].textContent.indexOf('大班笔试') >= 0, elements['dialog-title'].textContent);
    check('删除提示引用数', elements['dialog-message'].textContent.indexOf('还有 2 节课在用') >= 0,
      elements['dialog-message'].textContent);
    sandbox.dialogConfirm();
    await deleting;
    await tick();
    const deletePost = calls.fetches.find((f) => f.body && f.body.action === 'delete');
    check('删除规则请求体', Boolean(deletePost) && deletePost.body.id === 'rbig', JSON.stringify(deletePost && deletePost.body));
  }
} finally {
  rmSync(tmp, { recursive: true, force: true });
}

console.log('');
console.log(passed + ' passed, ' + failures.length + ' failed');
if (failures.length) {
  for (const item of failures) console.log('  - ' + item);
  process.exit(1);
}
