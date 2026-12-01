/**
 * 前端冒烟测试：用极简 DOM stub 真跑一遍 index.html 里的脚本。
 *
 * 目的：前端没有任何测试框架，改完 HTML 只能靠人肉点。这个脚本把
 * 「拿真实 payload → boot() → render()」跑一遍，能抓到未定义变量、拼错
 * 的属性、空数组导致的崩溃这类运行时错误。
 *
 * 用法（由 tests/test_ui_smoke.py 调用，也可手动跑）：
 *   node tools/ui_smoke.mjs <payload.json>
 * 退出码 0 = 渲染无异常，且关键区域非空。
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const repo = path.dirname(here);
const html = fs.readFileSync(path.join(repo, 'gmr_core', 'web', 'index.html'), 'utf8');
const payloadPath = process.argv[2];
const payload = JSON.parse(fs.readFileSync(payloadPath, 'utf8'));

/* ---------------- 极简 DOM ---------------- */
class ClassList {
  constructor() { this.set = new Set(); }
  add(...c) { c.forEach(x => this.set.add(x)); }
  remove(...c) { c.forEach(x => this.set.delete(x)); }
  toggle(c, force) {
    const on = force === undefined ? !this.set.has(c) : !!force;
    on ? this.set.add(c) : this.set.delete(c);
    return on;
  }
  contains(c) { return this.set.has(c); }
}

class El {
  constructor(tag = 'div', sel = '') {
    this.tagName = tag.toUpperCase();
    this.sel = sel;
    this.innerHTML = '';
    this.textContent = '';
    this.value = '';
    this.dataset = {};
    this.style = {};
    this.classList = new ClassList();
    this.children = [];
    this.disabled = false;
    this.selectionStart = 0;
  }
  appendChild(c) { this.children.push(c); return c; }
  remove() {}
  focus() {}
  setSelectionRange() {}
  querySelector() { return new El(); }
  querySelectorAll() { return []; }
  setAttribute() {}
  getAttribute() { return null; }
  click() {}
  addEventListener() {}
}

const els = new Map();
const get = sel => {
  if (!els.has(sel)) els.set(sel, new El('div', sel));
  return els.get(sel);
};

globalThis.document = {
  querySelector: get,
  querySelectorAll: () => [],
  getElementById: id => get('#' + id),
  createElement: tag => new El(tag),
  addEventListener: () => {},
  body: new El('body'),
  removeEventListener: () => {},
};
globalThis.window = {
  __DATA__: payload,
  addEventListener: () => {},
  CSS: { escape: s => String(s).replace(/["\\]/g, '\\$&') },
};
// Node 24 的 navigator 是只读 getter；页面脚本只会读 clipboard，所以给个空对象即可
Object.defineProperty(globalThis, 'navigator', { value: {}, configurable: true });
globalThis.fetch = async () => {
  throw new Error('冒烟测试不应发起网络请求');
};
globalThis.confirm = () => false;
globalThis.alert = m => { throw new Error('不应使用 alert：' + m); };

/* ---------------- 执行页面脚本 ---------------- */
const m = html.match(/<script>([\s\S]*)<\/script>/);
if (!m) {
  console.error('FAIL: 找不到 <script> 块');
  process.exit(1);
}
// boot() 在 window.__DATA__ 存在时同步渲染；顺便把内部函数暴露出来做多视图断言
try {
  new Function(m[1] + '\n;globalThis.__APP = {S, render, apply, filtered, renderData, renderEditBar};')();
} catch (err) {
  console.error('FAIL: 脚本执行抛异常：', err && err.stack || err);
  process.exit(1);
}

/* ---------------- 断言关键区域 ---------------- */
const APP = globalThis.__APP;
let bad = 0;
const check = (name, ok, extra = '') => {
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${name}${ok ? '' : '  ' + extra}`);
  if (!ok) bad++;
};
const grab = () => get('#screen').innerHTML;

const screen = grab();
const hasMats = (payload.materials || []).length > 0;
if (hasMats) {
  check('结果表头', screen.includes('P/N / 物料'));
  check('周列', /WK2647|WK2530/.test(screen));
  check('KPI 风险物料', screen.includes('风险物料'));
  check('工具条', screen.includes('只看有缺口'));
  check('行数据', (screen.match(/class="mat /g) || []).length > 0);
  check('明细行', screen.includes('Order 实单'));
  check('修改入口', screen.includes('修改数据'));
  check('右键提示', screen.includes('右键点周列可设为当前周'));
  if (payload.has_overrides) check('系统值切换', screen.includes('仅系统值'));
} else if (payload.stage === 'incomplete') {
  check('引导标题', screen.includes('把 5 份 Excel 放进来') || screen.includes('还差'));
  check('步骤条', screen.includes('导入 5 份 Excel') && screen.includes('看缺口'));
  check('拖拽区', screen.includes('拖拽 Excel 到这里'));
  check('五张卡片', (screen.match(/class="kind /g) || []).length === 5);
  check('每类用途', screen.includes('算 Intake 行') && screen.includes('算 Supply 行'));
  check('示例数据入口', screen.includes('先看示例'));
  // 回归：没导入数据时不能有任何「已导入」
  check('未导入状态正确', !screen.includes('已导入'),
        `出现 ${(screen.match(/已导入/g) || []).length} 处「已导入」`);
} else {
  check('错误标题', screen.includes('这次没能算出来'));
  check('重试按钮', screen.includes('重试'));
  check('示例数据入口', screen.includes('用示例数据试用'));
}

/* ---------------- 导入页（有数据时回到状态页）---------------- */
if (hasMats) {
  APP.S.view = 'import';
  APP.render();
  const impHtml = grab();
  check('导入页显示已导入', impHtml.includes('已导入'), '未找到「已导入」');
  check('导入页无未导入', !impHtml.includes('未导入'),
        `出现 ${(impHtml.match(/未导入/g) || []).length} 处「未导入」`);
  APP.S.view = 'results';
  APP.render();
}

/* ---------------- 修改模式 ---------------- */
if (hasMats) {
  APP.S.edit = true;
  APP.render();
  const editHtml = grab();
  check('修改模式有输入框', (editHtml.match(/class="cellinp"/g) || []).length > 20,
        `count=${(editHtml.match(/class="cellinp"/g) || []).length}`);
  check('修改模式提示条', editHtml.includes('修改模式已开启'));
  APP.S.edit = false;
  APP.render();
}

/* ---------------- 原始数据页 ---------------- */
if (hasMats) {
  APP.S.view = 'data';
  APP.render();
  const dataHtml = grab();
  check('原始数据页', dataHtml.includes('导入 / 调整记录') && dataHtml.includes('GMR 物料'));
  check('原始数据说明', dataHtml.includes('导入进来的原始表格'));
  APP.S.view = 'results';
  APP.render();
}

/* ---------------- 拼接错误 ---------------- */
const finalHtml = grab();
for (const token of ['undefined', 'NaN', '[object Object]']) {
  if (finalHtml.includes(token)) {
    const at = finalHtml.indexOf(token);
    console.error(`FAIL: 渲染结果包含 ${token}：…${finalHtml.slice(Math.max(0, at - 60), at + 40)}…`);
    bad++;
  }
}
const mats = (payload.materials || []).length;
console.log(`info ${hasMats ? '结果页' : (payload.stage === 'incomplete' ? '导入页' : '错误页')} / `
  + `物料 ${mats} 组 / 周 ${(payload.weeks || []).length} 列 / HTML ${(screen.length / 1024).toFixed(1)}KB`);
process.exit(bad ? 1 : 0);
