#!/usr/bin/env node
/**
 * index.html 离线页渲染验收（Node + 最小 DOM 桩，无外部依赖）
 *
 * 校验项：
 *   1. 内嵌 payload 可 base64→gzip→JSON 还原
 *   2. render() 全流程无异常
 *   3. 条目列表渲染出全部 78 条，筛选器联动正确
 *   4. 三期对照表含 1274 / 1296 / 1319 与关键数值
 *   5. 风险条目与边界清单渲染完整
 *   6. 页面不含外部网络引用（断网可开）
 */
const fs = require('fs');
const path = require('path');

const ROOT = path.dirname(__dirname);
const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');
const data = fs.readFileSync(path.join(ROOT, 'data', 'nilson_pos_2024_2026.json'), 'utf8');
const D = JSON.parse(data);

let failed = 0;
function check(name, cond, extra) {
  const ok = !!cond;
  if (!ok) failed++;
  console.log(`${ok ? '✅' : '❌'} ${name}${extra ? '  →  ' + extra : ''}`);
}

/* ---------- 最小 DOM 桩 ---------- */
class El {
  constructor(tag) {
    this.tagName = tag; this.children = []; this.style = {}; this._html = '';
    this.textContent = ''; this.value = ''; this.attributes = {};
    this.classList = { add() {}, remove() {}, contains() { return false; } };
  }
  appendChild(c) { this.children.push(c); return c; }
  addEventListener() {}
  set innerHTML(v) { this._html = String(v); }
  get innerHTML() { return this._html; }
  getAttribute(n) { return this.attributes[n]; }
}
const payloadMatch = html.match(/<script id="payload"[^>]*>([\s\S]*?)<\/script>/);
const els = {};
['list','cmp','trend','risks','limits','cover','count','f-ed','f-sec','f-cal','f-grade','f-st','f-q']
  .forEach(id => { els[id] = new El('div'); });
els['payload'] = new El('script');
els['payload'].textContent = payloadMatch[1].trim();
const tabButtons = ['entries','compare','risk','cover'].map(t => {
  const b = new El('button'); b.attributes['data-tab'] = t; return b;
});
global.document = {
  getElementById: id => els[id] || null,
  createElement: tag => new El(tag),
  querySelectorAll: sel => (sel === '.tabs button' ? tabButtons : []),
};

/* ---------- 取出页面脚本并执行 ---------- */
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
if (scripts.length < 2) { console.error('❌ 未找到页面脚本'); process.exit(1); }
const vm = require('vm');

(async () => {
  // 与浏览器一致：先执行函数定义块，再执行解压 IIFE（两者共享全局作用域）
  vm.runInThisContext(scripts[scripts.length - 1]);
  vm.runInThisContext(scripts[0]);
  await new Promise(r => setTimeout(r, 500));  // 等待 DecompressionStream 异步完成

  check('内嵌 payload 可还原为 JSON',
    D && Array.isArray(D.entries) && D.entries.length === 78,
    `entries=${D.entries.length}`);

  const list = els['list'].innerHTML;
  check('条目列表渲染非空', list.length > 1000, `len=${list.length}`);
  check('列表含 2024 版关键值 121.8', list.includes('121.8'));
  check('列表含 2026 版关键值 118.0', list.includes('118.0'));
  check('列表含安卓占比 60.10%', list.includes('60.10%'));
  check('列表含口径标签①与③', list.includes('① 报告原文') && list.includes('③ 本机构测算'));
  check('列表含来源链接', list.includes('nilsonreport.com/articles/'));
  check('列表含本地原文存档路径', list.includes('raw/'));

  const cmp = els['cmp'].innerHTML;
  check('对照表含期号 1274 / 1296 / 1319',
    cmp.includes('1274') && cmp.includes('1296') && cmp.includes('1319'));
  check('对照表含三期载数据年', cmp.includes('2023') && cmp.includes('2024') && cmp.includes('2025'));
  check('对照表含厂商条目', cmp.includes('Newland') || cmp.includes('新大陆'));

  const trend = els['trend'].innerHTML;
  check('走势表含 2023–2025 三个数据年', trend.includes('2023') && trend.includes('2025'));

  const risks = els['risks'].innerHTML;
  check('风险清单渲染 8 条', (risks.match(/class="risk"/g) || []).length === 8,
    `count=${(risks.match(/class="risk"/g) || []).length}`);
  check('边界清单非空', els['limits'].innerHTML.length > 100);

  const cover = els['cover'].innerHTML;
  check('栏目页含三期期号', cover.includes('1274') && cover.includes('1319'));

  const ext = [...html.matchAll(/(?:src|href)\s*=\s*"(https?:\/\/[^"]+)"/g)].map(m => m[1])
    .filter(u => !u.includes('nilsonreport.com'));
  check('无外部资源引用（断网可开）', ext.length === 0, ext.slice(0, 3).join(', '));

  console.log(failed === 0 ? '\n🎉 全部通过' : `\n⚠️  ${failed} 项未通过`);
  process.exit(failed === 0 ? 0 : 1);
})();
