/*
 * vxe-table 分页结果导出脚本（浏览器 Console 版）
 *
 * 用法：
 *   1. 在公司查询页执行你的 SQL，把表格翻到【第 1 页】
 *   2. F12 打开 Console，粘贴本文件全部内容，回车
 *   3. 脚本会自动翻完所有页 → 再翻回第 1 页 → 自动下载一个 .xls 文件
 *   4. 用 Excel 打开（若提示"格式与扩展名不符"点"是"即可）
 *
 * 特点：
 *   - 不依赖接口结构，自动识别取数接口
 *   - 所有列以文本格式导出，长数字末尾不会变 0
 *   - 解析前对 >=16 位数字做保护，避免 JS 解析丢精度
 *
 * 如果不工作，看 Console 里的日志，把最后几行告诉我即可。
 */
(async () => {
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const log = (...a) => console.log('%c[导出]', 'color:#09f;font-weight:bold', ...a);

  // ===== 1. 劫持 fetch / XHR，截获响应原文 =====
  const cap = []; // { url, body, txt }
  const _fetch = window.fetch;
  window.fetch = async function (...args) {
    const res = await _fetch.apply(this, args);
    try {
      const url = (args[0] && args[0].url) || args[0];
      const body = (args[1] && args[1].body) || '';
      res.clone().text().then((txt) => cap.push({ url: '' + url, body: '' + body, txt }));
    } catch (e) {}
    return res;
  };
  const _open = XMLHttpRequest.prototype.open;
  const _send = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.open = function (m, u) { this.__u = u; return _open.apply(this, arguments); };
  XMLHttpRequest.prototype.send = function (b) {
    this.__b = b;
    this.addEventListener('load', function () {
      try { cap.push({ url: '' + this.__u, body: '' + (this.__b || ''), txt: this.responseText }); } catch (e) {}
    });
    return _send.apply(this, arguments);
  };
  const restore = () => { window.fetch = _fetch; XMLHttpRequest.prototype.open = _open; XMLHttpRequest.prototype.send = _send; };

  // ===== 2. 翻页：找“下一页 / 上一页”按钮 =====
  const pick = (sels, kw) => {
    for (const s of sels) { const el = document.querySelector(s); if (el && !el.disabled && !/is--disabled|is-disabled/.test(el.className)) return el; }
    if (kw) return [...document.querySelectorAll('button,li,a,span')].find((el) =>
      kw.test(el.textContent || '') && !el.disabled && !/is--disabled|is-disabled/.test(el.className));
    return null;
  };
  const nextBtn = () => pick(['.vxe-pager--next-btn:not(.is--disabled)', '.btn-next:not([disabled])'], /下一页|下页|next/i);
  const prevBtn = () => pick(['.vxe-pager--prev-btn:not(.is--disabled)', '.btn-prev:not([disabled])'], /上一页|上页|prev/i);

  const clickWait = async (btn) => {
    const before = cap.length;
    btn.click();
    const t0 = Date.now();
    while (cap.length === before && Date.now() - t0 < 8000) await sleep(150);
    await sleep(400); // 等渲染/后续请求稳定
  };

  // 正向翻到底
  log('开始正向翻页…');
  for (let i = 0; i < 5000; i++) { const b = nextBtn(); if (!b) break; await clickWait(b); log('→ 第', i + 2, '页'); }
  // 反向翻回第 1 页（补回劫持前已加载的页）
  log('开始反向翻回第 1 页…');
  for (let i = 0; i < 5000; i++) { const b = prevBtn(); if (!b) break; await clickWait(b); }
  await sleep(500);
  restore();
  log('翻页完成，共截获请求', cap.length, '条，开始解析…');

  // ===== 3. 解析 + 找出取数接口 =====
  const parseSafe = (txt) => {
    try { return JSON.parse(txt.replace(/:(\s*)(-?\d{16,})(\s*[,}\]])/g, ':$1"$2"$3')); }
    catch (e) { try { return JSON.parse(txt); } catch (e2) { return null; } }
  };
  const findRows = (obj) => {
    let best = null;
    (function walk(o) {
      if (Array.isArray(o)) {
        if (o.length && o.every((x) => x && typeof x === 'object' && !Array.isArray(x))) {
          if (!best || o.length > best.length) best = o;
        }
        o.forEach(walk);
      } else if (o && typeof o === 'object') { Object.values(o).forEach(walk); }
    })(obj);
    return best;
  };
  const pageNumOf = (c) => {
    const m = (c.url + ' ' + c.body).match(/page\s*(?:number|no|num|index)?["'\s]*[:=]["'\s]*(\d+)/i);
    return m ? +m[1] : null;
  };

  // 只保留“响应里含行数组”的请求；多种路径时取出现最频繁的那个（=取数接口）
  const seenTxt = new Set();
  let withRows = cap
    .filter((c) => { if (seenTxt.has(c.txt)) return false; seenTxt.add(c.txt); return true; })
    .map((c) => ({ ...c, rows: findRows(parseSafe(c.txt) || {}), page: pageNumOf(c) }))
    .filter((c) => c.rows && c.rows.length);

  if (!withRows.length) {
    console.error('[导出] 没截到任何带数据的接口。可能：① 不是从第 1 页开始；② 取数走了别的方式。把这条信息告诉我。');
    return;
  }
  const pathOf = (u) => { try { return new URL(u, location.href).pathname; } catch (e) { return u.split('?')[0]; } };
  const freq = {};
  withRows.forEach((c) => { const p = pathOf(c.url); freq[p] = (freq[p] || 0) + 1; });
  const dataPath = Object.keys(freq).sort((a, b) => freq[b] - freq[a])[0];
  withRows = withRows.filter((c) => pathOf(c.url) === dataPath);

  // 按页码排序（取不到页码就按出现顺序）
  if (withRows.every((c) => c.page != null)) withRows.sort((a, b) => a.page - b.page);

  // ===== 4. 合并所有行 =====
  const rows = [];
  withRows.forEach((c) => c.rows.forEach((r) => rows.push(r)));
  // 列：按首次出现顺序取并集，去掉 vxe 内部字段
  const cols = [];
  rows.forEach((r) => Object.keys(r).forEach((k) => { if (k !== '_X_ROW_KEY' && !cols.includes(k)) cols.push(k); }));
  log('取数接口:', dataPath, '｜页数:', withRows.length, '｜总行数:', rows.length, '｜列数:', cols.length);

  // ===== 5. 导出为 .xls（HTML 表格 + 强制文本格式，长数字不丢位）=====
  const esc = (v) => {
    if (v == null) return '';
    if (typeof v === 'object') v = JSON.stringify(v);
    return ('' + v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r?\n/g, '<br>');
  };
  const thead = '<tr>' + cols.map((c) => '<th>' + esc(c) + '</th>').join('') + '</tr>';
  const tbody = rows.map((r) => '<tr>' + cols.map((c) => '<td>' + esc(r[c]) + '</td>').join('') + '</tr>').join('');
  const html =
    '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">' +
    '<head><meta charset="utf-8"><style>td,th{mso-number-format:"\\@";border:0.5pt solid #ccc;}</style></head>' +
    '<body><table>' + thead + tbody + '</table></body></html>';
  const blob = new Blob(['﻿' + html], { type: 'application/vnd.ms-excel;charset=utf-8' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'export_' + new Date().toISOString().slice(0, 19).replace(/[:T]/g, '') + '.xls';
  document.body.appendChild(a); a.click(); a.remove();
  log('✅ 已触发下载：', a.download, '（', rows.length, '行）');
})();
