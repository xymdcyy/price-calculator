/* ════════════════════════════════════════════════════════════
   区域法人价格测算 — 前端逻辑（pywebview 桥接驱动）
   ════════════════════════════════════════════════════════════ */
'use strict';

// ⚠️ 不在此处抓取 window.pywebview：pywebview 的注入是异步线程执行的，
// 可能与页面脚本竞态（exe 冷启动时注入晚到，页面脚本先执行会拿到 undefined）。
// 所有桥接调用通过 safeApi() 实时获取，启动时用 waitForBridge() 等待就绪。

// ── 工具 ──────────────────────────────────────────────────
const fmtAmount = (v) => v == null ? '' : Number(v).toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fmtPct = (v) => v == null ? '' : (v * 100).toFixed(2) + '%';
const fmtCoef = (v) => v == null ? '' : Number(v).toFixed(4);
const fmtNum = (v) => v == null ? '' : Number(v).toFixed(4);

function toast(msg, isError = false) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.className = 'toast' + (isError ? ' error' : '');
  el.hidden = false;
  clearTimeout(toast._t);
  toast._t = setTimeout(() => { el.hidden = true; }, 3500);
}

async function safeApi(name, ...args) {
  /* 所有桥接调用的统一错误兜底：pywebview 桥接异常绝不静默；
     api 对象实时获取（注入可能晚到，加载时抓取会拿到 undefined） */
  try {
    const a = window.pywebview && window.pywebview.api;
    if (!a || typeof a[name] !== 'function') {
      throw new Error('桥接未就绪（pywebview.api.' + name + ' 不存在）');
    }
    return await a[name](...args);
  } catch (e) {
    toast('操作失败（' + name + '）: ' + e, true);
    return { ok: false, error: String(e) };
  }
}

function waitForBridge(timeoutMs) {
  /* 等待 pywebview 桥接注入完成（轮询，最多 timeoutMs 毫秒） */
  return new Promise((resolve, reject) => {
    const start = Date.now();
    (function check() {
      try {
        const a = window.pywebview && window.pywebview.api;
        if (a && Object.keys(a).length > 0) return resolve();
      } catch (e) { /* 继续等 */ }
      if (Date.now() - start > timeoutMs) {
        return reject(new Error('pywebview 桥接超时未就绪'));
      }
      setTimeout(check, 100);
    })();
  });
}

function el(tag, cls, text) {
  const node = document.createElement(tag);
  if (cls) node.className = cls;
  if (text != null) node.textContent = text;
  return node;
}

// ── 状态 ──────────────────────────────────────────────────
let paramsRecords = null;   // 法人参数 records
let summaryRecords = null;  // 汇总 records
let detailRecords = null;   // 当前下钻明细 records
let lastFiles = {};         // 文件槽完整路径状态（增量更新）

// ── 文件槽 ────────────────────────────────────────────────
function renderFiles(files) {
  Object.assign(lastFiles, files);  // 合并，避免单项更新清空其他槽显示
  document.querySelectorAll('.slot').forEach(slot => {
    const kind = slot.dataset.kind;
    const pathEl = slot.querySelector('[data-path]');
    const path = lastFiles[kind];
    if (path) {
      pathEl.textContent = path;
      pathEl.classList.add('filled');
    } else {
      pathEl.textContent = '';
      pathEl.classList.remove('filled');
    }
  });
}

document.querySelectorAll('[data-action="choose"]').forEach(btn => {
  btn.addEventListener('click', async () => {
    const kind = btn.closest('.slot').dataset.kind;
    const res = await safeApi('choose_file', kind);
    if (!res.ok) return toast(res.error, true);
    if (res.path) {
      renderFiles({ [kind]: res.path });
      if (kind === 'params') {
        if (res.records) {
          paramsRecords = res.records;
          renderParams();
          toast('法人参数已加载：' + res.records.length + ' 个法人');
        }
      } else {
        toast('已选择：' + basename(res.path));
      }
    }
  });
});

const basename = (p) => p.split(/[\\/]/).pop();

// ── 法人参数 ──────────────────────────────────────────────
const EDITABLE_FIELDS = [
  ['智屏目标毛利率', fmtPct], ['空调目标毛利率', fmtPct],
  ['智屏调整系数覆盖', fmtCoef], ['空调调整系数覆盖', fmtCoef],
  ['智屏调整策略', (v) => v], ['空调调整策略', (v) => v],
];

function renderParams() {
  const area = document.getElementById('params-area');
  area.innerHTML = '';
  if (!paramsRecords || !paramsRecords.length) {
    area.appendChild(el('div', 'empty-hint', '尚未导入法人参数 — 点上方「导入 xlsx」或「选择文件」后自动读取'));
    return;
  }
  const wrap = el('div', 'table-scroll');
  const table = el('table', 'data');
  wrap.appendChild(table);
  const head = table.createTHead();
  const tr = head.insertRow();
  for (const h of ['法人代码', '法人名称', '主责人', '大区',
                   '智屏目标毛利率', '空调目标毛利率',
                   '智屏调整策略', '空调调整策略',
                   '智屏调整系数覆盖', '空调调整系数覆盖']) {
    tr.appendChild(el('th', null, h));
  }
  const body = table.createTBody();
  for (const rec of paramsRecords) {
    const row = body.insertRow();
    row.appendChild(el('td', null, rec['法人代码']));
    row.appendChild(el('td', null, rec['法人名称']));
    row.appendChild(el('td', null, rec['主责人'] || ''));
    row.appendChild(el('td', null, rec['大区'] || ''));
    for (const [field, fmt] of EDITABLE_FIELDS) {
      const td = el('td', 'editable');
      td.dataset.code = rec['法人代码'];
      td.dataset.field = field;
      td.textContent = fmt(rec[field]);
      td.contentEditable = 'true';
      td.title = '点击修改：' + field;
      td.addEventListener('blur', onParamEdit);
      td.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') { e.preventDefault(); td.blur(); }
      });
      row.appendChild(td);
    }
  }
  area.appendChild(wrap);
}

async function onParamEdit(e) {
  const td = e.target;
  const raw = td.textContent.trim();
  const field = td.dataset.field;
  let value = raw;
  if (field.includes('毛利率') || field.includes('覆盖')) {
    // 允许输入 0.04 / 4% / 裸整数 4（=4%）
    const m = raw.match(/^(-?\d+(?:\.\d+)?)\s*%$/);
    value = m ? String(parseFloat(m[1]) / 100) : raw;
    if (value === '') {
      value = '';
    } else {
      const num = parseFloat(value);
      if (isNaN(num)) {
        toast('请输入数字，如 0.04、4% 或 4', true);
        renderParams();
        return;
      }
      // 裸整数/百分数习惯：|v|>1 且 ≤100 视为百分数（4 → 0.04，30 → 0.3）
      if (Math.abs(num) > 1 && Math.abs(num) <= 100) value = String(num / 100);
    }
  }
  const res = await safeApi('update_params', [{ code: td.dataset.code, field, value }]);
  if (!res.ok) {
    toast(res.error, true);
  } else {
    if (res.warnings && res.warnings.length) toast(res.warnings.join('；'), true);
    paramsRecords = res.records;
    renderParams();
  }
}

async function refreshParams() {
  const res = await safeApi('get_params', );
  if (!res.ok) return toast(res.error, true);
  paramsRecords = res.records;
  renderParams();
}

document.querySelector('[data-action="import-params"]').addEventListener('click', async () => {
  const res = await safeApi('import_params', );
  if (!res.ok) return toast(res.error, true);
  if (res.cancelled) return;
  paramsRecords = res.records;
  renderParams();
  toast('法人参数已导入：' + res.records.length + ' 个法人');
});

document.querySelector('[data-action="export-params"]').addEventListener('click', async () => {
  const res = await safeApi('export_params', );
  if (!res.ok) return toast(res.error, true);
  if (!res.cancelled) toast('已导出：' + res.path);
});

// ── 测算 ──────────────────────────────────────────────────
const btnCompute = document.getElementById('btn-compute');
const statusEl = document.getElementById('compute-status');

function setStatus(msg, cls) {
  statusEl.textContent = msg;
  statusEl.className = 'status' + (cls ? ' ' + cls : '');
}

btnCompute.addEventListener('click', async () => {
  btnCompute.disabled = true;
  setStatus('正在计算…');
  try {
    const res = await safeApi('run_compute', );
    if (!res.ok) { setStatus(res.error, 'error'); return; }
    const s = res.stats;
    setStatus(`完成：${s.detail_corps} 个法人有逐型号明细（${s.detail_rows} 行），${s.non_tv_corps} 个法人有非智屏空调数据`, 'ok');
    await loadSummary();
  } catch (e) {
    setStatus(String(e), 'error');
  } finally {
    btnCompute.disabled = false;
  }
});

// ── 汇总表 ────────────────────────────────────────────────
async function loadSummary() {
  const res = await safeApi('get_summary', );
  if (!res.ok) return toast(res.error, true);
  summaryRecords = res.records;
  renderSummary();
  document.getElementById('result-card').hidden = false;
}

function renderSummary() {
  const wrap = document.getElementById('summary-wrap');
  wrap.innerHTML = '';
  if (!summaryRecords) return;
  const table = el('table', 'data');
  const thead = table.createTHead();

  // 分组表头
  const g1 = thead.insertRow();
  const spans = [
    ['主责人', 1], ['法人代码', 1], ['法人名称', 1],
    ['智屏', 4], ['空调', 4], ['非智屏空调', 3], ['备注', 1],
  ];
  for (const [label, span] of spans) {
    const th = el('th', 'group-head', label);
    th.colSpan = span;
    g1.appendChild(th);
  }
  // 列名
  const g2 = thead.insertRow();
  for (const h of ['', '', '',
                   '账面毛利率', '目标毛利率', '调整系数', '调整策略',
                   '账面毛利率', '目标毛利率', '调整系数', '调整策略',
                   '毛利', '收入', '毛利率', '']) {
    g2.appendChild(el('th', null, h));
  }

  const body = table.createTBody();
  for (const rec of summaryRecords) {
    const row = body.insertRow();
    row.className = 'clickable';
    row.title = '点击查看 ' + rec['法人代码'] + ' 逐型号明细';
    row.addEventListener('click', () => openDetail(rec['法人代码']));
    row.appendChild(el('td', null, rec['主责人'] || ''));
    row.appendChild(el('td', 'num', rec['法人代码']));
    row.appendChild(el('td', null, rec['法人名称']));
    for (const f of ['智屏账面毛利率', '智屏目标毛利率', '智屏调整系数']) {
      row.appendChild(el('td', 'num', f === '智屏调整系数' ? fmtCoef(rec[f]) : fmtPct(rec[f])));
    }
    row.appendChild(el('td', null, rec['智屏调整策略'] || ''));
    for (const f of ['空调账面毛利率', '空调目标毛利率', '空调调整系数']) {
      row.appendChild(el('td', 'num', f === '空调调整系数' ? fmtCoef(rec[f]) : fmtPct(rec[f])));
    }
    row.appendChild(el('td', null, rec['空调调整策略'] || ''));
    row.appendChild(el('td', 'num', fmtAmount(rec['非智屏空调毛利'])));
    row.appendChild(el('td', 'num', fmtAmount(rec['非智屏空调收入'])));
    row.appendChild(el('td', 'num', fmtPct(rec['非智屏空调毛利率'])));
    row.appendChild(el('td', null, rec['备注'] || ''));
  }
  wrap.appendChild(table);
}

// ── 下钻明细 ──────────────────────────────────────────────
async function openDetail(code) {
  const res = await safeApi('get_detail', code);
  if (!res.ok) return toast(res.error, true);
  detailRecords = res.records;
  document.getElementById('detail-title').textContent = '逐型号明细 — ' + code;
  renderDetail('');
  document.getElementById('detail-card').hidden = false;
  document.getElementById('detail-search').value = '';
}

function renderDetail(keyword) {
  const wrap = document.getElementById('detail-wrap');
  wrap.innerHTML = '';
  if (!detailRecords) return;
  const kw = keyword.toLowerCase();
  const rows = detailRecords.filter(r =>
    !kw || String(r['物料编码']).toLowerCase().includes(kw) || String(r['物料名称'] || '').toLowerCase().includes(kw));
  if (!rows.length) {
    wrap.appendChild(el('div', 'empty-hint', '无匹配记录'));
    return;
  }
  const table = el('table', 'data');
  const thead = table.createTHead();
  const tr = thead.insertRow();
  for (const h of ['物料编码', '物料名称', '产品线', '数量', '销售收入',
                   '目标毛利率', '目标成本', '净供价成本', '调整系数', '账面毛利', '账面毛利率']) {
    tr.appendChild(el('th', null, h));
  }
  const body = table.createTBody();
  for (const r of rows) {
    const row = body.insertRow();
    row.appendChild(el('td', null, r['物料编码']));
    row.appendChild(el('td', null, r['物料名称'] || ''));
    row.appendChild(el('td', null, r['产品线']));
    row.appendChild(el('td', 'num', fmtAmount(r['数量'])));
    row.appendChild(el('td', 'num', fmtAmount(r['销售收入'])));
    row.appendChild(el('td', 'num', fmtPct(r['目标毛利率'])));
    row.appendChild(el('td', 'num', fmtAmount(r['目标成本'])));
    row.appendChild(el('td', 'num', fmtAmount(r['净供价成本'])));
    row.appendChild(el('td', 'num', fmtCoef(r['调整系数'])));
    row.appendChild(el('td', 'num', fmtAmount(r['账面毛利'])));
    row.appendChild(el('td', 'num', fmtPct(r['账面毛利率'])));
    body.appendChild(row);
  }
  wrap.appendChild(table);
}

document.getElementById('detail-search').addEventListener('input', (e) => renderDetail(e.target.value));
document.getElementById('btn-close-detail').addEventListener('click', () => {
  document.getElementById('detail-card').hidden = true;
});

// ── 导出 ──────────────────────────────────────────────────
document.getElementById('btn-export').addEventListener('click', async () => {
  const res = await safeApi('export_excel', );
  if (!res.ok) return toast(res.error, true);
  if (!res.cancelled) toast('已导出：' + res.path);
});

// ── 启动 ──────────────────────────────────────────────────
(async function init() {
  try {
    await waitForBridge(8000);  // 等注入完成（竞态防护）
  } catch (e) {
    toast(String(e), true);
    return;
  }
  const res = await safeApi('get_state', );
  if (res.ok) {
    renderFiles(res.files);
    if (res.has_params) await refreshParams();
  }
})();
