'use strict';
// ============ 工具 ============
const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const enc = encodeURIComponent;
const N = v => (v === null || v === undefined || v === '' || isNaN(v)) ? '' : Number(v).toLocaleString('en-US', { maximumFractionDigits: 0 });
const M = v => (v === null || v === undefined || v === '' || isNaN(v)) ? '' : '$' + Number(v).toLocaleString('en-US', { maximumFractionDigits: 0 });
const P2 = v => (v === null || v === undefined || v === '' || isNaN(v)) ? '' : '$' + Number(v).toFixed(2);
const PCT = v => (v === null || v === undefined || isNaN(v)) ? '' : (v * 100).toFixed(1) + '%';
const lines = v => String(v || '').split('\n').map(s => s.trim()).filter(Boolean);
const DEC = ['保留', '边界', '剔除'];
const STEP_ORDER = ['import', 'merge', 'images', 'classify', 'review', 'export'];
const STEP_INFO = {
  import: { n: '导入数据', d: '把卖家精灵导出的竞品表（.xlsx）拖进来。会检查每个表的行数和必需列，缺列的表会被跳过。', out: [] },
  merge: { n: '汇总去重', d: '把本批所有表合并，按父ASIN去重：同一父体只留月销量最高的那条；同父体多个子体时校正父体销售额。可在下方查看「被删除的重复项」核对留下的是哪个。', out: ['01_'] },
  images: { n: '主图放置', d: '下载主图（所有品类共用缓存，下过的不再下载），生成嵌图版 / 公式版 Excel。失败的图片列在下方，重跑会自动补下。', out: ['02_'] },
  classify: { n: '规则筛选', d: '按「品类设置」里的规则逐条判定 保留 / 边界 / 剔除。这里显示的是纯规则判定，每条都标出命中的规则和关键词——判错了就去改规则或在下一步人工改判。', out: ['03_'] },
  review: { n: '人工核查', d: '看图核对，点按钮即改判，自动保存到本品类的「人工判定库」（以后所有批次遇到同一 ASIN 自动沿用）。核查完点「导出结果」。', out: [] },
  export: { n: '导出结果', d: '规则判定 + 人工判定库 → 最终结果。04 = 保留的商品（竞品分析用），05 = 剔除和边界明细。', out: ['04_', '05_'] },
};
const ST_TXT = { done: '已完成', stale: '需重跑', error: '出错', todo: '未运行', running: '运行中' };

async function api(url, opt = {}) {
  const o = { ...opt, headers: { ...(opt.headers || {}) } };
  if (o.json !== undefined) { o.body = JSON.stringify(o.json); o.headers['Content-Type'] = 'application/json'; delete o.json; }
  const r = await fetch(url, o);
  let d = null; try { d = await r.json(); } catch (e) { }
  if (!r.ok || (d && d.ok === false)) throw new Error((d && d.error) || `请求失败（${r.status}）`);
  return d;
}
let toastT;
function toast(msg, bad) { const t = $('#toast'); t.textContent = msg; t.className = 'on' + (bad ? ' bad' : ''); clearTimeout(toastT); toastT = setTimeout(() => t.className = '', bad ? 5000 : 2500); }
const fail = e => toast(e.message || String(e), true);
function imgTag(r, cls = 'th') {
  const src = r.img ? '/img/' + r.img : (r.u || '');
  return src ? `<img class="${cls}" loading="lazy" src="${esc(src)}" data-u="${esc(r.u || '')}" onerror="if(this.dataset.u&&this.src!==this.dataset.u){this.src=this.dataset.u}else{this.style.visibility='hidden'}">` : '';
}
function hl(title, hit) {
  const t = esc(title); if (!hit) return t;
  const h = esc(hit); const i = t.toLowerCase().indexOf(h.toLowerCase());
  return i < 0 ? t : t.slice(0, i) + '<mark>' + t.slice(i, i + h.length) + '</mark>' + t.slice(i + h.length);
}
const chip = (st, txt) => `<span class="chip ${st}">${esc(txt || ST_TXT[st] || st)}</span>`;
const dchip = d => `<span class="chip bg-${d}">${d}</span>`;
const amazon = a => `<a href="https://www.amazon.com/dp/${esc(a)}" target="_blank" title="在亚马逊打开">${esc(a)}</a>`;
function crumb(parts) { $('#crumb').innerHTML = parts.map(([t, h]) => h ? `<a href="${h}">${esc(t)}</a>` : esc(t)).join(' <span style="opacity:.6">/</span> '); }
const catUrl = (c, tab) => `#/c/${enc(c)}${tab ? '/' + tab : ''}`;
const batchUrl = (c, b, s) => `#/c/${enc(c)}/b/${enc(b)}${s ? '/' + s : ''}`;
const capi = (c) => `/api/cat/${enc(c)}`;
const bapi = (c, b) => `/api/cat/${enc(c)}/batch/${enc(b)}`;
async function openPath(what, cat, batch, name) { try { await api('/api/open', { method: 'POST', json: { what, cat, batch, name } }); } catch (e) { fail(e); } }

// ============ 表格组件 ============
function dataTable(el, rows, cols, { pageSize = 100, search = true, empty = '没有数据' } = {}) {
  let q = '', page = 0, sortK = null, sortD = 1;
  el.innerHTML = `${search ? `<div class="row" style="margin-bottom:8px"><input type="text" placeholder="搜索 ASIN / 标题 / 品牌…" style="width:320px"><span class="muted small cnt"></span></div>` : ''}
    <div class="twrap"><table class="t"><thead><tr>${cols.map((c, i) => `<th class="${c.num ? 'num' : ''}" data-i="${i}" style="${c.w ? 'width:' + c.w + 'px;' : ''}cursor:${c.sort === false ? 'default' : 'pointer'}">${esc(c.l)}</th>`).join('')}</tr></thead><tbody></tbody></table></div>
    <div class="pager"></div>`;
  const tb = $('tbody', el), pg = $('.pager', el), inp = $('input', el);
  function filtered() {
    let rs = rows;
    if (q) { const s = q.toLowerCase(); rs = rs.filter(r => Object.values(r).some(v => typeof v === 'string' && v.toLowerCase().includes(s))); }
    if (sortK !== null) { const c = cols[sortK]; const k = c.sk || c.k; rs = [...rs].sort((a, b) => { const x = a[k], y = b[k]; return (x === y ? 0 : (x === null || x === undefined || x === '') ? 1 : (y === null || y === undefined || y === '') ? -1 : (typeof x === 'number' && typeof y === 'number' ? x - y : String(x).localeCompare(String(y)))) * sortD; }); }
    return rs;
  }
  function draw() {
    const rs = filtered(); const np = Math.max(1, Math.ceil(rs.length / pageSize)); page = Math.min(page, np - 1);
    const part = rs.slice(page * pageSize, (page + 1) * pageSize);
    tb.innerHTML = part.length ? part.map(r => `<tr>${cols.map(c => `<td class="${c.num ? 'num' : ''}">${c.f ? c.f(r) : esc(r[c.k])}</td>`).join('')}</tr>`).join('') : `<tr><td colspan="${cols.length}" class="muted" style="text-align:center;padding:24px">${empty}</td></tr>`;
    pg.innerHTML = `共 ${rs.length} 行 ${np > 1 ? `<button class="sm" ${page ? '' : 'disabled'} data-p="-1">上一页</button> 第 ${page + 1}/${np} 页 <button class="sm" ${page < np - 1 ? '' : 'disabled'} data-p="1">下一页</button>` : ''}`;
  }
  pg.addEventListener('click', e => { const p = e.target.dataset.p; if (p) { page += +p; draw(); } });
  if (inp) inp.addEventListener('input', () => { q = inp.value.trim(); page = 0; draw(); });
  $('thead', el).addEventListener('click', e => { const th = e.target.closest('th'); if (!th) return; const i = +th.dataset.i; if (cols[i].sort === false) return; sortD = sortK === i ? -sortD : (cols[i].num ? -1 : 1); sortK = i; draw(); });
  draw();
}
const COL = {
  img: { l: '主图', f: r => imgTag(r), sort: false, w: 60 },
  a: { l: 'ASIN', k: 'a', f: r => amazon(r.a) },
  p: { l: '父ASIN', k: 'p' },
  b: { l: '品牌', k: 'b' },
  t: { l: '商品标题', k: 't', f: r => `<div style="max-width:520px">${esc(r.t)}</div>` },
  s: { l: '月销量', k: 's', num: true, f: r => N(r.s) },
  rev: { l: '月销售额', k: 'rev', num: true, f: r => M(r.rev) },
  pr: { l: '价格', k: 'pr', num: true, f: r => P2(r.pr) },
  sub: { l: '小类目', k: 'sub' },
  src: { l: '来源文件', k: 'src' },
  kids: { l: '同父体子体数', k: 'kids', num: true },
};

// ============ 卡片组件 ============
function cardsView(el, rows, { mode = 'view', onSet, pageSize = 60, groupBy } = {}) {
  // mode: view(只看) / review(可改判)
  const groups = new Map();
  for (const r of rows) { const k = groupBy ? groupBy(r) : ''; if (!groups.has(k)) groups.set(k, []); groups.get(k).push(r); }
  el.innerHTML = '';
  if (!rows.length) { el.innerHTML = '<div class="muted" style="padding:30px;text-align:center">没有符合条件的商品</div>'; return; }
  for (const [k, rs] of groups) {
    const sec = document.createElement('div');
    if (groupBy) sec.innerHTML = `<div class="ghead">${k}<span class="cnt">${rs.length} 条</span></div>`;
    const grid = document.createElement('div'); grid.className = 'cards'; sec.appendChild(grid);
    let shown = 0;
    const more = document.createElement('button'); more.className = 'sm'; more.style.margin = '10px 0';
    const draw = () => {
      grid.insertAdjacentHTML('beforeend', rs.slice(shown, shown + pageSize).map(r => card(r, mode)).join(''));
      shown = Math.min(rs.length, shown + pageSize);
      more.style.display = shown < rs.length ? '' : 'none'; more.textContent = `显示更多（还有 ${rs.length - shown} 条）`;
    };
    more.onclick = draw; sec.appendChild(more); draw(); el.appendChild(sec);
  }
  if (mode === 'review') el.onclick = e => {
    const btn = e.target.closest('[data-set]'); if (!btn) return;
    const c = btn.closest('.card'); onSet && onSet(c.dataset.a, btn.dataset.set === '' ? null : btn.dataset.set, c);
  };
}
function card(r, mode) {
  const cur = r.lib || r.d0; const changed = r.lib && r.lib !== r.d0;
  const meta = [r.b, r.s !== null && r.s !== undefined && r.s !== '' ? `月销 ${N(r.s)}` : '', P2(r.pr)].filter(Boolean).join(' · ');
  const why = `<div class="why">${r.trial ? '' : `规则：<b class="d-${r.d0}">${esc(r.d0 || '')}</b> · ${esc(r.why0 || '')}${r.hit ? ` · 命中「${esc(r.hit)}」` : ''}`}</div>`;
  const lib = r.lib ? `<div class="why" style="color:#7030a0">人工：<b>${esc(r.lib)}</b> <span class="muted">${esc(r.libnote || '')}</span> <a data-set="" title="删除人工判定，恢复规则判定">撤销</a></div>` : '';
  const seg = mode === 'review' ? `<div class="seg">${DEC.map((d, i) => `<button data-set="${d}" class="${['k', 'b', 'd'][i]} ${cur === d ? 'on' : ''}">${d}</button>`).join('')}</div>` : '';
  return `<div class="card ${changed ? 'ch' : ''}" data-a="${esc(r.a)}">
    <div class="im">${imgTag(r, '')}<span class="badge">${dchip(cur)}</span></div>
    <div class="bd"><div class="row" style="gap:6px">${amazon(r.a)}<span class="muted small">${esc(r.sub || '').slice(0, 30)}</span></div>
      <div class="tt" title="${esc(r.t)}">${hl(r.t, r.hit)}</div><div class="meta">${esc(meta)}</div>${why}${mode === 'review' ? lib : ''}</div>${seg}</div>`;
}

// ============ 后台任务 ============
let JOB = { id: null, since: 0, timer: null, running: false, cur: '', title: '' };
async function pollJob() {
  clearTimeout(JOB.timer);
  let j; try { j = await api('/api/job?since=' + JOB.since); } catch (e) { JOB.timer = setTimeout(pollJob, 2000); return; }
  if (!j) { $('#jobpill').classList.remove('on'); return; }
  if (j.id !== JOB.id) { JOB.id = j.id; JOB.since = 0; $('#jlog').textContent = ''; return pollJob(); }
  if (j.lines.length) { const pre = $('#jlog'); const atEnd = pre.scrollTop + pre.clientHeight >= pre.scrollHeight - 20; pre.textContent += j.lines.join('\n') + '\n'; if (atEnd) pre.scrollTop = pre.scrollHeight; }
  JOB.since = j.n; JOB.cur = j.cur; JOB.title = j.title;
  $('#jtitle').textContent = j.title;
  $('#jstat').textContent = j.status === 'running' ? `${j.done}/${j.total} · ${j.elapsed}s` : j.status === 'done' ? `✓ 完成 · ${j.elapsed}s` : '✗ 出错';
  $('#jbar').style.width = (j.total ? (j.done / j.total * 100) : 0) + '%';
  const pill = $('#jobpill');
  pill.classList.add('on'); pill.textContent = j.status === 'running' ? `⏳ ${j.cur || j.title}` : j.status === 'done' ? '✓ 任务完成' : '✗ 任务出错';
  const was = JOB.running; JOB.running = j.status === 'running';
  if (JOB.running) JOB.timer = setTimeout(pollJob, 1000);
  else if (was) { toast(j.status === 'done' ? `完成：${j.title}` : `出错：${j.error}`, j.status !== 'done'); if (!location.hash.includes('/settings')) render(); }
}
function watchJob() { $('#drawer').classList.add('on'); $('#drawer').classList.remove('min'); $('#jmin').textContent = '收起'; JOB.running = true; pollJob(); }
$('#jobpill').onclick = () => { $('#drawer').classList.add('on'); };
$('#jclose').onclick = () => $('#drawer').classList.remove('on');
$('#jmin').onclick = () => { const d = $('#drawer'); d.classList.toggle('min'); $('#jmin').textContent = d.classList.contains('min') ? '展开' : '收起'; };
async function runJob(url, json) {
  try { const r = await api(url, { method: 'POST', json }); if (r.job) watchJob(); else toast(r.msg || '没有需要运行的'); }
  catch (e) { fail(e); }
}

// ============ 路由 ============
window.addEventListener('hashchange', render);
async function render() {
  const p = location.hash.replace(/^#\/?/, '').split('/').filter(Boolean).map(decodeURIComponent);
  const app = $('#app');
  try {
    if (!p.length) return await viewHome(app);
    if (p[0] === 'c' && p[2] === 'b') return await viewBatch(app, p[1], p[3], p[4]);
    if (p[0] === 'c') return await viewCat(app, p[1], p[2] || 'batches');
    location.hash = '#/';
  } catch (e) { app.innerHTML = `<div class="err">${esc(e.message)}</div>`; }
}

// ============ 首页 ============
async function viewHome(app) {
  crumb([]);
  const cats = await api('/api/cats');
  app.innerHTML = `<h1>品类</h1><p class="muted">每个品类有自己的筛选规则、人工判定库、批次和分析报告。</p>
    <div class="grid cards3">${cats.map(c => `<div class="panel catcard" data-c="${esc(c.name)}"><div class="nm">${esc(c.name)}</div>
      <div class="muted" style="margin:4px 0 10px">${esc(c.desc || '（无描述）')}</div>
      <span class="tag">${c.batches} 个批次</span><span class="tag">${c.rules} 条规则</span>${c.brands.length ? `<span class="tag">重点品牌：${esc(c.brands.join(' / '))}</span>` : ''}</div>`).join('')}</div>
    <div class="panel" style="max-width:720px"><h2>新建品类</h2>
      <div class="row"><input type="text" id="nc_name" placeholder="品类名称，如 窗帘灯" style="width:180px">
      <input type="text" id="nc_desc" placeholder="目标商品描述（可选）" style="flex:1;min-width:200px">
      <select id="nc_from"><option value="">从空白开始</option>${cats.map(c => `<option value="${esc(c.name)}">复制「${esc(c.name)}」的配置</option>`).join('')}</select>
      <button class="primary" id="nc_go">创建</button></div>
      <p class="muted small">建议先复制一个已有品类，再到「品类设置」里改关键词；从空白开始需要自己添加规则。</p></div>`;
  $$('.catcard').forEach(el => el.onclick = () => location.hash = catUrl(el.dataset.c));
  $('#nc_go').onclick = async () => {
    try { const r = await api('/api/cats', { method: 'POST', json: { name: $('#nc_name').value, desc: $('#nc_desc').value, copy_from: $('#nc_from').value } }); location.hash = catUrl(r.name, 'settings'); } catch (e) { fail(e); }
  };
}

// ============ 品类页 ============
async function viewCat(app, cat, tab) {
  const info = await api(capi(cat));
  crumb([[cat, catUrl(cat)]]);
  const tabs = [['batches', '批次'], ['analysis', '竞品分析'], ['compare', '批次对比'], ['settings', '品类设置'], ['lib', `人工判定库（${info.lib}）`]];
  app.innerHTML = `<div class="row"><div><h1>${esc(cat)}</h1><div class="muted">${esc(info.config.描述 || '')}</div></div></div>
    <div class="tabs">${tabs.map(([k, t]) => `<a href="${catUrl(cat, k)}" class="${k === tab ? 'on' : ''}">${t}</a>`).join('')}</div><div id="tab"></div>`;
  const el = $('#tab');
  if (tab === 'batches') return tabBatches(el, cat, info);
  if (tab === 'analysis') return tabAnalysis(el, cat, info);
  if (tab === 'compare') return tabCompare(el, cat, info);
  if (tab === 'settings') return tabSettings(el, cat, info);
  if (tab === 'lib') return tabLib(el, cat);
}

function tabBatches(el, cat, info) {
  const bs = info.batches;
  const anyStale = bs.some(b => ['merge', 'images', 'classify', 'export'].some(s => b.steps[s] !== 'done') && b.files);
  el.innerHTML = `<div class="panel"><div class="row">
      <input type="text" id="nb" placeholder="新批次名称，如 2025-04" style="width:220px"><button class="primary" id="nbgo">新建批次</button>
      <span class="sp"></span>
      <button id="sync" ${anyStale ? '' : 'disabled'} title="规则或人工判定库改动后，把所有批次需要重跑的步骤一次跑完">⟳ 同步所有批次${anyStale ? '（有需重跑的）' : '（都是最新）'}</button></div>
      <p class="muted small" style="margin:8px 0 0">批次名建议用月份（如 2025-04），竞品分析按批次名排序做月度对比。</p></div>
    <div class="panel" style="padding:0"><table class="t"><thead><tr><th>批次</th><th class="num">原始表</th><th class="num">原始行</th><th class="num">去重后</th><th class="num">最终保留</th>
      <th>汇总 · 主图 · 筛选 · 导出</th><th>最近运行</th><th></th></tr></thead><tbody>
      ${bs.length ? bs.map(b => `<tr><td><a href="${batchUrl(cat, b.name)}"><b>${esc(b.name)}</b></a></td><td class="num">${b.files}</td><td class="num">${N(b.raw)}</td><td class="num">${N(b.kept)}</td>
        <td class="num"><b>${N(b.final)}</b></td><td><span class="dots">${['merge', 'images', 'classify', 'export'].map(s => `<i class="dot ${b.steps[s]}" title="${STEP_INFO[s].n}：${ST_TXT[b.steps[s]]}"></i>`).join('')}</span>
        ${['merge', 'images', 'classify', 'export'].some(s => b.steps[s] === 'stale') ? chip('stale') : ''}</td><td class="muted small">${esc(b.time || '')}</td>
        <td><a href="${batchUrl(cat, b.name)}">进入 →</a></td></tr>`).join('') : `<tr><td colspan="8" class="muted" style="padding:28px;text-align:center">还没有批次，先在上面新建一个</td></tr>`}
      </tbody></table></div>
    <p class="muted small">圆点：<i class="dot done"></i> 已完成 <i class="dot stale"></i> 需重跑（数据/规则/判定库有变化） <i class="dot error"></i> 出错 <i class="dot todo"></i> 未运行</p>`;
  $('#nbgo').onclick = async () => { try { const r = await api(capi(cat) + '/batches', { method: 'POST', json: { name: $('#nb').value } }); location.hash = batchUrl(cat, r.name, 'import'); } catch (e) { fail(e); } };
  $('#sync').onclick = () => runJob(capi(cat) + '/sync', {});
}

async function tabLib(el, cat) {
  const items = await api(capi(cat) + '/libitems');
  el.innerHTML = `<div class="desc">人工判定库：核查时的改判都存在这里，所有批次遇到同一 ASIN 都会沿用（优先于规则）。撤销后该 ASIN 恢复按规则判定，相关批次会提示「需重跑」导出。</div><div id="lt"></div>`;
  dataTable($('#lt'), items, [{ l: 'ASIN', k: 'a', f: r => amazon(r.a) }, { l: '判定', k: '判定', f: r => dchip(r.判定) }, { l: '备注', k: '备注' }, { l: '批次', k: '批次' }, { l: '时间', k: '时间' },
    { l: '', sort: false, f: r => `<button class="sm danger" data-undo="${esc(r.a)}">撤销</button>` }], { pageSize: 50 });
  el.onclick = async e => { const a = e.target.dataset.undo; if (!a) return; if (!confirm(`撤销 ${a} 的人工判定？`)) return; try { await api(capi(cat) + '/lib', { method: 'POST', json: { asin: a, decision: null } }); toast('已撤销'); render(); } catch (er) { fail(er); } };
}

// ============ 批次页 ============
async function viewBatch(app, cat, b, step) {
  const info = await api(bapi(cat, b));
  const st = info.status;
  for (const s of STEP_ORDER) if (JOB.running && JOB.cur === `${b} · ${STEP_INFO[s].n}`) st[s].status = 'running';
  if (!step) step = STEP_ORDER.find(s => s !== 'review' && st[s].status !== 'done') || 'export';
  crumb([[cat, catUrl(cat)], [b, batchUrl(cat, b)]]);
  const m = st.merge.stats, c = st.classify.stats, x = st.export.stats;
  const todo = ['merge', 'images', 'classify', 'export'].filter(s => st[s].status !== 'done');
  app.innerHTML = `<div class="panel"><div class="row"><div><h1>${esc(b)}</h1><div class="muted small">品类：${esc(cat)}</div></div><span class="sp"></span>
      <button id="runall" class="primary" ${todo.length && st.import.status === 'done' ? '' : 'disabled'}>▶ 运行未完成的步骤${todo.length ? `（${todo.map(s => STEP_INFO[s].n).join('→')}）` : ''}</button>
      <button id="openb">打开批次文件夹</button></div>
    <div class="funnel" style="margin-top:12px">
      <div class="f"><div class="v">${st.import.stats.files || 0}</div><div class="l">原始表</div></div><span class="arrow">›</span>
      <div class="f"><div class="v">${N(m.raw) || '—'}</div><div class="l">原始行</div></div><span class="arrow">›</span>
      <div class="f"><div class="v">${N(m.kept) || '—'}</div><div class="l">去重后</div></div><span class="arrow">›</span>
      <div class="f"><div class="v"><span class="d-保留">${N(c.保留) || '—'}</span> <span class="small d-边界">/${N(c.边界) || '—'}</span> <span class="small d-剔除">/${N(c.剔除) || '—'}</span></div><div class="l">规则：保留 / 边界 / 剔除</div></div><span class="arrow">›</span>
      <div class="f"><div class="v">${x.overrides !== undefined ? `<span class="d-保留">+${x.plus}</span> <span class="d-剔除">−${x.minus}</span>` : '—'}</div><div class="l">人工改判（改为保留 / 从保留去掉）</div></div><span class="arrow">›</span>
      <div class="f"><div class="v" style="color:var(--accent)">${N(x.keep) || '—'}</div><div class="l">最终保留</div></div></div></div>
    <div class="layout"><div class="stepper">${STEP_ORDER.map((s, i) => `<div class="step ${s === step ? 'on' : ''}" data-s="${s}">
        <span class="no ${st[s].status}">${st[s].status === 'done' ? '✓' : i + 1}</span><div><div class="nm">${STEP_INFO[s].n}</div><div class="st">${ST_TXT[st[s].status]}${st[s].time ? ' · ' + st[s].time.slice(5, 16) : ''}</div></div></div>`).join('')}</div>
      <div id="sp"></div></div>`;
  $$('.step').forEach(e => e.onclick = () => location.hash = batchUrl(cat, b, e.dataset.s));
  const S4 = ['merge', 'images', 'classify', 'export'];
  $('#runall').onclick = () => runJob(bapi(cat, b) + '/run', { steps: S4.slice(S4.indexOf(todo[0])) });
  $('#openb').onclick = () => openPath('batch', cat, b);
  await stepPanel($('#sp'), cat, b, step, info);
}

async function stepPanel(el, cat, b, step, info) {
  const st = info.status[step]; const S = STEP_INFO[step];
  const runnable = ['merge', 'images', 'classify', 'export'].includes(step);
  const after = runnable ? ['merge', 'images', 'classify', 'export'].slice(['merge', 'images', 'classify', 'export'].indexOf(step)) : [];
  const outs = info.outputs.filter(o => S.out.some(p => o.startsWith(p)));
  el.innerHTML = `<div class="panel"><div class="row"><h2 style="margin:0">${S.n}</h2>${chip(st.status)}
      ${st.seconds !== undefined && st.seconds !== null ? `<span class="muted small">用时 ${st.seconds}s</span>` : ''}<span class="sp"></span>
      ${runnable ? `<button class="primary" id="run1">▶ 运行此步</button>${after.length > 1 ? `<button id="runrest">运行此步及之后（${after.length} 步）</button>` : ''}` : ''}
      ${step === 'review' ? `<button class="primary" id="toexp">核查完成 → 导出结果</button>` : ''}</div>
    <div class="desc" style="margin-top:12px">${S.d}</div>
    ${st.status === 'stale' ? `<div class="warn">上游数据、品类规则或人工判定库有变化，这一步的结果已过期，请重新运行。</div>` : ''}
    ${st.status === 'error' ? `<div class="err">上次运行出错：${esc(st.error || '')}</div>` : ''}
    <div id="body"></div>
    ${outs.length ? `<h3>输出文件</h3><table class="t" style="max-width:760px">${outs.map(o => `<tr><td>${esc(o)}</td><td style="width:220px"><a href="${bapi(cat, b)}/out/${enc(o)}">下载</a> · <a data-open="${esc(o)}">用 Excel/浏览器打开</a></td></tr>`).join('')}</table>
      <p class="small muted">打开 Excel 后如需重跑此步，请先关闭该文件。<a id="openout">打开 output 文件夹</a></p>` : ''}
    ${info.logs[step] ? `<details id="logd"><summary>运行日志（上次）</summary><div class="logbox" id="logbox">加载中…</div></details>` : ''}</div>`;
  if ($('#run1')) $('#run1').onclick = () => runJob(bapi(cat, b) + '/run', { steps: [step] });
  if ($('#runrest')) $('#runrest').onclick = () => runJob(bapi(cat, b) + '/run', { steps: after });
  if ($('#toexp')) $('#toexp').onclick = () => { location.hash = batchUrl(cat, b, 'export'); setTimeout(() => runJob(bapi(cat, b) + '/run', { steps: ['export'] }), 300); };
  $$('[data-open]', el).forEach(a => a.onclick = () => openPath('out', cat, b, a.dataset.open));
  if ($('#openout')) $('#openout').onclick = () => openPath('out', cat, b);
  if ($('#logd')) $('#logd').addEventListener('toggle', async () => { const r = await api(`${bapi(cat, b)}/log/${step}`); $('#logbox').textContent = r.text || '（无）'; }, { once: true });
  const body = $('#body');
  try { await ({ import: bodyImport, merge: bodyMerge, images: bodyImages, classify: bodyClassify, review: bodyReview, export: bodyExport })[step](body, cat, b, info); }
  catch (e) { body.innerHTML = `<div class="err">${esc(e.message)}</div>`; }
}

async function bodyImport(el, cat, b) {
  el.innerHTML = `<label class="drop" id="dz"><input type="file" id="fi" multiple accept=".xlsx" style="display:none">
      <div style="font-size:16px">把卖家精灵导出的 .xlsx 拖到这里，或 <a>点击选择文件</a></div><div class="small">同名文件会覆盖；可以分多次添加</div></label>
    <div class="row" style="margin:10px 0"><button id="openraw">打开原始表文件夹</button><span class="muted small">也可以直接把文件复制进这个文件夹，然后刷新本页。</span></div><div id="ft">读取中…</div>`;
  const draw = files => {
    $('#ft').innerHTML = files.length ? `<table class="t"><thead><tr><th>文件</th><th class="num">行数</th><th>修改时间</th><th>检查</th><th></th></tr></thead><tbody>
      ${files.map(f => `<tr><td>${esc(f.name)}${f.sheets && f.sheets.length > 1 ? `<div class="small muted">含 ${f.sheets.length} 个数据 sheet：${esc(f.sheets.join('、'))}</div>` : ''}</td><td class="num">${N(f.rows)}</td><td class="muted">${esc(f.mtime)}</td>
        <td>${f.ok ? chip('done', '✓ 可用') : chip('error', f.err ? '读取失败' : '缺少列：' + f.missing.join('、'))}</td>
        <td><button class="sm danger" data-del="${esc(f.name)}">移除</button></td></tr>`).join('')}</tbody>
      <tfoot><tr><td><b>合计</b></td><td class="num"><b>${N(files.reduce((s, f) => s + (f.ok ? f.rows : 0), 0))}</b></td><td colspan="3" class="muted small">缺列的表会在汇总时跳过</td></tr></tfoot></table>`
      : '<div class="muted" style="padding:16px">还没有文件</div>';
  };
  draw(await api(bapi(cat, b) + '/files'));
  const up = async fl => {
    const fd = new FormData(); [...fl].forEach(f => fd.append('files', f));
    toast('上传中…');
    try { const r = await api(bapi(cat, b) + '/upload', { method: 'POST', body: fd }); toast(`已添加 ${r.n} 个文件`); render(); } catch (e) { fail(e); }
  };
  const dz = $('#dz');
  $('#fi').onchange = e => up(e.target.files);
  dz.ondragover = e => { e.preventDefault(); dz.classList.add('over'); };
  dz.ondragleave = () => dz.classList.remove('over');
  dz.ondrop = e => { e.preventDefault(); dz.classList.remove('over'); up(e.dataTransfer.files); };
  $('#openraw').onclick = () => openPath('raw', cat, b);
  $('#ft').onclick = async e => { const n = e.target.dataset.del; if (!n || !confirm(`移除 ${n}？（会移到批次里的「已移除的原始表」文件夹，不会删除）`)) return; try { await api(`${bapi(cat, b)}/file/${enc(n)}`, { method: 'DELETE' }); render(); } catch (er) { fail(er); } };
}

async function bodyMerge(el, cat, b) {
  const d = await api(bapi(cat, b) + '/view/merge');
  if (!d.kept_rows) { el.innerHTML = '<div class="muted">还没有运行。</div>'; return; }
  el.innerHTML = `<div class="stats"><div class="stat"><div class="v">${N(d.raw)}</div><div class="l">原始合计行数</div></div>
      <div class="stat"><div class="v">${N(d.kept)}</div><div class="l">去重后</div></div><div class="stat"><div class="v">${N(d.dropped)}</div><div class="l">删除的重复行</div></div></div>
    <h3>各文件</h3><table class="t" style="max-width:760px"><thead><tr><th>文件</th><th class="num">读入行数</th><th>状态</th></tr></thead><tbody>
      ${d.files.map(f => `<tr><td>${esc(f.name)}</td><td class="num">${N(f.rows)}</td><td>${f.skipped ? chip('error', '已跳过：缺 ' + f.missing.join('、')) : chip('done', '已汇总')}</td></tr>`).join('')}</tbody></table>
    <div class="tabs" style="margin-top:18px"><a class="on" data-t="k">去重后（${N(d.kept)}）</a><a data-t="d">被删除的重复项（${N(d.dropped)}）</a></div><div id="mt"></div>`;
  const show = t => {
    $$('.tabs a[data-t]', el).forEach(a => a.classList.toggle('on', a.dataset.t === t));
    if (t === 'k') dataTable($('#mt'), d.kept_rows, [COL.img, COL.a, COL.p, COL.b, COL.t, COL.s, COL.rev, COL.pr, COL.kids, COL.src]);
    else dataTable($('#mt'), d.dropped_rows, [COL.img, COL.a, COL.p, { l: '同父体保留的ASIN', k: 'keep_a', f: r => `<b>${esc(r.keep_a)}</b>` }, { l: '保留者月销量', k: 'keep_s', num: true, f: r => N(r.keep_s) }, COL.s, { l: '子体销量', k: 'cs', num: true, f: r => N(r.cs) }, COL.t, COL.src]);
  };
  $$('.tabs a[data-t]', el).forEach(a => a.onclick = () => show(a.dataset.t)); show('k');
}

async function bodyImages(el, cat, b) {
  const d = await api(bapi(cat, b) + '/view/images');
  if (d.total === undefined) { el.innerHTML = '<div class="muted">还没有运行。</div>'; return; }
  const m = await api(bapi(cat, b) + '/view/merge');
  el.innerHTML = `<div class="stats"><div class="stat"><div class="v">${N(d.total)}</div><div class="l">主图总数</div></div>
      <div class="stat"><div class="v">${N(d.cached)}</div><div class="l">缓存已有</div></div><div class="stat"><div class="v">${N(d.downloaded)}</div><div class="l">本次下载</div></div>
      <div class="stat"><div class="v" style="color:${d.fails.length ? 'var(--drop)' : 'var(--keep)'}">${N(d.fails.length)}</div><div class="l">失败</div></div></div>
    ${d.fails.length ? `<h3>下载失败（重跑此步会自动补下）</h3><div id="ff"></div>` : ''}
    <h3>抽查（按月销量前 48）</h3><div class="cards" id="sample"></div>`;
  if (d.fails.length) dataTable($('#ff'), d.fails, [{ l: 'ASIN', k: 'ASIN', f: r => amazon(r.ASIN) }, { l: '图片链接', k: '商品主图', f: r => r.商品主图 ? `<a href="${esc(r.商品主图)}" target="_blank">${esc(r.商品主图).slice(0, 70)}</a>` : '（无链接）' }, { l: '错误', k: '错误' }], { search: false });
  const top = [...(m.kept_rows || [])].sort((x, y) => (+y.s || 0) - (+x.s || 0)).slice(0, 48);
  $('#sample').innerHTML = top.map(r => `<div class="card"><div class="im" style="height:120px">${imgTag(r, '')}</div><div class="bd"><div>${amazon(r.a)}</div><div class="tt">${esc(r.t)}</div></div></div>`).join('');
}

async function bodyClassify(el, cat, b) {
  const d = await api(bapi(cat, b) + '/view/classify');
  if (!d.rows) { el.innerHTML = '<div class="muted">还没有运行。</div>'; return; }
  const rows = d.rows; const cnt = {}; const byR = {};
  for (const r of rows) { cnt[r.d0] = (cnt[r.d0] || 0) + 1; const k = r.d0 + '|' + r.why0; byR[k] = (byR[k] || 0) + 1; }
  const reasons = Object.entries(byR).map(([k, n]) => ({ d: k.split('|')[0], why: k.split('|').slice(1).join('|'), n })).sort((x, y) => DEC.indexOf(x.d) - DEC.indexOf(y.d) || y.n - x.n);
  el.innerHTML = `<div class="stats">${DEC.map(x => `<div class="stat bg-${x}"><div class="v">${N(cnt[x] || 0)}</div><div class="l">规则判定 ${x}</div></div>`).join('')}</div>
    <div style="display:grid;grid-template-columns:330px 1fr;gap:16px;align-items:start">
      <div><h3 style="margin-top:0">按原因（点击查看）</h3><div class="twrap" style="max-height:900px"><table class="t" id="rt"><tbody>
        <tr data-k=""><td colspan="2"><b>全部</b></td><td class="num">${N(rows.length)}</td></tr>
        ${reasons.map(r => `<tr data-k="${esc(r.d + '|' + r.why)}" style="cursor:pointer"><td>${dchip(r.d)}</td><td>${esc(r.why)}</td><td class="num">${N(r.n)}</td></tr>`).join('')}</tbody></table></div></div>
      <div><div class="row" style="margin-bottom:10px"><input type="text" id="cq" placeholder="搜索 ASIN / 标题 / 品牌 / 命中词…" style="width:340px"><span class="muted small" id="cinfo"></span></div><div id="cc"></div></div></div>`;
  let key = '', q = '';
  const draw = () => {
    let rs = rows;
    if (key) rs = rs.filter(r => r.d0 + '|' + r.why0 === key);
    if (q) { const s = q.toLowerCase(); rs = rs.filter(r => (r.a + ' ' + r.t + ' ' + r.b + ' ' + (r.hit || '')).toLowerCase().includes(s)); }
    rs = [...rs].sort((x, y) => (+y.s || 0) - (+x.s || 0));
    $('#cinfo').textContent = `${rs.length} 条（按月销量排序）`;
    $$('#rt tr').forEach(tr => tr.style.background = tr.dataset.k === key ? '#eef4ff' : '');
    cardsView($('#cc'), rs, { mode: 'view' });
  };
  $('#rt').onclick = e => { const tr = e.target.closest('tr'); if (tr) { key = tr.dataset.k; draw(); } };
  $('#cq').oninput = e => { q = e.target.value.trim(); draw(); };
  draw();
}

async function bodyReview(el, cat, b) {
  const [d, ci] = await Promise.all([api(bapi(cat, b) + '/review'), api(capi(cat))]);
  const rows = d.rows;
  el.innerHTML = `${ci.refs.length ? `<details open><summary>参考图（在「品类设置」里管理）</summary><div class="refs">${ci.refs.map(n => `<div class="r"><img src="${capi(cat)}/ref/${enc(n)}">${esc(n.split('_')[0])}</div>`).join('')}</div></details>` : ''}
    <div class="toolbar"><input type="text" id="rq" placeholder="搜索 ASIN / 标题 / 品牌…" style="width:280px">
      <span class="filters" id="rf">${[['all', '全部'], ['保留', '保留'], ['边界', '边界'], ['剔除', '剔除'], ['lib', '已人工判定'], ['diff', '人工≠规则']].map(([k, t], i) => `<button class="sm ${i ? '' : 'on'}" data-f="${k}">${t}</button>`).join(' ')}</span>
      <span class="sp"></span><span id="rcount" class="small"></span></div><div id="rc"></div>`;
  let f = 'all', q = '';
  const cur = r => r.lib || r.d0;
  const counts = () => {
    const c = { 保留: 0, 边界: 0, 剔除: 0 }; let diff = 0;
    rows.forEach(r => { c[cur(r)]++; if (r.lib && r.lib !== r.d0) diff++; });
    $('#rcount').innerHTML = `当前：<b class="d-保留">保留 ${c.保留}</b> · <b class="d-边界">边界 ${c.边界}</b> · <b class="d-剔除">剔除 ${c.剔除}</b> · 人工改判 <b style="color:#7030a0">${diff}</b>`;
  };
  const draw = () => {
    let rs = rows;
    if (DEC.includes(f)) rs = rs.filter(r => cur(r) === f);
    if (f === 'lib') rs = rs.filter(r => r.lib); if (f === 'diff') rs = rs.filter(r => r.lib && r.lib !== r.d0);
    if (q) { const s = q.toLowerCase(); rs = rs.filter(r => (r.a + ' ' + r.t + ' ' + r.b).toLowerCase().includes(s)); }
    rs = [...rs].sort((x, y) => DEC.indexOf(cur(x)) - DEC.indexOf(cur(y)) || String(x.why0).localeCompare(String(y.why0)) || (+y.s || 0) - (+x.s || 0));
    cardsView($('#rc'), rs, { mode: 'review', groupBy: r => `<span class="chip bg-${cur(r)}">${cur(r)}</span> ${esc(r.lib && r.lib !== r.d0 ? '人工改判' : r.why0)}`, onSet });
    counts();
  };
  async function onSet(a, dec, cardEl) {
    const r = rows.find(x => x.a === a); const prev = r.lib;
    r.lib = dec; r.libnote = dec ? `${b} 刚刚` : '';
    cardEl.outerHTML = card(r, 'review'); counts();
    try { await api(capi(cat) + '/lib', { method: 'POST', json: { asin: a, parent: r.p || '', decision: dec, batch: b } }); }
    catch (e) { r.lib = prev; fail(e); draw(); }
  }
  $('#rf').onclick = e => { const k = e.target.dataset.f; if (!k) return; f = k; $$('#rf button').forEach(x => x.classList.toggle('on', x.dataset.f === k)); draw(); };
  $('#rq').oninput = e => { q = e.target.value.trim(); draw(); };
  draw();
}

async function bodyExport(el, cat, b) {
  const d = await api(bapi(cat, b) + '/view/export');
  if (!d.keep) { el.innerHTML = '<div class="muted">还没有运行。</div>'; return; }
  el.innerHTML = `<h3>人工改判（${d.overrides.length}）</h3><div id="ov"></div><h3>最终保留（${d.keep.length}，按月销量）</h3><div id="kp"></div>`;
  dataTable($('#ov'), d.overrides, [COL.img, COL.a, COL.b, COL.t, COL.s, { l: '规则判定', k: 'd0', f: r => `${dchip(r.d0)} <span class="small muted">${esc(r.why0)}</span>` }, { l: '→ 最终', k: 'd', f: r => dchip(r.d) }, { l: '改判来源', k: 'lb', f: r => esc(r.lb) }], { search: false, empty: '没有人工改判' });
  dataTable($('#kp'), d.keep, [COL.img, COL.a, COL.b, COL.t, COL.s, COL.rev, COL.pr, COL.kids, { l: '判定依据', k: 'why', f: r => `<span class="small">${esc(r.why)}</span>` }]);
}

// ============ 竞品分析 ============
async function tabAnalysis(el, cat, info) {
  const reps = await api(capi(cat) + '/reports');
  const bs = info.batches;
  el.innerHTML = `<div class="panel"><h2>生成竞品分析报告</h2>
      <div class="desc">选择要对比的批次（按批次名排序作为月份顺序）。用的是各批次「导出结果」里的 04 最终结果；品牌分组和价格段在「品类设置 → 分析设置」里改。</div>
      <div class="row" id="bsel">${bs.map(b => { const okk = b.steps.export !== 'todo'; return `<label class="chk" style="border:1px solid var(--line);border-radius:7px;padding:6px 10px;background:#fff">
        <input type="checkbox" value="${esc(b.name)}" ${okk ? 'checked' : 'disabled'}> ${esc(b.name)} ${b.steps.export === 'done' ? '' : b.steps.export === 'stale' ? chip('stale') : chip('todo', '未导出')}</label>`; }).join('')}</div>
      ${bs.some(b => b.steps.export === 'stale') ? '<div class="warn" style="margin-top:10px">有批次的导出结果已过期（规则或判定库改过），建议先到「批次」页点「同步所有批次」。</div>' : ''}
      <div class="row" style="margin-top:12px"><button class="primary" id="gen">生成分析报告</button><button id="openrep">打开分析文件夹</button></div></div>
    <div class="panel"><h2>已生成的报告</h2>${reps.length ? `<table class="t"><thead><tr><th>文件</th><th>生成时间</th><th>批次</th><th></th></tr></thead><tbody>
      ${reps.map((r, i) => `<tr><td><b>${esc(r.name)}</b></td><td class="muted">${esc(r.time)}</td><td class="small">${esc((r.summary && r.summary.batches || []).join('、'))}</td>
        <td><a href="${capi(cat)}/report/${enc(r.name)}">下载</a> · <a data-open="${esc(r.name)}">用 Excel 打开</a>${r.summary ? ` · <a data-pv="${i}">预览</a>` : ''}</td></tr>`).join('')}</tbody></table>` : '<div class="muted">还没有报告</div>'}</div>
    <div id="pv"></div>`;
  $('#gen').onclick = () => runJob(capi(cat) + '/analysis', { batches: $$('#bsel input:checked').map(x => x.value) });
  $('#openrep').onclick = () => openPath('report', cat);
  $$('[data-open]', el).forEach(a => a.onclick = () => openPath('report', cat, null, a.dataset.open));
  $$('[data-pv]', el).forEach(a => a.onclick = () => preview(reps[+a.dataset.pv].summary));
  if (reps[0] && reps[0].summary) preview(reps[0].summary);
  function preview(s) {
    const g = s.groups, ms = s.months;
    $('#pv').innerHTML = `<div class="panel"><h2>预览：${esc(s.name)}</h2><h3>核心结论</h3>${s.insights.map(t => `<div class="insight">${esc(t)}</div>`).join('')}
      <h3>每月 · 品牌组</h3><div class="twrap"><table class="t"><thead><tr><th>月份</th><th>品牌组</th><th class="num">款数</th><th class="num">月销量</th><th class="num">销量份额</th><th class="num">月销售额</th><th class="num">销售额份额</th><th class="num">成交均价</th><th class="num">平均评分</th></tr></thead><tbody>
      ${ms.map(m => g.map((x, i) => { const v = s.table[m][x]; const tot = x === '合计'; return `<tr style="${tot ? 'background:#f3f5f9;font-weight:700' : ''}">${i ? '' : `<td rowspan="${g.length}" style="font-weight:700;background:#fafbfd">${esc(m)}</td>`}
        <td><span class="swatch" style="background:#${s.colors[x]}"></span>${esc(x)}</td><td class="num">${N(v.ASIN数)}</td><td class="num">${N(v.月销量)}</td><td class="num">${PCT(v.销量份额)}</td>
        <td class="num" style="font-weight:700;color:#${tot ? '262626' : s.colors[x]}">${M(v.月销售额)}</td><td class="num" style="font-weight:700">${PCT(v.销售额份额)}</td><td class="num">${P2(v.成交均价)}</td><td class="num">${v.平均评分 ? v.平均评分.toFixed(2) : ''}</td></tr>`; }).join('')).join('')}
      </tbody></table></div>
      ${s.gaps.length ? `<details><summary>数据覆盖提醒：${s.gaps.length} 款前月在售商品在后面月份的原始数据里缺失</summary><table class="t">${s.gaps.map(x => `<tr><td>${esc(x.缺失月份)}</td><td>${esc(x.品牌组)}</td><td>${amazon(x.ASIN)}</td><td>${esc(x.品牌)}</td><td class="num">${M(x.最近月销售额)}</td></tr>`).join('')}</table></details>` : ''}
      <p class="muted small">完整报告（商品逐月对照、品牌排名、价格段、商品明细等）请下载 Excel 查看。</p></div>`;
  }
}

// ============ 批次对比 ============
const CMP_ST = { 新增: ['#00804a', '#e2efda'], 缺失: ['#c00000', '#fce4d6'], 增加: ['#2f5597', '#ddebf7'], 减少: ['#bf8f00', '#fff2cc'], 销量不同: ['#bf8f00', '#fff2cc'], 一致: ['#7f7f7f', '#f1f2f4'] };
const cmpChip = st => `<span class="chip" style="color:${CMP_ST[st][0]};background:${CMP_ST[st][1]}">${esc(st)}</span>`;
const sgn = v => v > 0 ? `<b style="color:#00804a">+${N(v)}</b>` : v < 0 ? `<b style="color:#c00000">-${N(-v)}</b>` : '<span class="muted">0</span>';
async function tabCompare(el, cat, info) {
  const reps = await api(capi(cat) + '/compares');
  const bs = info.batches.filter(b => b.steps.export !== 'todo');
  const opts = sel => bs.map(b => `<option value="${esc(b.name)}" ${b.name === sel ? 'selected' : ''}>${esc(b.name)}${b.steps.export === 'stale' ? '（需重跑）' : ''}</option>`).join('');
  const groups = (info.config.分析.重点品牌 || []).map(x => x.名称).concat('其他').join(' / ');
  el.innerHTML = `<div class="panel"><h2>对比两个批次的最终结果</h2>
      <div class="desc">比较两个批次「导出结果」里的 04 最终结果，商品按父ASIN对应，按品牌组（${esc(groups)}）列出每个小类目的变化。两种用法：<br>
        · <b>同一个月核对数据</b>：如手动导出的 2025-03 vs 爬取的 2025-03_爬取，找出没抓到、被筛掉、数据不一致的商品。<br>
        · <b>不同月份看变化</b>：如 2025-04 vs 2025-05，看新出现 / 消失的商品、销量涨跌最多的商品。<br>
        模式默认自动判断：两个批次名开头的月份相同就按同月核对，不同就按跨月对比。</div>
      ${bs.length < 2 ? '<div class="warn">至少需要两个已导出结果的批次。先新建批次，导入爬取的表，再跑完各步骤。</div>' : `
      <div class="row"><label>基准批次（旧）<select id="ca">${opts(bs[0].name)}</select></label>
        <span style="font-size:20px">⇄</span><label>对比批次（新）<select id="cb">${opts(bs[bs.length - 1].name)}</select></label>
        <label>模式<select id="cm"><option value="">自动判断</option><option value="same">同一个月核对数据</option><option value="cross">不同月份看变化</option></select></label>
        <button class="primary" id="cgo">开始对比</button><button id="copen">打开对比文件夹</button></div>`}
      ${bs.some(b => b.steps.export === 'stale') ? '<div class="warn" style="margin-top:10px">有批次的导出结果已过期，建议先到「批次」页点「同步所有批次」。</div>' : ''}</div>
    <div class="panel"><h2>已生成的对比</h2>${reps.length ? `<table class="t"><thead><tr><th>文件</th><th>模式</th><th>生成时间</th><th class="num">前 / 基准款数</th><th class="num">后 / 对比款数</th><th class="num">只在前者</th><th class="num">只在后者</th><th class="num">有差异</th><th></th></tr></thead><tbody>
      ${reps.map((r, i) => { const c = (r.summary || {}).counts || {}; return `<tr><td><b>${esc(r.name)}</b></td><td>${(r.summary || {}).mode === 'cross' ? '跨月' : '同月'}</td><td class="muted">${esc(r.time)}</td><td class="num">${N(c.a)}</td><td class="num">${N(c.b)}</td>
        <td class="num" style="color:#c00000">${N(c.only_a)}</td><td class="num" style="color:#00804a">${N(c.only_b)}</td><td class="num" style="color:#bf8f00">${N(c.diffs)}</td>
        <td><a href="${capi(cat)}/compare/${enc(r.name)}">下载</a> · <a data-open="${esc(r.name)}">用 Excel 打开</a>${r.summary ? ` · <a data-pv="${i}">预览</a>` : ''}</td></tr>`; }).join('')}</tbody></table>` : '<div class="muted">还没有对比</div>'}</div>
    <div id="pv"></div>`;
  if ($('#cgo')) $('#cgo').onclick = () => runJob(capi(cat) + '/compare', { a: $('#ca').value, b: $('#cb').value, mode: $('#cm').value });
  if ($('#copen')) $('#copen').onclick = () => openPath('compare', cat);
  $$('[data-open]', el).forEach(a => a.onclick = () => openPath('compare', cat, null, a.dataset.open));
  $$('[data-pv]', el).forEach(a => a.onclick = () => preview(reps[+a.dataset.pv].summary));
  if (reps[0] && reps[0].summary) preview(reps[0].summary);

  function preview(s) {
    const c = s.counts, gc = g => '#' + s.colors[g];
    const T = s.labels || { a: '基准', b: '对比', only_a: '只在基准批次', only_b: '只在对比批次', diffs: '数据不同', diffs_title: '两边都有、但数据不同', miss: '未抓到' };
    const box = (t, v, col) => `<div class="panel" style="margin:0;padding:12px 16px;min-width:130px"><div class="muted small">${esc(t)}</div><div style="font-size:26px;font-weight:700;color:${col}">${N(v)}</div></div>`;
    const typeCol = { 未抓到: '#c00000', 未上榜: '#c00000', 被筛掉: '#bf8f00', 父体不同: '#2f5597' };
    const gcol = { l: '品牌组', k: 'g', f: r => `<span class="swatch" style="background:${gc(r.g)}"></span>${esc(r.g)}` };
    const onlyCols = [COL.img, gcol,
      { l: '原因', k: 'type', f: r => `<b style="color:${typeCol[r.type] || ''}">${esc(r.type)}</b><div class="muted small" style="max-width:260px">${esc(r.why)}</div>` },
      COL.a, COL.b, COL.sub, COL.s, COL.rev, COL.pr, COL.t];
    $('#pv').innerHTML = `<div class="panel"><h2>预览：${esc(s.name)}</h2>
      <div class="muted small" style="margin:-6px 0 10px">${s.mode === 'cross' ? '跨月对比：看新出现 / 消失的商品和销量变化' : '同月核对：找两份同月数据的差异'}</div>
      <div class="row" style="gap:10px;margin-bottom:12px">${box(s.mode === 'cross' ? s.ba : '基准 ' + s.ba, c.a, '#262626')}${box(s.mode === 'cross' ? s.bb : '对比 ' + s.bb, c.b, '#262626')}${box('两边都有', c.both, '#262626')}
        ${box(T.only_a, c.only_a, '#c00000')}${box(T.only_b, c.only_b, '#00804a')}${box(T.diffs, c.diffs, '#bf8f00')}</div>
      <h3>要点</h3>${(s.insights.length ? s.insights : ['两个批次的最终结果完全一致 ✓']).map(t => `<div class="insight">${esc(t)}</div>`).join('')}
      <h3>品牌组 × 小类目</h3><div class="row small muted" style="margin-bottom:6px"><label class="chk"><input type="checkbox" id="onlych" checked> 只看有变化的小类目</label></div>
      <div class="twrap" id="gsub"></div>
      <h3>${esc(T.only_a)}（${c.only_a}）<span class="muted small"> 在 ${esc(s.ba)} 的结果里、不在 ${esc(s.bb)} 的结果里</span></h3><div id="oa"></div>
      <h3>${esc(T.only_b)}（${c.only_b}）<span class="muted small"> 在 ${esc(s.bb)} 的结果里、不在 ${esc(s.ba)} 的结果里</span></h3><div id="ob"></div>
      <h3>${esc(T.diffs_title)}（${c.diffs}）</h3><div id="df"></div>
      <p class="muted small">Excel 里还有「品牌对比」（所有品牌逐个对比）和带主图的明细。</p></div>`;
    const drawG = () => {
      const only = $('#onlych').checked;
      $('#gsub').innerHTML = `<table class="t"><thead><tr><th>品牌组</th><th>小类目</th><th class="num">${esc(T.a)}款数</th><th class="num">${esc(T.b)}款数</th><th class="num">款数差</th><th class="num">${esc(T.a)}月销量</th><th class="num">${esc(T.b)}月销量</th><th class="num">销量差</th><th>状态</th></tr></thead><tbody>
        ${s.gsub.map(x => {
          const subs = x.subs.filter(l => !only || l.st !== '一致');
          return subs.map(l => `<tr><td><span class="swatch" style="background:${gc(x.g)}"></span><b>${esc(x.g)}</b></td><td>${esc(l.sub)}</td><td class="num">${l.a.n}</td><td class="num">${l.b.n}</td><td class="num">${sgn(l.b.n - l.a.n)}</td>
            <td class="num">${N(l.a.u)}</td><td class="num">${N(l.b.u)}</td><td class="num">${sgn(l.b.u - l.a.u)}</td><td>${cmpChip(l.st)}</td></tr>`).join('')
            + `<tr style="background:#f3f5f9;font-weight:700"><td><span class="swatch" style="background:${gc(x.g)}"></span>${esc(x.g)}</td><td>${x.g === '合计' ? '全部' : '小计'}${only && !subs.length ? ' <span class="muted small">（小类目都没变化）</span>' : ''}</td><td class="num">${x.a.n}</td><td class="num">${x.b.n}</td><td class="num">${sgn(x.b.n - x.a.n)}</td>
            <td class="num">${N(x.a.u)}</td><td class="num">${N(x.b.u)}</td><td class="num">${sgn(x.b.u - x.a.u)}</td><td>${cmpChip(x.st)}</td></tr>`;
        }).join('')}</tbody></table>`;
    };
    $('#onlych').onchange = drawG; drawG();
    dataTable($('#oa'), s.only_a, onlyCols, { pageSize: 30, empty: '没有 ✓' });
    dataTable($('#ob'), s.only_b, onlyCols, { pageSize: 30, empty: '没有 ✓' });
    const fv = (f, v) => v === null || v === undefined || v === '' ? '<span class="muted">空</span>' : f.includes('价格') ? P2(v) : f.includes('销售额') ? M(v) : typeof v === 'number' ? N(v) : esc(v);
    dataTable($('#df'), s.diffs, [COL.img, gcol, { l: '父ASIN', k: 'p' }, COL.b,
      { l: `不同的字段（${T.a} → ${T.b}）`, k: 'fields', sort: false, f: r => r.fields.map(f => `<div><b>${esc(f)}</b>：${fv(f, r.va[f])} → <b style="color:#bf8f00">${fv(f, r.vb[f])}</b></div>`).join('') }, COL.t],
      { pageSize: 30, empty: '没有 ✓' });
  }
}

// ============ 品类设置 ============
async function tabSettings(el, cat, info) {
  let cfg = JSON.parse(JSON.stringify(info.config)); let dirty = false; const open = new Set();
  const setDirty = () => { dirty = true; $('#dirty').textContent = '● 有未保存的修改'; };
  const titleRules = () => [...new Set(cfg.规则.filter(r => (r.类型 || '标题') === '标题').map(r => r.名称))];
  el.innerHTML = `<div class="panel"><h2>基本信息</h2><div class="kv"><span class="muted">品类名称</span><b>${esc(cat)}</b>
      <span class="muted">目标商品描述</span><input type="text" id="s_desc" style="width:100%"></div></div>
    <div class="panel"><h2>参考图</h2><div class="desc">核查时显示在页面顶部，帮助判断。建议放「相关」和「不相关」的典型商品图各几张。</div>
      <div class="refs" id="refs"></div><div class="row" style="margin-top:10px"><select id="refkind"><option>相关</option><option>不相关</option></select>
      <input type="file" id="reffile" accept="image/*" multiple><button id="refup">上传</button></div></div>
    <div class="panel"><h2>词表</h2><div class="desc">每行一个词，按整词匹配、不区分大小写，可写正则片段（如 <code>lights?</code> 同时匹配 light / lights）。以 <code>re:</code> 开头表示原样正则、不加整词边界。<br>
      <b>形态词</b>：目标商品的形态（如 light bar）；<b>特征词</b>：目标商品的卖点特征（如 RGB / smart / TV）；<b>品类词</b>：泛指本品类的词（如 light / lamp），用于兜底判断。</div>
      <div class="grid" style="grid-template-columns:repeat(3,1fr)">${['形态词', '特征词', '品类词'].map(k => `<div class="fld"><label>${k}</label><textarea rows="8" data-w="${k}"></textarea></div>`).join('')}</div></div>
    <div class="panel"><div class="row"><h2 style="margin:0">判定规则</h2><span class="muted small">从上到下依次匹配，命中第一条就给出判定；用 ↑↓ 调整顺序。</span><span class="sp"></span>
      <button id="expall" class="sm">全部展开</button><button id="colall" class="sm">全部收起</button><button id="addrule" class="sm primary">+ 新增规则</button></div>
      <div class="desc" style="margin-top:10px"><b>判定</b>：剔除 / 边界 / 保留；<b>边界或剔除</b> = 标题含特征词→边界，否则→剔除。<b>类型</b>：标题（整词匹配）/ 类目路径（开头是）/ 小类目（包含）。
      <b>强标题</b> = 标题同时含形态词和特征词，勾选「强标题时跳过」可避免误伤真正的目标商品。</div><div id="rules"></div></div>
    <div class="panel"><h2>兜底判定（所有规则都没命中时）</h2><table class="t" style="max-width:760px"><thead><tr><th>情况</th><th>判定</th><th>原因（显示在表格里）</th></tr></thead><tbody id="fb"></tbody></table></div>
    <div class="panel"><h2>去重与必需列</h2><div class="grid" style="grid-template-columns:1fr 1fr 1fr">
      <div class="fld"><label>必需列（每行一个；缺这些列的表会被跳过）</label><textarea rows="7" id="s_req"></textarea></div>
      <div class="fld"><label>去重分组列（为空时用 ASIN）</label><input type="text" id="s_gk" style="width:100%"></div>
      <div class="fld"><label>同组保留：按这些列从大到小（逗号分隔，前面的优先）</label><input type="text" id="s_sk" style="width:100%"></div></div></div>
    <div class="panel"><h2>分析设置</h2><div class="desc">竞品分析按「重点品牌」分组，其余品牌归为「其他」。匹配词：品牌名包含其中任意一个（不区分大小写）就归入该组。</div>
      <table class="t" style="max-width:820px"><thead><tr><th>品牌组名称</th><th>匹配词（逗号分隔）</th><th>颜色</th><th></th></tr></thead><tbody id="brands"></tbody></table>
      <button class="sm" id="addbrand" style="margin-top:8px">+ 添加重点品牌</button>
      <div class="fld" style="margin-top:14px;max-width:420px"><label>价格段分界（美元，逗号分隔）</label><input type="text" id="s_bands" style="width:100%"></div></div>
    <details class="panel"><summary>高级：直接编辑配置 JSON</summary><textarea id="rawjson" rows="18"></textarea><button id="applyjson" class="sm" style="margin-top:8px">应用到上面的表单</button></details>
    <div id="trial"></div>
    <div class="sticky-actions"><button class="primary" id="save">保存设置</button><button id="trialbtn">试跑：看看改动会让哪些商品的判定变化</button>
      <button id="reset">放弃修改</button><span id="dirty" class="small" style="color:var(--stale)"></span><span class="sp"></span>
      <span class="muted small">保存后各批次会显示「需重跑」，到批次页点「同步所有批次」即可。</span></div>`;

  function fill() {
    $('#s_desc').value = cfg.描述 || '';
    $$('[data-w]').forEach(t => t.value = (cfg.词表[t.dataset.w] || []).join('\n'));
    $('#s_req').value = (cfg.必需列 || []).join('\n'); $('#s_gk').value = cfg.去重.分组列 || ''; $('#s_sk').value = (cfg.去重.排序列 || []).join(', ');
    $('#s_bands').value = (cfg.分析.价格段 || []).join(', ');
    drawRules(); drawFb(); drawBrands();
  }
  function drawRules() {
    const names = titleRules();
    $('#rules').innerHTML = cfg.规则.map((r, i) => {
      const o = open.has(i); const fld = r.类型 || '标题';
      return `<div class="rule ${r.启用 === false ? 'off' : ''}" data-i="${i}"><div class="rh" data-tog="${i}"><span class="idx">${i + 1}</span>
        <span class="rn">${esc(r.名称 || '（未命名）')}</span>${r.判定 === '边界或剔除' ? '<span class="chip bg-边界">边界</span>/<span class="chip bg-剔除">剔除</span>' : dchip(r.判定)}
        <span class="tag">${esc(fld)}</span><span class="muted small" style="flex:1;overflow:hidden;white-space:nowrap;text-overflow:ellipsis">${esc((r.关键词 || []).slice(0, 12).join(', '))}${(r.关键词 || []).length > 12 ? ` …共${r.关键词.length}个` : ''}</span>
        <button class="sm ghost" data-mv="-1" title="上移">↑</button><button class="sm ghost" data-mv="1" title="下移">↓</button><button class="sm ghost" data-cp title="复制">⧉</button><button class="sm ghost danger" data-rm title="删除">✕</button></div>
        ${o ? `<div class="rb">
          <div><label>名称（判定原因会显示它）</label><input type="text" data-k="名称" style="width:100%" value="${esc(r.名称 || '')}"></div>
          <div class="row" style="align-items:end"><div><label>类型</label><select data-k="类型">${['标题', '类目路径', '小类目'].map(x => `<option ${x === fld ? 'selected' : ''}>${x}</option>`).join('')}</select></div>
            <div><label>判定</label><select data-k="判定">${['剔除', '边界', '保留', '边界或剔除'].map(x => `<option ${x === r.判定 ? 'selected' : ''}>${x}</option>`).join('')}</select></div>
            <label class="chk"><input type="checkbox" data-k="启用" ${r.启用 === false ? '' : 'checked'}> 启用</label></div>
          <div class="full"><label>关键词（每行一个）</label><textarea rows="5" data-k="关键词" data-list>${esc((r.关键词 || []).join('\n'))}</textarea></div>
          ${r.判定 === '边界或剔除' ? `<div><label>剔除时显示的原因（空 = 用名称）</label><input type="text" data-k="剔除原因" style="width:100%" value="${esc(r.剔除原因 || '')}"></div><div></div>` : ''}
          <div class="full"><label>生效条件</label><label class="chk"><input type="checkbox" data-k="需形态词" ${r.需形态词 ? 'checked' : ''}> 标题需含形态词</label>
            <label class="chk"><input type="checkbox" data-k="需特征词" ${r.需特征词 ? 'checked' : ''}> 标题需含特征词</label>
            <label class="chk"><input type="checkbox" data-k="强标题跳过" ${r.强标题跳过 ? 'checked' : ''}> 强标题时跳过</label></div>
          <div><label>排除词（标题含这些词时本规则不生效；每行一个）</label><textarea rows="3" data-k="排除词" data-list>${esc((r.排除词 || []).join('\n'))}</textarea></div>
          <div><label>排除规则（标题命中这些规则的关键词时本规则不生效；每行一个规则名称）</label><textarea rows="3" data-k="排除规则" data-list placeholder="${esc(names.slice(0, 4).join('\n'))}">${esc((r.排除规则 || []).join('\n'))}</textarea></div>
          ${r.强标题跳过 ? `<div class="full"><label>强标题仍生效词（强标题但含这些词时，本规则照样生效；每行一个）</label><textarea rows="3" data-k="强标题仍生效词" data-list>${esc((r.强标题仍生效词 || []).join('\n'))}</textarea></div>` : ''}
          <div class="full"><label>说明（备注，给自己看）</label><input type="text" data-k="说明" style="width:100%" value="${esc(r.说明 || '')}"></div></div>` : ''}</div>`;
    }).join('') || '<div class="muted" style="padding:16px">还没有规则。点「+ 新增规则」添加，例如：名称「配件」、关键词 replacement / power cord、判定 剔除。</div>';
  }
  function drawFb() {
    const desc = { '形态词+特征词': '标题有形态词且有特征词', '仅形态词': '只有形态词', '特征词+品类词': '没有形态词，但有特征词和品类词', '都不满足': '以上都不是' };
    $('#fb').innerHTML = Object.keys(desc).map(k => { const x = cfg.兜底[k] || { 判定: '剔除', 原因: '' }; return `<tr><td>${desc[k]}</td>
      <td><select data-fb="${k}" data-fk="判定">${DEC.map(dd => `<option ${dd === x.判定 ? 'selected' : ''}>${dd}</option>`).join('')}</select></td>
      <td><input type="text" data-fb="${k}" data-fk="原因" value="${esc(x.原因 || '')}" style="width:100%"></td></tr>`; }).join('');
  }
  function drawBrands() {
    const kb = cfg.分析.重点品牌 = cfg.分析.重点品牌 || [];
    $('#brands').innerHTML = kb.map((x, i) => `<tr><td><input type="text" data-b="${i}" data-bk="名称" value="${esc(x.名称 || '')}"></td>
      <td><input type="text" data-b="${i}" data-bk="匹配词" value="${esc((x.匹配词 || []).join(', '))}" style="width:100%"></td>
      <td><input type="color" data-b="${i}" data-bk="颜色" value="#${esc((x.颜色 || '1F4E78').replace('#', ''))}"></td><td><button class="sm danger" data-brm="${i}">删除</button></td></tr>`).join('') || '<tr><td colspan="4" class="muted">没有重点品牌（全部归为「其他」）</td></tr>';
  }
  function collect() {  // 从表单读回 cfg（规则在输入时已实时写入）
    cfg.描述 = $('#s_desc').value.trim();
    $$('[data-w]').forEach(t => cfg.词表[t.dataset.w] = lines(t.value));
    cfg.必需列 = lines($('#s_req').value); cfg.去重.分组列 = $('#s_gk').value.trim();
    cfg.去重.排序列 = $('#s_sk').value.split(/[,，]/).map(s => s.trim()).filter(Boolean);
    cfg.分析.价格段 = $('#s_bands').value.split(/[,，]/).map(s => parseFloat(s)).filter(v => !isNaN(v));
    return cfg;
  }
  fill();
  // 参考图
  const drawRefs = refs => $('#refs').innerHTML = refs.length ? refs.map(n => `<div class="r"><img src="${capi(cat)}/ref/${enc(n)}">${esc(n.split('_')[0])} <a data-rd="${esc(n)}" class="danger">删除</a></div>`).join('') : '<span class="muted">还没有参考图</span>';
  drawRefs(info.refs);
  $('#refs').onclick = async e => { const n = e.target.dataset.rd; if (!n) return; await api(`${capi(cat)}/ref/${enc(n)}`, { method: 'DELETE' }); drawRefs((await api(capi(cat))).refs); };
  $('#refup').onclick = async () => { const fd = new FormData(); [...$('#reffile').files].forEach(f => fd.append('files', f)); fd.append('kind', $('#refkind').value); try { await api(capi(cat) + '/ref', { method: 'POST', body: fd }); drawRefs((await api(capi(cat))).refs); toast('已上传'); } catch (e) { fail(e); } };
  // 事件
  el.addEventListener('input', e => {
    const t = e.target;
    if (t.closest('#refs') || t.id === 'reffile' || t.id === 'refkind' || t.id === 'rawjson') return;
    setDirty();
    const ru = t.closest('.rule');
    if (ru && t.dataset.k) {
      const r = cfg.规则[+ru.dataset.i]; const k = t.dataset.k;
      r[k] = t.type === 'checkbox' ? t.checked : (t.dataset.list !== undefined ? lines(t.value) : t.value);
      if (k === '名称') $('.rn', ru).textContent = t.value || '（未命名）';
      if (['判定', '强标题跳过', '启用', '类型'].includes(k)) { const y = window.scrollY; drawRules(); window.scrollTo(0, y); }
      return;
    }
    if (t.dataset.fb) { cfg.兜底[t.dataset.fb] = { ...(cfg.兜底[t.dataset.fb] || {}), [t.dataset.fk]: t.value }; return; }
    if (t.dataset.b !== undefined) { const x = cfg.分析.重点品牌[+t.dataset.b]; const k = t.dataset.bk; x[k] = k === '匹配词' ? t.value.split(/[,，]/).map(s => s.trim()).filter(Boolean) : k === '颜色' ? t.value.replace('#', '').toUpperCase() : t.value; }
  });
  $('#rules').addEventListener('click', e => {
    const ru = e.target.closest('.rule'); if (!ru) return; const i = +ru.dataset.i;
    if (e.target.dataset.mv) { const j = i + +e.target.dataset.mv; if (j < 0 || j >= cfg.规则.length) return; [cfg.规则[i], cfg.规则[j]] = [cfg.规则[j], cfg.规则[i]]; const oi = open.has(i), oj = open.has(j); open.delete(i); open.delete(j); if (oi) open.add(j); if (oj) open.add(i); setDirty(); drawRules(); return; }
    if (e.target.dataset.cp !== undefined) { cfg.规则.splice(i + 1, 0, JSON.parse(JSON.stringify({ ...cfg.规则[i], 名称: cfg.规则[i].名称 + '（副本）' }))); setDirty(); open.clear(); open.add(i + 1); drawRules(); return; }
    if (e.target.dataset.rm !== undefined) { if (!confirm(`删除规则「${cfg.规则[i].名称}」？`)) return; cfg.规则.splice(i, 1); open.clear(); setDirty(); drawRules(); return; }
    if (e.target.closest('[data-tog]') && !e.target.closest('button')) { open.has(i) ? open.delete(i) : open.add(i); drawRules(); }
  });
  $('#addrule').onclick = () => { cfg.规则.push({ 名称: '新规则', 类型: '标题', 关键词: [], 判定: '剔除', 启用: true, 排除词: [], 排除规则: [], 强标题仍生效词: [] }); open.clear(); open.add(cfg.规则.length - 1); setDirty(); drawRules(); $('#rules').lastElementChild.scrollIntoView({ block: 'center' }); };
  $('#expall').onclick = () => { cfg.规则.forEach((_, i) => open.add(i)); drawRules(); };
  $('#colall').onclick = () => { open.clear(); drawRules(); };
  $('#addbrand').onclick = () => { cfg.分析.重点品牌.push({ 名称: '', 匹配词: [], 颜色: '' }); setDirty(); drawBrands(); };
  $('#brands').onclick = e => { const i = e.target.dataset.brm; if (i === undefined) return; cfg.分析.重点品牌.splice(+i, 1); setDirty(); drawBrands(); };
  $('details.panel').addEventListener('toggle', e => { if (e.target.open) $('#rawjson').value = JSON.stringify(collect(), null, 1); });
  $('#applyjson').onclick = () => { try { cfg = JSON.parse($('#rawjson').value); setDirty(); fill(); toast('已应用，记得保存'); } catch (er) { fail(new Error('JSON 格式错误：' + er.message)); } };
  $('#reset').onclick = () => { if (!dirty || confirm('放弃所有未保存的修改？')) render(); };
  $('#save').onclick = async () => {
    try { await api(capi(cat) + '/config', { method: 'PUT', json: collect() }); dirty = false; $('#dirty').textContent = ''; toast('已保存。各批次需要重跑规则筛选和导出。'); }
    catch (e) { fail(e); }
  };
  $('#trialbtn').onclick = async () => {
    const tr = $('#trial'); tr.innerHTML = '<div class="panel">试跑中…</div>';
    try {
      const r = await api(capi(cat) + '/trial', { method: 'POST', json: { config: collect() } });
      const ch = r.changes; const tag = x => `${x[0]}`;
      const toKeep = ch.filter(x => x.new[0] === '保留' && x.old[0] !== '保留').length, fromKeep = ch.filter(x => x.old[0] === '保留' && x.new[0] !== '保留').length;
      tr.innerHTML = `<div class="panel"><h2>试跑结果</h2><div class="desc">对已跑过规则筛选的所有批次（共 ${N(r.total)} 条）用「当前表单里的规则」重新判定，与「已保存的规则」相比：
        <b>${N(r.count)}</b> 条判定变化，其中变为保留 <b class="d-保留">+${toKeep}</b>，从保留变走 <b class="d-剔除">−${fromKeep}</b>。紫色「人工」表示该商品已在人工判定库里，最终结果不受规则影响。</div>
        <div class="row" style="margin-bottom:10px"><span class="filters" id="tf"><button class="sm on" data-f="all">全部</button> <button class="sm" data-f="keep">涉及保留的</button></span></div><div id="tc"></div></div>`;
      const draw = f => {
        const rs = f === 'keep' ? ch.filter(x => x.new[0] === '保留' || x.old[0] === '保留') : ch;
        cardsView($('#tc'), rs.map(x => ({ ...x, d0: x.new[0], why0: x.new[1], hit: x.new[2], lib: null, trial: true, sub: x.batch })), { mode: 'view', groupBy: x => `${dchip(x.old[0])} ${esc(x.old[1])} → ${dchip(x.new[0])} ${esc(x.new[1])}` });
        $$('#tc .card').forEach(c => { const x = ch.find(y => y.a === c.dataset.a); if (x && x.lib) c.querySelector('.bd').insertAdjacentHTML('beforeend', `<div class="why" style="color:#7030a0">人工库已判定：<b>${esc(x.lib)}</b>（最终不受影响）</div>`); });
      };
      $('#tf').onclick = e => { const f = e.target.dataset.f; if (!f) return; $$('#tf button').forEach(b => b.classList.toggle('on', b.dataset.f === f)); draw(f); };
      draw('all'); tr.scrollIntoView({ behavior: 'smooth' });
    } catch (e) { tr.innerHTML = `<div class="err">${esc(e.message)}</div>`; }
  };
}

// ============ 启动 ============
render();
(async () => { try { const j = await api('/api/job'); if (j && j.status === 'running') { JOB.id = j.id; watchJob(); } } catch (e) { } })();
