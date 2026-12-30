/* 平安住・專案管理系統 共用設定與工具（總網頁與各案場頁共用） */

/* ======== 設定：貼上「專案管理系統」Apps Script 部署網址（/exec 結尾） ======== */
const API = 'https://script.google.com/macros/s/AKfycbyeiF2_oGk3Ai7vl57RqsBAHKoFXyUlTV7L1tNoNWDRyJSqLU6MPjP8KcCqat1kMjI0Ww/exec';
/* ========================================================================== */

const FIRM = '平安住股份有限公司・統編 90052437・07-9623551 分機555';
const BOOK_URL = 'https://yuengshih-work.github.io/head/';   // 記帳系統
const SIGN = '__SIGN__';
/* 報價系統（防水 index.html／裝潢 deco.html／合約 contract.html 共用同一個後端） */
const QUOTE_API = 'https://script.google.com/macros/s/AKfycbxEpSnSjisZhC9_DnRCjzBkbl0ysSXTgJtbvWIinxdUpTfdSGQ09Cnjnyc9ZNOX10momQ/exec';
const QUOTE_BASE = 'https://yuengshih-work.github.io/quotation/';
const STATUS_LIST = ['準備中', '施工中', '已完工', '已結案'];

const $ = (s, e = document) => e.querySelector(s);
const $$ = (s, e = document) => [...e.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const money = n => 'NT$' + Math.round(+n || 0).toLocaleString('en-US');
const today = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
const roc = s => { if (!s) return ''; const [y, m, d] = String(s).slice(0, 10).split('-'); return `${+y - 1911}年${+m}月${+d}日`; };
const rocS = s => { if (!s) return ''; const [y, m, d] = String(s).slice(0, 10).split('-'); return `${+y - 1911}/${+m}/${+d}`; };
const img = (id, w) => `https://drive.google.com/thumbnail?id=${encodeURIComponent(id)}&sz=w${w}`;
const configured = () => /^https:\/\/script\.google\.com\/macros\/s\/[\w-]{20,}\/exec$/.test(API);

/* ---------- 登入密碼（同一台裝置在總網頁與案場頁共用） ---------- */
const store = {
  get(k) { try { return localStorage.getItem(k) || ''; } catch (e) { return ''; } },
  set(k, v) { try { v ? localStorage.setItem(k, v) : localStorage.removeItem(k); } catch (e) { } }
};
let PASS = store.get('pj_pass');
function setPass(p) { PASS = p || ''; store.set('pj_pass', PASS); if (!PASS) store.set('ld_pass', ''); }  // 登出時一併登出龍德路獨立頁

/* ---------- 後端 ---------- */
async function fetchJ(url, opt = {}, limit = 30000) {
  const ac = new AbortController(); const t = setTimeout(() => ac.abort(), limit);
  try {
    const r = await fetch(url, { ...opt, signal: ac.signal, cache: 'no-store' });
    const j = await r.json(); if (!j.ok) throw new Error(j.error || '後端回傳錯誤'); return j;
  } catch (e) {
    if (e.name === 'AbortError') throw new Error('後端超過 ' + limit / 1000 + ' 秒沒有回應');
    if (e instanceof TypeError) throw new Error('連線失敗：請確認 Apps Script 已部署為「所有人」可存取，且網址正確');
    throw e;
  } finally { clearTimeout(t); }
}
const apiGet = (params) => fetchJ(API + '?' + new URLSearchParams({ ...params, ...(PASS ? { pass: PASS } : {}) }));
const apiPost = (body, limit = 60000) => fetchJ(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ ...body, pass: PASS }) }, limit);

function busy(on, t) { const s = $('#spin'); if (!s) return; s.classList.toggle('on', on); if (t) $('#spinTxt').textContent = t; }

/* ---------- 金額與進度計算 ---------- */
// 每期金額 = 含稅總價 × 比例（四捨五入），與報價系統合約的付款金額一致；
// 稅金依比例拆，未稅 = 該期含稅 − 稅金。比例合計 100% 時最後一期吸收尾差，確保加總等於合約總價
function payPlan(cfg) {
  const N = Math.round(+cfg.netTotal || 0), rate = cfg.taxRate == null ? 0.05 : +cfg.taxRate, T = Math.round(N * rate), A = N + T;
  const ps = cfg.pays || []; const sumPct = ps.reduce((a, p) => a + (+p.pct || 0), 0);
  let aa = 0, at = 0;
  return ps.map((p, i) => {
    let all = Math.round(A * (+p.pct || 0) / 100), tax = Math.round(T * (+p.pct || 0) / 100);
    if (i === ps.length - 1 && Math.abs(sumPct - 100) < 0.001) { all = A - aa; tax = T - at; }
    aa += all; at += tax;
    return { ...p, net: all - tax, tax };
  });
}
const contractTotal = cfg => { const N = Math.round(+cfg.netTotal || 0), r = cfg.taxRate == null ? 0.05 : +cfg.taxRate; return { net: N, tax: Math.round(N * r), all: N + Math.round(N * r), rate: r }; };
// 收款紀錄：{net:日期, tax:日期}；舊格式（單一日期字串）視為兩者皆已收
const paidOf = (state, i) => { const v = ((state || {}).paid || {})[i]; if (!v) return {}; if (typeof v === 'string') return { net: v, tax: v }; return v; };
const isMainDoc = d => String(d.type || '').indexOf('主合約') === 0;

function summarize(cfg, state, docs) {
  cfg = cfg || {}; state = state || {};
  const stages = cfg.stages || [], st = state.stages || {}, checks = state.checks || {};
  const stg = k => st[k] || '未開始';
  const done = stages.filter(s => stg(s.k) === '已完成').length;
  const cur = [...stages].reverse().find(s => stg(s.k) === '施工中') || [...stages].reverse().find(s => stg(s.k) === '已完成');
  const curLabel = stages.length && done === stages.length ? '全部完工' : cur ? `${cur.n}${stg(cur.k)}` : '準備中';
  const signed = (docs || []).find(isMainDoc);
  const ready = p => (p.need || []).every(n => n === SIGN ? !!signed : !!checks[n]);
  const plan = payPlan(cfg); const tot = contractTotal(cfg);
  let got = 0; const readyList = [];
  plan.forEach((p, i) => {
    const r = paidOf(state, i); if (r.net) got += p.net; if (r.tax) got += p.tax;
    const left = (r.net ? 0 : p.net) + (r.tax ? 0 : p.tax);
    if (left > 0 && ready(p)) readyList.push({ i, p: p.p, amt: left, part: !!(r.net || r.tax) });
  });
  return { stages, stg, done, curLabel, signed, ready, plan, total: tot.all, tot, got, readyList, checks };
}

/* ---------- 圖檔 ---------- */
async function shrink(file, max = 1600) {
  const bmp = await createImageBitmap(file); const sc = Math.min(1, max / Math.max(bmp.width, bmp.height));
  const c = document.createElement('canvas'); c.width = Math.round(bmp.width * sc); c.height = Math.round(bmp.height * sc);
  c.getContext('2d').drawImage(bmp, 0, 0, c.width, c.height); return c.toDataURL('image/jpeg', 0.8);
}
async function fileData(f) {
  if (f.type === 'application/pdf') {
    if (f.size > 20 * 1024 * 1024) throw new Error('PDF 超過 20MB');
    return await new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(f); });
  }
  return await shrink(f, 2200);
}

/* ---------- 客戶表單（forms repo 送來的裝潢需求清單、漏水評估） ---------- */
const FORMS_URL = 'https://yuengshih-work.github.io/forms/';
const FORM_TYPE = { reno: '裝潢需求', leak: '漏水評估' };
const FORM_STATUS = ['新表單', '已聯絡', '已開案', '不處理'];
const telHref = p => 'tel:' + String(p || '').replace(/[^\d+]/g, '');
// 表單內容：依段落列出客人填的項目，加上照片
function formBody(f) {
  let sec = '', html = '<dl class="fans">';
  (f.answers || []).forEach(a => {
    if (a.s !== sec) { sec = a.s; html += `<dt class="fsec">${esc(sec)}</dt>`; }
    html += `<dt>${esc(a.l)}</dt><dd>${esc(a.v)}</dd>`;
  });
  html += '</dl>';
  if ((f.files || []).length) html += '<div class="grid fpics">' + f.files.map(x =>
    `<div class="ph"><a href="https://drive.google.com/file/d/${encodeURIComponent(x.id)}/view" target="_blank" rel="noopener"><img loading="lazy" src="${img(x.id, 600)}" alt=""></a><div class="t">${esc(x.label || '')}</div></div>`).join('') + '</div>';
  return html;
}
function formHead(f) {
  return `<div class="fh"><div><span class="pill ${f.type === 'leak' ? 'blue' : 'go'}">${esc(FORM_TYPE[f.type] || f.type)}</span>
      <b class="fname">${esc(f.name)}</b> <a href="${telHref(f.phone)}">${esc(f.phone)}</a></div>
    <span class="tiny muted">${esc(f.id)}　${esc(rocS(f.createdAt))}</span></div>
    ${f.address ? `<div class="small muted">${esc(f.address)}</div>` : ''}`;
}

/* ---------- 案場網址 ---------- */
function siteBase() { const u = new URL(location.href); const p = u.pathname.replace(/[^/]*$/, ''); return u.origin + p.replace(/site\/$/, ''); }
const caseUrl = c => c.kind === 'external' ? c.url : siteBase() + 'site/?id=' + encodeURIComponent(c.id);

/* ---------- 報價系統：讀取報價單／合約並算出金額 ---------- */
// 可貼報價單連結、合約連結或單號（例：PA-20261201-001、CT-PA-20261201-001）
function quoteRef(input) {
  const raw = String(input || '').trim(); if (!raw) return null;
  let id = raw;
  try {
    const u = new URL(raw);
    id = u.searchParams.get('id') || u.searchParams.get('q') || '';
    if (u.searchParams.get('q') && !u.searchParams.get('id') && /contract\.html$/.test(u.pathname)) id = 'CT-' + id;
  } catch (e) { }
  id = String(id).trim();
  return id || '';
}
function quoteGet(id, limit = 30000) {
  return new Promise((res, rej) => {
    const cb = '__qcb' + Date.now() + Math.floor(Math.random() * 1e4), s = document.createElement('script');
    const done = () => { clearTimeout(t); delete window[cb]; s.remove(); };
    const t = setTimeout(() => { done(); rej(new Error('報價系統超過 ' + limit / 1000 + ' 秒沒有回應')); }, limit);
    window[cb] = j => { done(); j && j.ok ? res(j) : rej(new Error(j && j.error === 'not found' ? '報價系統找不到這個單號' : '報價系統回傳錯誤：' + ((j && j.error) || ''))); };
    s.onerror = () => { done(); rej(new Error('連不到報價系統')); };
    s.src = QUOTE_API + '?action=get&id=' + encodeURIComponent(id) + '&callback=' + cb;
    document.head.appendChild(s);
  });
}
// 依報價單內容算出各方案未稅金額（與報價系統畫面的算法相同）
function parseQuote(id, j) {
  const s = j.state || {}, n = v => parseFloat(v) || 0;
  const rowSum = items => (items || []).reduce((a, it) => { const q = n(it.qty), th = n(it.qtyTh), sale = n(it.priceSale); return a + q * ((th > 0 && sale > 0 && q >= th) ? sale : n(it.price)); }, 0);
  const cl = s.client || null;
  const o = { id, status: j.status || 'draft', snapUrl: j.snapUrl || '', plans: [], chosen: '', taxRate: s.taxOn ? 0.05 : 0 };
  o.signed = o.status === 'signed' || !!(cl && (cl.signedAt || cl.signatureImg));
  o.signedAt = (cl && cl.signedAt) ? String(cl.signedAt).slice(0, 10) : '';
  if (s.kind === 'contract') {
    o.page = 'contract'; o.label = '合約'; o.qNo = id;
    o.date = s.ctDate || ''; o.name = (s.partyA || {}).name || ''; o.addr = (s.partyA || {}).addr || ''; o.phone = (s.partyA || {}).phone || '';
    o.proj = s.projName || '';
    const add = (s.addons || []).filter(a => a.chk).reduce((a, x) => a + n(x.sub), 0);
    o.plans = (s.plans || []).filter(p => !s.fixedPlan || p.key === s.fixedPlan).map(p => ({ key: p.key, label: (s.plans.length > 1 ? 'PLAN ' + p.key + '　' : '') + (p.name || ''), net: n(p.work) - n(p.discount) + add }));
    o.chosen = (cl && cl.plan) || s.fixedPlan || '';
  } else {
    const m = s.meta || {};
    o.qNo = m.qNo || id; o.date = m.qDate || ''; o.name = m.cName || ''; o.addr = m.cAddr || ''; o.phone = m.cPhone || '';
    if (Array.isArray(s.groups)) {
      o.page = 'deco'; o.label = '裝潢報價單'; o.proj = '裝潢工程';
      o.plans = [{ key: 'A', label: '工程合計' + (n(s.discount) ? '（已扣優惠）' : ''), net: Math.max(0, s.groups.reduce((a, g) => a + rowSum(g.items), 0) - n(s.discount)) }];
      o.chosen = 'A';
    } else {
      o.page = 'index'; o.label = '防水報價單'; o.proj = '防水工程';
      const add = (s.cats || []).reduce((a, c) => a + (c.opts || []).filter(x => x.chk).reduce((b, x) => b + n(x.sale) * n(x.qty), 0), 0);
      const mk = k => { const p = s['plan' + k] || {}; return { key: k, label: 'PLAN ' + k + '　' + (p.name || ''), net: rowSum(p.items) + add, has: rowSum(p.items) > 0 }; };
      if (s.mode === 'B') { const k = s.bPlan === 'B' ? 'B' : 'A'; o.plans = [mk(k)]; o.chosen = k; }
      else { o.plans = ['A', 'B'].map(mk).filter(p => p.has); o.chosen = (cl && cl.selectedPlan) || (o.plans.length === 1 ? o.plans[0].key : ''); }
    }
  }
  o.viewUrl = QUOTE_BASE + o.page + '.html?id=' + encodeURIComponent(id) + '&mode=view';
  return o;
}

