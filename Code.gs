/**
 * 二哥鮮牛肉記帳：Google 試算表後端（逐筆收銀版）
 * 貼到「擴充功能 → Apps Script」裡，取代原本的內容，然後執行一次 setup。
 *
 * 工作表：
 *   交易明細：每位客人一筆（網頁收銀記的），可以直接看
 *   每日總表：每天的營業額、現金、轉帳、筆數、進貨、雜支、結餘（自動更新）
 *   資料：價目表、每天的進貨與雜支（給網頁用，請不要手動改）
 */
const DATA = '資料';
const SUMMARY = '每日總表';
const TX = '交易明細';
const TZ = 'Asia/Taipei';
const TX_HEAD = ['編號', '日期', '時間', '收款金額', '付款方式', '品項明細', '台斤合計', '備註', '資料（網頁用，請勿修改）'];
const SUM_HEAD = ['日期', '營業額', '現金', '轉帳', '交易筆數', '進貨', '雜支', '當日結餘', '備註'];

const DEFAULT_SETTINGS = {
  items: [
    { id: 'chuck', n: '板腱肉', c: 305, p: 630 },
    { id: 'ribfinger', n: '牛肋條', c: 282, p: 420 },
    { id: 'shank', n: '牛腱', c: 175, p: 320 },
    { id: 'tripe', n: '牛肚', c: 162, p: 320 },
    { id: 'tendon', n: '牛筋', c: 150, p: 320 },
    { id: 'ribless', n: '無骨牛小排', c: 560, p: 930 },
    { id: 'ribbone', n: '帶骨牛小排', c: 390, p: 600 },
    { id: 'offal', n: '牛雜', c: 305, p: 0, r: 350 },
    { id: 'soup', n: '牛肉湯', c: 80, p: 0, u: '份' }
  ],
  add1: true,
  add2: true,
  fixed: [
    { n: '攤位租金', a: 0 }, { n: '水費', a: 0 }, { n: '電費', a: 0 }, { n: '清潔費', a: 0 }
  ]
};

/** 第一次（以及每次換新版 Code.gs 後）請手動執行這個函式。 */
function setup() {
  const s = dataSheet_();
  txSheet_();
  summarySheet_();
  const keys = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => String(r[0]));
  if (keys.indexOf('settings/main') < 0) {
    s.appendRow(['settings/main', JSON.stringify(DEFAULT_SETTINGS), new Date()]);
  }
  rebuildSummary_();
}

/* ---------- 工作表 ---------- */
function dataSheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(DATA);
  if (!s) {
    s = ss.insertSheet(DATA);
    s.appendRow(['key', 'json', '更新時間']);
    s.getRange('A:A').setNumberFormat('@');
  }
  return s;
}

function txSheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(TX);
  if (!s) {
    s = ss.insertSheet(TX, 0);
    s.appendRow(TX_HEAD);
    s.getRange('A:C').setNumberFormat('@');
    s.setFrozenRows(1);
    s.hideColumns(1);
    s.hideColumns(9);
  }
  return s;
}

function summarySheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SUMMARY);
  if (!s) {
    s = ss.insertSheet(SUMMARY);
    s.appendRow(SUM_HEAD);
    s.getRange('A:A').setNumberFormat('@');
    s.setFrozenRows(1);
  }
  return s;
}

/* ---------- 計算（跟網頁同一套算法） ---------- */
function n_(x) { const v = parseFloat(x); return isFinite(v) ? v : 0; }
function safe_(x) { const v = String(x == null ? '' : x); return /^[=+\-@]/.test(v) ? "'" + v : v; }

function txCalc_(t) {
  const tot = n_(t.total);
  const L = (t.lines || []).map(l => {
    const p = n_(l.p), ref = p || n_(l.r); let kg = n_(l.kg), m = n_(l.m);
    if (!m && kg) m = kg * p;
    if (!kg && m && ref) kg = m / ref;
    return { n: String(l.n || ''), u: l.u || '斤', p: p, ref: ref, c: n_(l.c), kg: kg, m: m };
  });
  let ls = L.reduce((a, l) => a + l.m, 0);
  if (!ls && L.length) {
    for (const l of L) { l.m = tot / L.length; if (!l.kg && l.ref) l.kg = l.m / l.ref; }
    ls = tot;
  }
  const f = ls ? tot / ls : 0;
  const per = {}; let kg = 0;
  for (const l of L) {
    const r = l.m * f;
    const o = per[l.n] || (per[l.n] = { kg: 0, rev: 0, gm: 0, unk: 0, u: l.u });
    o.kg += l.kg; o.rev += r;
    if (l.c && !l.kg) o.unk += r; else o.gm += r - l.kg * l.c;
    if (l.u === '斤') kg += l.kg;
  }
  const x = t.pay === '轉帳';
  return { rev: tot, kg: kg, per: per, cash: x ? 0 : tot, xfer: x ? tot : 0 };
}

/** 舊版（按品項記一整天）留下的銷售、進貨與雜支 */
function dayCalc_(d) {
  let rev = 0, buy = 0;
  if (d) {
    for (const it of (d.items || [])) {
      const r = (d.rows && d.rows[it.id]) || {};
      rev += n_(r.s) * n_(it.p) + n_(r.m);
      buy += n_(r.b) * n_(it.c);
    }
  }
  return { rev: rev, buy: buy, misc: d ? n_(d.misc) : 0 };
}

/* ---------- 讀資料 ---------- */
function records_() {
  const v = dataSheet_().getDataRange().getValues();
  const r = { settings: null, days: {} };
  for (let i = 1; i < v.length; i++) {
    const k = String(v[i][0]);
    let o;
    try { o = JSON.parse(v[i][1]); } catch (_) { continue; }
    if (k === 'settings/main') r.settings = o;
    else if (k.indexOf('days/') === 0) r.days[k.slice(5)] = o;
  }
  return r;
}

function txAll_() {
  const s = txSheet_();
  const last = s.getLastRow();
  if (last < 2) return [];
  const out = [];
  for (const row of s.getRange(2, 9, last - 1, 1).getValues()) {
    try { const t = JSON.parse(row[0]); if (t && t.id && t.date) out.push(t); } catch (_) {}
  }
  return out;
}

/* ---------- 網頁 API ---------- */
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const tx = txAll_();
  if (p.only) return out_({ tx: tx.filter(t => t.date === p.only) });
  const since = p.since || '';
  const r = records_();
  const res = { settings: r.settings, days: r.days, tx: [], agg: {}, since: since };
  const rd = x => Math.round(x * 100) / 100;
  for (const t of tx) {
    if (!since || t.date >= since) { res.tx.push(t); continue; }
    const c = txCalc_(t);
    const a = res.agg[t.date] || (res.agg[t.date] = { rev: 0, n: 0, cash: 0, xfer: 0, per: {} });
    a.rev += c.rev; a.n++; a.cash += c.cash; a.xfer += c.xfer;
    for (const k in c.per) {
      const o = a.per[k] || (a.per[k] = { kg: 0, rev: 0, gm: 0, unk: 0, u: c.per[k].u });
      o.kg += c.per[k].kg; o.rev += c.per[k].rev; o.gm += c.per[k].gm; o.unk += c.per[k].unk;
    }
  }
  for (const d in res.agg) for (const k in res.agg[d].per) {
    const o = res.agg[d].per[k]; o.kg = rd(o.kg); o.rev = rd(o.rev); o.gm = rd(o.gm); o.unk = rd(o.unk);
  }
  return out_(res);
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (_) { return out_({ ok: false, err: 'bad json' }); }
  const k = String(b.path || '');
  const isTx = /^tx\/[\w-]{1,40}$/.test(k);
  if (!(k === 'settings/main' || /^days\/\d{4}-\d{2}-\d{2}$/.test(k) || isTx) || !b.data) {
    return out_({ ok: false, err: 'bad path' });
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (isTx) return out_(saveTx_(k.slice(3), b.data));
    const s = dataSheet_();
    const keys = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => String(r[0]));
    const i = keys.indexOf(k);
    const row = [k, JSON.stringify(b.data), new Date()];
    if (i >= 0) s.getRange(i + 1, 1, 1, 3).setValues([row]);
    else s.appendRow(row);
    if (k.indexOf('days/') === 0) summary_(k.slice(5));
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: true });
}

function saveTx_(id, t) {
  const s = txSheet_();
  const f = s.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
  const row = f ? f.getRow() : 0;
  let oldDate = null;
  if (row) { try { oldDate = JSON.parse(s.getRange(row, 9).getValue()).date; } catch (_) {} }
  if (t.del) {
    if (row) s.deleteRow(row);
    if (oldDate) summary_(oldDate);
    return { ok: true };
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(t.date)) || !(n_(t.total) > 0)) return { ok: false, err: 'bad tx' };
  t.id = id;
  t.lines = (t.lines || []).slice(0, 30);
  const c = txCalc_(t);
  const desc = t.lines.map(l => {
    let x = String(l.n || '');
    if (n_(l.kg)) x += ' ' + n_(l.kg) + (l.u || '斤');
    if (n_(l.m)) x += ' $' + Math.round(n_(l.m));
    return x;
  }).join('、') || '（只記金額）';
  const vals = [id, t.date, Utilities.formatDate(new Date(n_(t.at) || Date.now()), TZ, 'HH:mm'),
    Math.round(n_(t.total)), t.pay === '轉帳' ? '轉帳' : '現金', safe_(desc),
    Math.round(c.kg * 100) / 100, safe_(t.note || ''), JSON.stringify(t)];
  if (row) s.getRange(row, 1, 1, 9).setValues([vals]);
  else s.appendRow(vals);
  summary_(t.date);
  if (oldDate && oldDate !== t.date) summary_(oldDate);
  return { ok: true };
}

/* ---------- 每日總表 ---------- */
function statRow_(date, day, txs) {
  const d = dayCalc_(day);
  let rev = d.rev, cash = 0, xfer = 0, n = 0;
  for (const t of txs) { const c = txCalc_(t); rev += c.rev; cash += c.cash; xfer += c.xfer; n++; }
  return [date, Math.round(rev), Math.round(cash), Math.round(xfer), n, Math.round(d.buy), d.misc,
    Math.round(rev - d.buy - d.misc), safe_((day && day.note) || '')];
}

function summary_(date) {
  const s = summarySheet_();
  const head = s.getRange(1, 1, 1, SUM_HEAD.length).getValues()[0].map(String);
  if (head.join('|') !== SUM_HEAD.join('|')) { rebuildSummary_(); return; }
  const day = records_().days[date];
  const row = statRow_(date, day, txAll_().filter(t => t.date === date));
  const dates = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => String(r[0]));
  const i = dates.indexOf(date);
  if (i >= 0) s.getRange(i + 1, 1, 1, SUM_HEAD.length).setValues([row]);
  else {
    s.appendRow(row);
    const last = s.getLastRow();
    if (last > 2) s.getRange(2, 1, last - 1, SUM_HEAD.length).sort(1);
  }
}

/** 整張每日總表重算（setup 會呼叫；舊版格式也會自動換成新格式）。 */
function rebuildSummary_() {
  const s = summarySheet_();
  const days = records_().days;
  const by = {};
  for (const t of txAll_()) (by[t.date] = by[t.date] || []).push(t);
  const dates = Object.keys(Object.assign({}, days, by)).sort();
  const rows = dates.map(d => statRow_(d, days[d], by[d] || []));
  s.clear();
  s.getRange('A:A').setNumberFormat('@');
  s.getRange(1, 1, 1, SUM_HEAD.length).setValues([SUM_HEAD]);
  if (rows.length) s.getRange(2, 1, rows.length, SUM_HEAD.length).setValues(rows);
  s.setFrozenRows(1);
}
