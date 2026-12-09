/**
 * 二哥鮮牛肉記帳：Google 試算表後端
 * 貼到「擴充功能 → Apps Script」裡，取代原本的內容。
 * 帳本資料存在「資料」工作表（給網頁用，請不要手動改），
 * 「每日總表」是給人看的，每次記帳會自動更新。
 */
const DATA = '資料';
const SUMMARY = '每日總表';

const DEFAULT_SETTINGS = {
  items: [
    { id: 'chuck', n: '板腱肉', c: 305, p: 630 },
    { id: 'ribfinger', n: '牛肋條', c: 282, p: 420 },
    { id: 'shank', n: '牛腱', c: 175, p: 320 },
    { id: 'tripe', n: '牛肚', c: 162, p: 320 },
    { id: 'tendon', n: '牛筋', c: 150, p: 320 },
    { id: 'ribless', n: '無骨牛小排', c: 560, p: 930 },
    { id: 'ribbone', n: '帶骨牛小排', c: 390, p: 600 }
  ],
  fixed: [
    { n: '攤位租金', a: 0 }, { n: '水費', a: 0 }, { n: '電費', a: 0 }, { n: '清潔費', a: 0 }
  ]
};

/** 第一次請手動執行這個函式（會要求授權），它會建好工作表與價目表。 */
function setup() {
  dataSheet_();
  summarySheet_();
  const s = dataSheet_();
  const keys = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => String(r[0]));
  if (keys.indexOf('settings/main') < 0) {
    s.appendRow(['settings/main', JSON.stringify(DEFAULT_SETTINGS), new Date()]);
  }
}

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

function summarySheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SUMMARY);
  if (!s) {
    s = ss.insertSheet(SUMMARY);
    s.appendRow(['日期', '營業額', '進貨', '雜支', '當日結餘', '備註']);
    s.getRange('A:A').setNumberFormat('@');
    s.setFrozenRows(1);
  }
  return s;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const v = dataSheet_().getDataRange().getValues();
  const r = { settings: null, days: {} };
  for (let i = 1; i < v.length; i++) {
    const k = String(v[i][0]);
    let o;
    try { o = JSON.parse(v[i][1]); } catch (_) { continue; }
    if (k === 'settings/main') r.settings = o;
    else if (k.indexOf('days/') === 0) r.days[k.slice(5)] = o;
  }
  return out_(r);
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (_) { return out_({ ok: false, err: 'bad json' }); }
  const k = String(b.path || '');
  if (!(k === 'settings/main' || /^days\/\d{4}-\d{2}-\d{2}$/.test(k)) || !b.data) {
    return out_({ ok: false, err: 'bad path' });
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const s = dataSheet_();
    const keys = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => String(r[0]));
    const i = keys.indexOf(k);
    const row = [k, JSON.stringify(b.data), new Date()];
    if (i >= 0) s.getRange(i + 1, 1, 1, 3).setValues([row]);
    else s.appendRow(row);
    if (k.indexOf('days/') === 0) summary_(k.slice(5), b.data);
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: true });
}

function summary_(date, d) {
  const n = x => { const v = parseFloat(x); return isFinite(v) ? v : 0; };
  let rev = 0, buy = 0;
  for (const it of (d.items || [])) {
    const r = (d.rows && d.rows[it.id]) || {};
    rev += n(r.s) * n(it.p) + n(r.m);
    buy += n(r.b) * n(it.c);
  }
  const misc = n(d.misc);
  const s = summarySheet_();
  const dates = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => String(r[0]));
  const row = [date, Math.round(rev), Math.round(buy), misc, Math.round(rev - buy - misc), d.note || ''];
  const i = dates.indexOf(date);
  if (i >= 0) s.getRange(i + 1, 1, 1, 6).setValues([row]);
  else {
    s.appendRow(row);
    const last = s.getLastRow();
    if (last > 2) s.getRange(2, 1, last - 1, 6).sort(1);
  }
}
