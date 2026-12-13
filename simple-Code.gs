/**
 * 二哥鮮牛肉：簡易每日記帳（Google 試算表後端）
 * 用一份「新的」Google 試算表，貼到「擴充功能 → Apps Script」，執行一次 setup，再部署成網頁應用程式。
 * 跟收銀版的試算表分開，互不影響。
 *
 * 工作表：
 *   每日記帳：一天一列（上午市、下午市、貨款、雜支），網頁存的會寫在這裡，也可以直接在這裡改數字
 *   設定：攤位名稱、每月固定支出（給網頁用，請不要手動改）
 */
const DAY = '每日記帳';
const SET = '設定';
const HEAD = ['日期', '上午市營收', '下午市營收', '當日營收', '貨款支出', '雜項支出', '當日結餘', '更新時間'];
const DEFAULT_SETTINGS = {
  name: '',
  fixed: [{ n: '攤位租金', a: 0 }, { n: '水費', a: 0 }, { n: '電費', a: 0 }, { n: '清潔費', a: 0 }]
};

/** 第一次（以及每次換新版 Code.gs 後）請手動執行這個函式。 */
function setup() {
  daySheet_();
  const s = setSheet_();
  if (s.getLastRow() < 2) s.appendRow(['settings/main', JSON.stringify(DEFAULT_SETTINGS), new Date()]);
}

function daySheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(DAY);
  if (!s) {
    s = ss.insertSheet(DAY, 0);
    s.appendRow(HEAD);
    s.getRange('A:A').setNumberFormat('@');
    s.setFrozenRows(1);
  }
  return s;
}

function setSheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SET);
  if (!s) {
    s = ss.insertSheet(SET);
    s.appendRow(['key', 'json', '更新時間']);
  }
  return s;
}

function n_(x) { const v = parseFloat(x); return isFinite(v) ? v : 0; }
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function dateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Taipei', 'yyyy-MM-dd');
  return String(v).trim();
}

function doGet() {
  const days = {};
  const s = daySheet_();
  const last = s.getLastRow();
  if (last >= 2) {
    for (const r of s.getRange(2, 1, last - 1, 6).getValues()) {
      const d = dateStr_(r[0]);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) continue;
      days[d] = { am: n_(r[1]), pm: n_(r[2]), buy: n_(r[4]), misc: n_(r[5]) };
    }
  }
  let settings = null;
  const t = setSheet_();
  if (t.getLastRow() >= 2) { try { settings = JSON.parse(t.getRange(2, 2).getValue()); } catch (_) {} }
  return out_({ ok: true, simple: 1, settings: settings || DEFAULT_SETTINGS, days: days });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (_) { return out_({ ok: false, err: 'bad json' }); }
  const k = String(b.path || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (k === 'sset' && b.data) {
      const t = setSheet_();
      const row = ['settings/main', JSON.stringify({ name: String(b.data.name || '').slice(0, 30), fixed: (b.data.fixed || []).slice(0, 30) }), new Date()];
      if (t.getLastRow() >= 2) t.getRange(2, 1, 1, 3).setValues([row]); else t.appendRow(row);
      return out_({ ok: true });
    }
    const m = k.match(/^sday\/(\d{4}-\d{2}-\d{2})$/);
    if (!m || !b.data) return out_({ ok: false, err: 'bad path' });
    const date = m[1], d = b.data;
    const am = n_(d.am), pm = n_(d.pm), buy = n_(d.buy), misc = n_(d.misc);
    const s = daySheet_();
    const dates = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => dateStr_(r[0]));
    const i = dates.indexOf(date);
    const empty = !am && !pm && !buy && !misc;
    if (empty) { if (i >= 1) s.deleteRow(i + 1); return out_({ ok: true }); }
    let r;
    if (i >= 1) r = i + 1;
    else {
      let j = dates.findIndex((x, n) => n >= 1 && x > date);
      if (j < 0) { r = s.getLastRow() + 1; }
      else { r = j + 1; s.insertRowBefore(r); }
    }
    s.getRange(r, 1, 1, HEAD.length).setValues([[date, am, pm, '', buy, misc, '', new Date()]]);
    s.getRange(r, 1).setNumberFormat('@').setValue(date);
    s.getRange(r, 4).setFormulaR1C1('=R[0]C[-2]+R[0]C[-1]');
    s.getRange(r, 7).setFormulaR1C1('=R[0]C[-3]-R[0]C[-2]-R[0]C[-1]');
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
