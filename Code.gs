/**
 * 進貨掃條碼 — Google Apps Script 後端
 * 貼到試算表的「擴充功能 → Apps Script」，再部署成網頁應用程式。
 *
 * GET  ?action=list&key=...                                → 回傳所有品項（JSON）
 * POST {action:'save',  key, row, id, barcode, force, device}  → 寫入國際條碼
 * POST {action:'check', key, row, id, scanned, device}         → 核對條碼，結果寫入「核對」欄
 * device = {op: 操作人, name: 手機名稱, id: 手機編號, model: 機型}
 * 品項表會自動在最右邊加上「登錄人、登錄時間、核對、核對人、核對時間」欄。
 * 每次寫入／核對都會記一筆到「操作紀錄」工作表（含操作人、哪一支手機）。
 */

// 品項所在的分頁名稱；留空 = 第一個分頁
const SHEET_NAME = '';
// 操作紀錄寫到這個分頁（沒有會自動建立）
const LOG_SHEET = '操作紀錄';
// 簡單通行碼：手機網頁設定裡要填一樣的值。留空 = 不檢查（任何拿到網址的人都能寫入）
const ACCESS_KEY = '';
const TZ = 'Asia/Taipei';

const COL = {
  id: '料件編號',
  name: '品名',
  spec: '規格',
  qty: '庫存數量',
  po: '採購單號',
  poItem: '採購項次',
  vendor: '廠商簡稱',
  barcode: '國際條碼',
  // 以下幾欄沒有的話，第一次寫入／核對時會自動加在最右邊
  regBy: '登錄人',
  regAt: '登錄時間',
  check: '核對',
  checkBy: '核對人',
  checkAt: '核對時間',
};
const AUTO = ['regBy', 'regAt', 'check', 'checkBy', 'checkAt'];
const REQUIRED = ['id', 'name', 'barcode'];
const LOG_HEADER = ['時間', '操作人', '手機名稱', '手機編號', '機型', '動作', '列', '料件編號', '品名', '試算表條碼', '掃到條碼', '結果'];

function doGet(e) {
  try {
    checkKey_(e.parameter.key);
    return json_({ ok: true, items: listItems_() });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    checkKey_(body.key);
    if (body.action === 'save') return json_(withLock_(() => saveBarcode_(body)));
    if (body.action === 'check') return json_(withLock_(() => checkBarcode_(body)));
    throw new Error('未知的動作');
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

// ---------- 讀取 ----------

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
  if (!sh) throw new Error('找不到分頁：' + SHEET_NAME);
  return sh;
}

function headerIndex_(sh, createAuto) {
  const header = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(s => s.trim());
  const idx = {};
  Object.keys(COL).forEach(k => {
    idx[k] = header.indexOf(COL[k]);
    if (idx[k] < 0 && REQUIRED.indexOf(k) >= 0) throw new Error('第一列找不到欄位「' + COL[k] + '」');
  });
  const missing = createAuto ? AUTO.filter(k => idx[k] < 0) : [];
  if (missing.length) {
    const c = sh.getLastColumn() + 1;
    sh.getRange(1, c, 1, missing.length).setValues([missing.map(k => COL[k])]).setFontWeight('bold');
    missing.forEach((k, i) => { idx[k] = c - 1 + i; });
  }
  return idx;
}

function listItems_() {
  const sh = sheet_();
  // 一打開網頁讀清單，就把登錄人／核對等欄位建好
  const idx = withLock_(() => headerIndex_(sh, true));
  const last = sh.getLastRow();
  if (last < 2) return [];
  const values = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getDisplayValues();
  const items = [];
  values.forEach((r, i) => {
    if (!r[idx.id] && !r[idx.name]) return;
    const item = { row: i + 2 };
    Object.keys(idx).forEach(k => { item[k] = idx[k] >= 0 ? String(r[idx[k]]).trim() : ''; });
    items.push(item);
  });
  return items;
}

// ---------- 寫入條碼 ----------

function saveBarcode_(body) {
  const barcode = String(body.barcode || '').trim();
  if (!barcode) throw new Error('條碼是空的');
  const sh = sheet_();
  const idx = headerIndex_(sh, true);
  const t = target_(sh, idx, body);
  const d = device_(body.device);

  const cell = sh.getRange(t.row, idx.barcode + 1);
  const old = String(cell.getDisplayValue()).trim();

  if (!body.force) {
    if (old && old !== barcode) return { ok: false, needConfirm: 'overwrite', old: old };
    const others = findByBarcode_(sh, idx, barcode, t.row).filter(o => o.id !== t.id);
    if (others.length) return { ok: false, needConfirm: 'duplicate', others: others };
  }

  cell.setNumberFormat('@'); // 以文字存，保留開頭的 0
  cell.setValue(barcode);
  const at = now_();
  setText_(sh, t.row, idx.regBy, d.op);
  setText_(sh, t.row, idx.regAt, at);
  // 條碼換了，舊的核對結果就不算數
  if (old !== barcode) ['check', 'checkBy', 'checkAt'].forEach(k => setText_(sh, t.row, idx[k], ''));

  log_(body.device, old ? (old === barcode ? '寫入條碼（相同）' : '覆蓋條碼') : '寫入條碼', t, old, barcode, '');
  return { ok: true, row: t.row, barcode: barcode, old: old, regBy: d.op, regAt: at };
}

// ---------- 核對條碼 ----------

function checkBarcode_(body) {
  const scanned = String(body.scanned || '').trim();
  if (!scanned) throw new Error('條碼是空的');
  const sh = sheet_();
  const idx = headerIndex_(sh, true);
  const t = target_(sh, idx, body);

  const sheetCode = String(sh.getRange(t.row, idx.barcode + 1).getDisplayValue()).trim();
  let status, label;
  if (!sheetCode) { status = 'empty'; label = '⚠️ 試算表無條碼'; }
  else if (norm_(sheetCode) === norm_(scanned)) { status = 'match'; label = '✅ 一致'; }
  else { status = 'mismatch'; label = '❌ 不一致'; }

  const d = device_(body.device);
  const text = label + (status !== 'match' ? '（掃到 ' + scanned + '）' : '');
  const at = now_();
  setText_(sh, t.row, idx.check, text);
  setText_(sh, t.row, idx.checkBy, d.op);
  setText_(sh, t.row, idx.checkAt, at);

  const foundIn = status === 'match' ? [] : findByBarcode_(sh, idx, scanned, t.row);
  log_(body.device, '核對', t, sheetCode, scanned,
    label + (foundIn.length ? '（此條碼在：' + foundIn.map(o => '第' + o.row + '列 ' + o.id).join('、') + '）' : ''));

  return { ok: true, status: status, sheetBarcode: sheetCode, check: text, checkBy: d.op, checkAt: at, foundIn: foundIn };
}

// ---------- 共用 ----------

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// 找到要寫的那一列，並確認料件編號沒變（避免有人插入/刪除列後寫錯位置）
function target_(sh, idx, body) {
  const row = Number(body.row);
  if (!row || row < 2) throw new Error('列號錯誤');
  const r = sh.getRange(row, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const id = String(r[idx.id]).trim();
  if (id !== String(body.id || '').trim()) {
    throw new Error('第 ' + row + ' 列的料件編號已變成「' + id + '」，請按 ↻ 重新整理清單');
  }
  return { row: row, id: id, name: String(r[idx.name]).trim() };
}

function findByBarcode_(sh, idx, code, exceptRow) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getDisplayValues();
  const n = norm_(code), out = [];
  vals.forEach((r, i) => {
    if (i + 2 !== exceptRow && norm_(r[idx.barcode]) === n && n) {
      out.push({ row: i + 2, id: String(r[idx.id]).trim(), name: String(r[idx.name]).trim() });
    }
  });
  return out;
}

// UPC-A（12 碼）和前面補 0 的 EAN-13 視為同一個
function norm_(s) {
  s = String(s || '').replace(/\s+/g, '');
  return /^\d{12}$/.test(s) ? '0' + s : s;
}

function device_(d) {
  d = d || {};
  return { op: String(d.op || '').slice(0, 40), name: String(d.name || '').slice(0, 40), id: String(d.id || '').slice(0, 20), model: String(d.model || '').slice(0, 60) };
}

// 以文字寫入一格（col 是 0 起算；-1 表示沒有這欄就略過）
function setText_(sh, row, col, v) {
  if (col < 0) return;
  sh.getRange(row, col + 1).setNumberFormat('@').setValue(String(v || ''));
}

function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm'); }

function log_(device, action, t, sheetCode, scanned, result) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let lg = ss.getSheetByName(LOG_SHEET);
  if (!lg) {
    lg = ss.insertSheet(LOG_SHEET);
    lg.getRange(1, 1, 1, LOG_HEADER.length).setValues([LOG_HEADER]).setFontWeight('bold');
    lg.setFrozenRows(1);
  }
  const d = device_(device);
  const row = [Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm:ss'), d.op, d.name, d.id, d.model,
    action, t.row, t.id, t.name, sheetCode || '', scanned || '', result || ''];
  // 全部以文字寫入，條碼才不會變成 4.71E+12
  lg.getRange(lg.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row.map(String)]);
}

function checkKey_(key) {
  if (ACCESS_KEY && String(key || '') !== ACCESS_KEY) throw new Error('通行碼錯誤');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
