/**
 * 進貨掃條碼 — Google Apps Script 後端
 * 貼到試算表的「擴充功能 → Apps Script」，再部署成網頁應用程式。
 *
 * GET  ?action=list&key=...             → 回傳所有品項（JSON）
 * POST {action:'save', key, row, id, barcode, force}  → 寫入國際條碼
 */

// 分頁名稱；留空 = 第一個分頁
const SHEET_NAME = '';
// 簡單通行碼：手機網頁設定裡要填一樣的值。留空 = 不檢查（任何拿到網址的人都能寫入）
const ACCESS_KEY = '';

const COL = {
  id: '料件編號',
  name: '品名',
  spec: '規格',
  qty: '庫存數量',
  po: '採購單號',
  poItem: '採購項次',
  vendor: '廠商簡稱',
  barcode: '國際條碼',
};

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
    if (body.action !== 'save') throw new Error('未知的動作');
    return json_(saveBarcode_(body));
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
  if (!sh) throw new Error('找不到分頁：' + SHEET_NAME);
  return sh;
}

function headerIndex_(sh) {
  const header = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(s => s.trim());
  const idx = {};
  Object.keys(COL).forEach(k => {
    const i = header.indexOf(COL[k]);
    if (i < 0 && (k === 'id' || k === 'name' || k === 'barcode')) {
      throw new Error('第一列找不到欄位「' + COL[k] + '」');
    }
    idx[k] = i;
  });
  return idx;
}

function listItems_() {
  const sh = sheet_();
  const idx = headerIndex_(sh);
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

function saveBarcode_(body) {
  const row = Number(body.row);
  const barcode = String(body.barcode || '').trim();
  if (!row || row < 2) throw new Error('列號錯誤');
  if (!barcode) throw new Error('條碼是空的');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const idx = headerIndex_(sh);

    // 防呆：確認這一列還是同一個料件（避免有人插入/刪除列後寫錯位置）
    const currentId = String(sh.getRange(row, idx.id + 1).getDisplayValue()).trim();
    if (currentId !== String(body.id || '').trim()) {
      throw new Error('第 ' + row + ' 列的料件編號已變成「' + currentId + '」，請重新整理清單');
    }

    const cell = sh.getRange(row, idx.barcode + 1);
    const old = String(cell.getDisplayValue()).trim();

    if (!body.force) {
      if (old && old !== barcode) {
        return { ok: false, needConfirm: 'overwrite', old: old };
      }
      // 同一個條碼已經填在其他料件上 → 提醒
      const last = sh.getLastRow();
      const ids = sh.getRange(2, idx.id + 1, last - 1, 1).getDisplayValues();
      const codes = sh.getRange(2, idx.barcode + 1, last - 1, 1).getDisplayValues();
      const others = [];
      codes.forEach((c, i) => {
        const r = i + 2;
        if (r !== row && String(c[0]).trim() === barcode && String(ids[i][0]).trim() !== currentId) {
          others.push({ row: r, id: String(ids[i][0]).trim() });
        }
      });
      if (others.length) return { ok: false, needConfirm: 'duplicate', others: others };
    }

    cell.setNumberFormat('@'); // 以文字存，保留開頭的 0
    cell.setValue(barcode);
    return { ok: true, row: row, barcode: barcode, old: old };
  } finally {
    lock.releaseLock();
  }
}

function checkKey_(key) {
  if (ACCESS_KEY && String(key || '') !== ACCESS_KEY) throw new Error('通行碼錯誤');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
