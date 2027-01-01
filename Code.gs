/**
 * Google Apps Script — ตัวกลางซิงก์ข้อมูลแบบเรียลไทม์สำหรับแอพ "กระเป๋าตังค์ส่วนตัว"
 * เชื่อมต่อกับ Google Sheet: รายรับรายจ่าย
 * ID: 10MTZD7HdUpd5P8u86vtXjTyoCRwEnH37VI6PPp00JI4
 *
 * วิธีติดตั้ง (ทำครั้งเดียว):
 * 1. เปิด Google Sheet ของคุณ > เมนู "ส่วนขยาย" (Extensions) > "Apps Script"
 * 2. ลบโค้ดเดิมทั้งหมด แล้ววางโค้ดไฟล์นี้แทนที่ กด Save (Ctrl+S)
 * 3. กด "ทำให้ใช้งานได้" (Deploy) > "การทำให้ใช้งานได้รายการใหม่" (New deployment)
 * 4. เลือกประเภทเป็น "เว็บแอป" (Web app)
 *    - ดำเนินการในฐานะ (Execute as): ฉัน (Me)
 *    - ผู้ที่มีสิทธิ์เข้าถึง (Who has access): ทุกคน (Anyone)
 * 5. กด Deploy แล้วอนุญาตสิทธิ์ จากนั้นคัดลอก URL (ลงท้ายด้วย /exec)
 *    ไปวางในแท็บ "Google Sheets & เครื่องมือ" ของแอพ
 */

const CONFIG = {
  SPREADSHEET_ID: '10MTZD7HdUpd5P8u86vtXjTyoCRwEnH37VI6PPp00JI4',
  SHEET_TX: 'รายการ',
  SHEET_CAT: 'หมวดหมู่',
  SHEET_WALLET: 'กระเป๋าเงิน',
  // ตั้งรหัสผ่านลับเพิ่มความปลอดภัยได้ (ต้องกรอกให้ตรงกันในแอพ) หากไม่ต้องการให้เว้นว่าง ''
  API_TOKEN: '',
};

const TX_HEADERS = ['ID', 'วันที่', 'ประเภท', 'หมวดหมู่', 'กระเป๋าเงิน', 'รายละเอียด', 'จำนวนเงิน', 'หมายเหตุ', 'แท็ก'];
const CAT_HEADERS = ['ประเภท', 'ชื่อหมวดหมู่', 'งบรายเดือน (บาท)', 'ไอคอน'];
const WALLET_HEADERS = ['รหัส', 'ชื่อกระเป๋าเงิน', 'ประเภท', 'ยอดยกมาเริ่มต้น'];

function getSpreadsheet_() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (err) {}
  return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
}

function getOrCreateSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  if (sh.getLastRow() === 0 && headers && headers.length) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function isAuthorized_(token) {
  if (!CONFIG.API_TOKEN) return true;
  return String(token || '') === String(CONFIG.API_TOKEN);
}

function formatDateCell_(val) {
  if (val instanceof Date) {
    const tz = Session.getScriptTimeZone() || 'Asia/Bangkok';
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return String(val || '').trim();
}

function readTransactions_(ss) {
  const sh = getOrCreateSheet_(ss, CONFIG.SHEET_TX, TX_HEADERS);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const rows = sh.getRange(2, 1, lastRow - 1, 9).getValues();
  const list = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] && !r[5] && !r[6]) continue;
    const type = String(r[2] || 'รายจ่าย');
    const rawWallet = String(r[4] || '');
    const isTrf = type === 'โอนเงิน';
    const wParts = isTrf && rawWallet.indexOf('->') >= 0 ? rawWallet.split('->') : [rawWallet, ''];
    list.push({
      id: String(r[0] || ('TX-' + (i + 1))),
      date: formatDateCell_(r[1]),
      type: type,
      category: String(r[3] || 'อื่นๆ'),
      wallet: String(wParts[0] || 'เงินสด'),
      toWallet: String(wParts[1] || ''),
      title: String(r[5] || ''),
      amount: Number(r[6]) || 0,
      note: String(r[7] || ''),
      tag: String(r[8] || ''),
    });
  }
  return list;
}

function readCategories_(ss) {
  const sh = getOrCreateSheet_(ss, CONFIG.SHEET_CAT, CAT_HEADERS);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const rows = sh.getRange(2, 1, lastRow - 1, 4).getValues();
  return rows
    .filter(r => r[1])
    .map(r => ({
      type: String(r[0] || 'รายจ่าย'),
      name: String(r[1]),
      budget: Number(r[2]) || 0,
      icon: String(r[3] || '🏷️'),
    }));
}

function readWallets_(ss) {
  const sh = getOrCreateSheet_(ss, CONFIG.SHEET_WALLET, WALLET_HEADERS);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const rows = sh.getRange(2, 1, lastRow - 1, 4).getValues();
  return rows
    .filter(r => r[1])
    .map(r => ({
      id: String(r[0] || ('w_' + Math.random().toString(36).slice(2, 7))),
      name: String(r[1]),
      kind: String(r[2] || 'เงินสด'),
      initial: Number(r[3]) || 0,
    }));
}

function txToRow_(tx) {
  const wal = tx.type === 'โอนเงิน' ? (tx.wallet + '->' + (tx.toWallet || '')) : (tx.wallet || '');
  return [
    String(tx.id || ''),
    String(tx.date || ''),
    String(tx.type || 'รายจ่าย'),
    String(tx.category || 'อื่นๆ'),
    String(wal),
    String(tx.title || ''),
    Number(tx.amount) || 0,
    String(tx.note || ''),
    String(tx.tag || ''),
  ];
}

/**
 * HTTP GET:
 * - เปิดในเบราว์เซอร์มือถือ/คอมโดยตรง (ไม่มี ?action=...) -> แสดงหน้าแอพ Index.html ทันที!
 * - เรียกแบบ API (?action=ping หรือ ?action=pull) -> ส่งคืนข้อมูล JSON
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!params.action) {
      return HtmlService.createHtmlOutputFromFile('Index')
        .setTitle('กระเป๋าตังค์ส่วนตัว — รายรับ-รายจ่าย')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no, viewport-fit=cover')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (!isAuthorized_(params.token)) {
      return jsonOutput_({ ok: false, error: 'Unauthorized: API token ไม่ถูกต้อง' });
    }
    const action = params.action;
    const ss = getSpreadsheet_();

    if (action === 'ping') {
      const txCount = Math.max(0, getOrCreateSheet_(ss, CONFIG.SHEET_TX, TX_HEADERS).getLastRow() - 1);
      return jsonOutput_({
        ok: true,
        spreadsheetTitle: ss.getName(),
        txCount: txCount,
        timestamp: new Date().toISOString(),
      });
    }

    return jsonOutput_({
      ok: true,
      spreadsheetTitle: ss.getName(),
      transactions: readTransactions_(ss),
      categories: readCategories_(ss),
      wallets: readWallets_(ss),
      timestamp: new Date().toISOString(),
    });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

/**
 * ฟังก์ชันสำหรับเรียกตรงจากแอพมือถือผ่าน google.script.run (ไม่ต้องตั้ง URL / ไม่มีปัญหา CORS)
 */
function gsPullAll() {
  const ss = getSpreadsheet_();
  return {
    ok: true,
    spreadsheetTitle: ss.getName(),
    transactions: readTransactions_(ss),
    categories: readCategories_(ss),
    wallets: readWallets_(ss),
    timestamp: new Date().toISOString(),
  };
}

function gsUpsertTx(tx) {
  const res = doPost({ postData: { contents: JSON.stringify({ action: 'upsert', transaction: tx, token: CONFIG.API_TOKEN }) } });
  return JSON.parse(res.getContent());
}

function gsDeleteTx(id) {
  const res = doPost({ postData: { contents: JSON.stringify({ action: 'delete', id: id, token: CONFIG.API_TOKEN }) } });
  return JSON.parse(res.getContent());
}

function gsSyncAll(payload) {
  const res = doPost({ postData: { contents: JSON.stringify({ action: 'sync_all', ...payload, token: CONFIG.API_TOKEN }) } });
  return JSON.parse(res.getContent());
}

/**
 * HTTP POST: รับข้อมูลแบบ JSON (ส่งด้วย Content-Type: text/plain เพื่อหลีกเลี่ยง CORS preflight)
 * รองรับ action: upsert | delete | sync_all
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);

    if (!isAuthorized_(body.token)) {
      return jsonOutput_({ ok: false, error: 'Unauthorized: API token ไม่ถูกต้อง' });
    }

    const ss = getSpreadsheet_();
    const txSheet = getOrCreateSheet_(ss, CONFIG.SHEET_TX, TX_HEADERS);
    const action = body.action || 'upsert';

    if (action === 'upsert' && body.transaction) {
      const tx = body.transaction;
      const rowData = txToRow_(tx);
      const lastRow = txSheet.getLastRow();
      let foundRow = -1;
      if (lastRow >= 2) {
        const ids = txSheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < ids.length; i++) {
          if (String(ids[i][0]) === String(tx.id)) {
            foundRow = i + 2;
            break;
          }
        }
      }
      if (foundRow > 0) {
        txSheet.getRange(foundRow, 1, 1, 9).setValues([rowData]);
      } else {
        txSheet.appendRow(rowData);
      }
      return jsonOutput_({ ok: true, action: 'upsert', id: tx.id, updated: foundRow > 0 });
    }

    if (action === 'delete' && body.id) {
      const lastRow = txSheet.getLastRow();
      let deleted = false;
      if (lastRow >= 2) {
        const ids = txSheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = ids.length - 1; i >= 0; i--) {
          if (String(ids[i][0]) === String(body.id)) {
            txSheet.deleteRow(i + 2);
            deleted = true;
            break;
          }
        }
      }
      return jsonOutput_({ ok: true, action: 'delete', id: body.id, deleted: deleted });
    }

    if (action === 'sync_all') {
      const txs = Array.isArray(body.transactions) ? body.transactions : [];
      const lastRow = txSheet.getLastRow();
      if (lastRow >= 2) {
        txSheet.getRange(2, 1, lastRow - 1, 9).clearContent();
      }
      if (txs.length > 0) {
        const rows = txs.map(txToRow_);
        txSheet.getRange(2, 1, rows.length, 9).setValues(rows);
      }

      if (Array.isArray(body.categories) && body.categories.length > 0) {
        const catSheet = getOrCreateSheet_(ss, CONFIG.SHEET_CAT, CAT_HEADERS);
        const catLast = catSheet.getLastRow();
        if (catLast >= 2) catSheet.getRange(2, 1, catLast - 1, 4).clearContent();
        const catRows = body.categories.map(c => [c.type || 'รายจ่าย', c.name || '', Number(c.budget) || 0, c.icon || '🏷️']);
        catSheet.getRange(2, 1, catRows.length, 4).setValues(catRows);
      }

      if (Array.isArray(body.wallets) && body.wallets.length > 0) {
        const walSheet = getOrCreateSheet_(ss, CONFIG.SHEET_WALLET, WALLET_HEADERS);
        const walLast = walSheet.getLastRow();
        if (walLast >= 2) walSheet.getRange(2, 1, walLast - 1, 4).clearContent();
        const walRows = body.wallets.map(w => [w.id || '', w.name || '', w.kind || 'เงินสด', Number(w.initial) || 0]);
        walSheet.getRange(2, 1, walRows.length, 4).setValues(walRows);
      }

      return jsonOutput_({
        ok: true,
        action: 'sync_all',
        txCount: txs.length,
        timestamp: new Date().toISOString(),
      });
    }

    return jsonOutput_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    lock.releaseLock();
  }
}

/**
 * เพิ่มเมนูช่วยเช็คในหน้า Google Sheets
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('💰 กระเป๋าตังค์ส่วนตัว')
    .addItem('ตรวจสอบจำนวนรายการ', 'showTxCount_')
    .addToUi();
}

function showTxCount_() {
  const ss = getSpreadsheet_();
  const count = readTransactions_(ss).length;
  SpreadsheetApp.getUi().alert('จำนวนรายการทั้งหมดในแท็บ "' + CONFIG.SHEET_TX + '": ' + count + ' รายการ');
}
