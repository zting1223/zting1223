/**
 * 龍巖富岡｜入園登記 Google 試算表同步腳本 (Google Apps Script)
 *
 * 使用方式：
 * 1. 開啟一份新的 Google 試算表。
 * 2. 點選上方選單「擴充功能」>「Apps Script」。
 * 3. 清空編輯器原本的內容，將本檔案所有程式碼完整貼上並儲存。
 * 4. 點選右上角「部署」>「新增部署作業」：
 *    - 類型選擇「網頁應用程式」
 *    - 執行身分選擇「我」
 *    - 誰可以存取選擇「所有人」
 * 5. 按下「部署」並授權後，複製產生的「網頁應用程式網址」（結尾為 /exec）。
 * 6. 將該網址貼入 index.html 與 admin.html 中的 GOOGLE_SHEET_WEBAPP_URL 引號內即可。
 */

const TZ = 'Asia/Taipei'; // 一律使用台灣標準時間
const SHEET_NAME = '入園登記紀錄';
const HEADERS = ['登記編號', '登記時間', '身份', '營業處', '姓名', '手機', '業務人數', '訪客/客戶人數', '入園原因', '紀錄ID'];

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.openById('1FAFf9YHSV8xzP_ott9jpcjHV_s9GXO80gvKQD0X3NuU');
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const sheet = getOrCreateSheet_();
    const lastRow = sheet.getLastRow();
    const records = [];
    if (lastRow > 1) {
      const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
      for (let i = values.length - 1; i >= 0; i--) {
        const row = values[i];
        if (!row[4]) continue;
        records.push({
          code: String(row[0] || ''),
          timestamp: row[1] instanceof Date ? Utilities.formatDate(row[1], TZ, 'yyyy/MM/dd HH:mm:ss') : String(row[1] || '').replace(/^'/, ''),
          role: String(row[2] || ''),
          branch: row[3] === '-' ? '' : String(row[3] || ''),
          name: String(row[4] || ''),
          phone: String(row[5] || ''),
          salesCount: row[6] === '-' ? '' : row[6],
          count: Number(row[7]) || 0,
          reason: String(row[8] || ''),
          id: String(row[9] || ('row-' + (i + 2)))
        });
      }
    }
    return jsonResponse_({ ok: true, records: records });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse(e.postData.contents || '{}');
    const sheet = getOrCreateSheet_();

    if (body.action === 'append' && body.record) {
      const r = body.record;
      const now = new Date();
      const tz = TZ;
      const dateKey = Utilities.formatDate(now, tz, 'yyyyMMdd');
      const seq = String(Math.max(1, sheet.getLastRow())).padStart(3, '0');
      const code = '#' + dateKey + '-' + seq;

      sheet.appendRow([
        code,
        "'" + Utilities.formatDate(now, tz, 'yyyy/MM/dd HH:mm:ss'), // 以台灣時間為準存成文字，避免試算表時區再轉換
        r.role || '',
        r.role === '業務' ? (r.branch || '') : '-',
        r.name || '',
        "'" + String(r.phone || ''), // 保留開頭 0
        r.role === '業務' ? (r.salesCount != null ? r.salesCount : 1) : '-',
        r.count != null ? r.count : 0,
        r.reason || '',
        r.id || Utilities.getUuid()
      ]);

      return jsonResponse_({ ok: true, code: code });
    }

    if (body.action === 'delete' && body.id) {
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        const ids = sheet.getRange(2, 10, lastRow - 1, 1).getValues();
        for (let i = ids.length - 1; i >= 0; i--) {
          if (String(ids[i][0]) === String(body.id)) {
            sheet.deleteRow(i + 2);
            break;
          }
        }
      }
      return jsonResponse_({ ok: true });
    }

    if (body.action === 'clear') {
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        sheet.deleteRows(2, lastRow - 1);
      }
      return jsonResponse_({ ok: true });
    }

    return jsonResponse_({ ok: false, error: '未知的操作類型' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
