/**
 * 25時、沒有人的自習室。 — Google Sheets 雲端紀錄後端 (Apps Script)
 *
 * 使用方式：
 * 1. 在 Google Drive 建立一個新的 Google 試算表（例如命名為「Nightcord 複習紀錄」）。
 * 2. 點選上方選單「擴充功能」➔「Apps Script」。
 * 3. 將這份程式碼完整貼上並存檔（Ctrl+S）。
 * 4. 點選右上角「部署」➔「新增部署作業」➔ 類型選「網頁應用程式」。
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 5. 按下「部署」並授權，複製產生的「網頁應用程式網址 (URL)」。
 * 6. 把網址貼進 index.html 裡的 `const GAS_WEB_APP_URL = "貼在這裡";` 即可！
 */

const SHEET_NAME = "NightcordLogs";
const HEADERS = [
  "timestamp", "user_id", "date", "time",
  "exam", "subject", "score", "total", "seconds", "flag"
];

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * 接收前端傳來的單筆測驗紀錄並寫入試算表
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const data = JSON.parse(raw);

    const userId = String(data.user_id || "guest").trim();
    const date = String(data.date || "").trim();
    const time = String(data.time || "").trim();
    const exam = String(data.exam || "").trim();
    const subject = String(data.subject || "").trim();
    const score = Number(data.score || 0);
    const total = Number(data.total || 0);
    const seconds = Number(data.seconds || 0);
    const flag = seconds < 30 ? "作答過快" : "正常";

    const sheet = getOrCreateSheet_();
    sheet.appendRow([
      new Date(),
      userId,
      date,
      time,
      exam,
      subject,
      score,
      total,
      seconds,
      flag
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok", user_id: userId }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * 依 user_id 讀取該使用者的歷史打卡紀錄（支援跨裝置同步）
 * 呼叫範例：GET <WEB_APP_URL>?user_id=chen29
 */
function doGet(e) {
  try {
    const userId = String((e && e.parameter && e.parameter.user_id) || "").trim();
    if (!userId) {
      return ContentService
        .createTextOutput(JSON.stringify({ status: "error", message: "missing user_id" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const sheet = getOrCreateSheet_();
    const values = sheet.getDataRange().getValues();
    const records = [];

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      if (String(row[1]).trim() === userId) {
        let dateStr = row[2];
        if (dateStr instanceof Date) {
          dateStr = Utilities.formatDate(dateStr, Session.getScriptTimeZone(), "yyyy-MM-dd");
        }
        records.push({
          user_id: String(row[1]).trim(),
          date: String(dateStr).trim(),
          time: String(row[3] || "").trim(),
          exam: String(row[4] || "").trim(),
          subject: String(row[5] || "").trim(),
          score: Number(row[6] || 0),
          total: Number(row[7] || 0),
          seconds: Number(row[8] || 0)
        });
      }
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok", user_id: userId, records: records }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
