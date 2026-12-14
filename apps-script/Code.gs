/**
 * 9atool 統計後端（Google Apps Script）
 *
 * 接收網頁送來的紀錄，存到這份試算表：
 *   - 「評估紀錄」：每次送出跌倒評估一筆（時間、床號、住院序號、評估時機、分數、判讀、勾選項目）
 *   - 「開啟紀錄」：每次開啟網頁一筆（算使用頻率；分復健項目、跌倒評估兩頁）
 *   - 「統計」：自動彙整的表格（依床號、依住院序號、依評估時機、每日開啟與評估次數）
 *
 * 設定方式見 apps-script/README.md。
 */

const SHEET_FALL = "評估紀錄";
const SHEET_OPEN = "開啟紀錄";
const SHEET_STATS = "統計";

const FALL_HEADERS = ["時間", "日期", "床號", "住院序號", "評估時機", "高跌評估總分", "判讀", "高跌評估項目", "易跌藥物", "專科再評估項目"];
const OPEN_HEADERS = ["時間", "日期", "在 LINE 裡開啟", "頁面"];
const PAGE_NAMES = { rehab: "復健項目", fall: "跌倒評估" };

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents);
    const now = new Date();
    const day = Utilities.formatDate(now, "Asia/Taipei", "yyyy-MM-dd");

    if (data.type === "fall") {
      sheet_(SHEET_FALL, FALL_HEADERS).appendRow([
        now, day,
        text_(data.bed), text_(data.admission), text_(data.timing),
        Number(data.total) || 0, text_(data.label),
        text_(data.main), text_(data.meds), text_(data.addons),
      ]);
    } else if (data.type === "open") {
      sheet_(SHEET_OPEN, OPEN_HEADERS).appendRow([now, day, data.inLine ? "是" : "否", PAGE_NAMES[data.page] || text_(data.page)]);
    }
    return ContentService.createTextOutput("ok");
  } catch (err) {
    return ContentService.createTextOutput("error: " + err);
  } finally {
    lock.releaseLock();
  }
}

/** 第一次使用時在編輯器裡執行一次：建立三個工作表與統計公式。 */
function setup() {
  sheet_(SHEET_FALL, FALL_HEADERS);
  sheet_(SHEET_OPEN, OPEN_HEADERS);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const st = ss.getSheetByName(SHEET_STATS) || ss.insertSheet(SHEET_STATS);
  st.clear();

  const F = "'" + SHEET_FALL + "'";
  const O = "'" + SHEET_OPEN + "'";
  const blocks = [
    ["依床號（評估次數、最近一次）",
     `=QUERY(${F}!A:J,"select C, count(A), max(A) where C is not null group by C order by C label count(A) '評估次數', max(A) '最近一次'",1)`],
    ["依住院序號（評估次數、最近一次）",
     `=QUERY(${F}!A:J,"select D, count(A), max(A) where D is not null group by D order by max(A) desc label count(A) '評估次數', max(A) '最近一次'",1)`],
    ["依評估時機（次數）",
     `=QUERY(${F}!A:J,"select E, count(A) where E is not null group by E order by count(A) desc label count(A) '次數'",1)`],
    ["每日評估次數",
     `=QUERY(${F}!A:J,"select B, count(A) where B is not null group by B order by B desc label count(A) '評估次數'",1)`],
    ["每日開啟次數（使用頻率）",
     `=QUERY(${O}!A:D,"select B, count(A) where B is not null group by B order by B desc label count(A) '開啟次數'",1)`],
    ["各頁面開啟次數",
     `=QUERY(${O}!A:D,"select D, count(A) where D is not null group by D order by count(A) desc label count(A) '開啟次數'",1)`],
  ];

  // 每個統計表佔三欄，橫向排開
  blocks.forEach(([title, formula], i) => {
    const col = 1 + i * 4;
    st.getRange(1, col).setValue(title).setFontWeight("bold");
    st.getRange(2, col).setFormula(formula);
  });
  st.getRange(1, 1, 1, blocks.length * 4).setBackground("#eef6ff");
  st.setFrozenRows(1);
}

function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#eef6ff");
    sh.setFrozenRows(1);
    // 床號、住院序號存成文字，避免開頭的 0 被吃掉
    sh.getRange("C:D").setNumberFormat("@");
  }
  return sh;
}

// 存進試算表的值一律當文字，開頭是 = + - @ 的加上單引號，避免被當成公式
function text_(v) {
  const s = v == null ? "" : String(v).slice(0, 500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
