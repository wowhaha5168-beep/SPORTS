// ======================================================
// 單次性活動報名系統 - Google Apps Script
// 一個活動 = 一份報名表 = 一個 Google Sheet（不分月份）
// 標題／說明／開放截止時間／場次／每次報名人數上限，全部存在「設定」工作表，
// 由前端管理後台維護，這支程式不需要跟著改。
// ======================================================

// ⚠️ 請改成你自己的 Google Sheet ID（網址 /d/ 後面那一串）
const SHEET_ID = "1VZ06TQkiw1jgZJWopg1TszSwphJ5AD2LTAq069ZpU2g";

const SUMMARY_SHEET_NAME = "總表";

function doPost(e) {
  try {
    let data;
    if (e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    } else if (e.parameter && e.parameter.data) {
      data = JSON.parse(e.parameter.data);
    } else {
      return res({ error: "No data received" });
    }
    return handleAction(data);
  } catch (err) {
    return res({ error: err.message });
  }
}

function doGet(e) {
  try {
    let result = { status: "ok" };
    if (e.parameter && e.parameter.data) {
      const data = JSON.parse(e.parameter.data);
      const output = handleAction(data);
      const json = output.getContent();
      result = JSON.parse(json);
    }
    if (e.parameter && e.parameter.callback) {
      return ContentService
        .createTextOutput(`${e.parameter.callback}(${JSON.stringify(result)})`)
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return res(result);
  } catch (err) {
    return res({ error: err.message });
  }
}

function handleAction(data) {
  const action = data.action;
  if (action === "addReg")          return addReg(data);
  if (action === "updateReg")       return updateReg(data);
  if (action === "deleteReg")       return deleteReg(data);
  if (action === "getRegs")         return getRegs();
  if (action === "getPassword")     return getPassword();
  if (action === "savePassword")    return savePassword(data.password);
  if (action === "getEventTimes")   return getEventTimes();
  if (action === "saveEventTimes")  return saveEventTimes(data.openTime, data.closeTime);
  if (action === "getEventInfo")    return getEventInfo();
  if (action === "saveEventInfo")   return saveEventInfo(data.title, data.subtitle, data.description);
  if (action === "getGroupSize")    return getGroupSize();
  if (action === "saveGroupSize")   return saveGroupSize(data.maxGroupSize);
  if (action === "getItemsConfig")  return getItemsConfig();
  if (action === "saveItemsConfig") return saveItemsConfig(data.items);
  if (action === "getRequirePhone")  return getRequirePhone();
  if (action === "saveRequirePhone") return saveRequirePhone(data.requirePhone);
  return res({ error: "Unknown action" });
}

function getSpreadsheet() { return SpreadsheetApp.openById(SHEET_ID); }

// ──「設定」工作表欄位：
// A1/B1=密碼, A2/B2=開放時間, A3/B3=截止時間,
// A4/B4=活動標題, A5/B5=頁首副標, A6/B6=活動說明,
// A7/B7=每次報名人數上限, A8/B8=場次設定(JSON), A9/B9=是否必填手機 ──
function ensureSettingsSheet(ss) {
  let sheet = ss.getSheetByName("設定");
  if (!sheet) {
    sheet = ss.insertSheet("設定");
    sheet.getRange(1, 1).setValue("admin_password");
    sheet.getRange(1, 2).setValue("admin123");
    sheet.getRange(2, 1).setValue("open_time");
    sheet.getRange(3, 1).setValue("close_time");
    sheet.getRange(4, 1).setValue("event_title");
    sheet.getRange(5, 1).setValue("event_subtitle");
    sheet.getRange(6, 1).setValue("event_description");
    sheet.getRange(7, 1).setValue("max_group_size");
    sheet.getRange(7, 2).setValue(1);
    sheet.getRange(8, 1).setValue("items_config");
    sheet.getRange(8, 2).setValue("[]");
    sheet.getRange(9, 1).setValue("require_phone");
    sheet.getRange(9, 2).setValue(true);
  }
  return sheet;
}

function getRequirePhone() {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  const v = sheet.getRange(9, 2).getValue();
  return res({ requirePhone: v === "" || v === null ? true : !!v });
}

function saveRequirePhone(v) {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  sheet.getRange(9, 2).setValue(!!v);
  return res({ success: true });
}

function getPassword() {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  const pw = sheet.getRange(1, 2).getValue();
  return res({ password: pw || "admin123" });
}

function savePassword(password) {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  sheet.getRange(1, 2).setValue(password);
  return res({ success: true });
}

function getEventTimes() {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  const openTime = sheet.getRange(2, 2).getValue();
  const closeTime = sheet.getRange(3, 2).getValue();
  return res({
    openTime: openTime ? new Date(openTime).toISOString() : null,
    closeTime: closeTime ? new Date(closeTime).toISOString() : null,
  });
}

function saveEventTimes(openTime, closeTime) {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  sheet.getRange(2, 2).setValue(new Date(openTime));
  sheet.getRange(3, 2).setValue(new Date(closeTime));
  return res({ success: true });
}

function getEventInfo() {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  return res({
    title: sheet.getRange(4, 2).getValue() || "",
    subtitle: sheet.getRange(5, 2).getValue() || "",
    description: sheet.getRange(6, 2).getValue() || "",
  });
}

function saveEventInfo(title, subtitle, description) {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  sheet.getRange(4, 2).setValue(title || "");
  sheet.getRange(5, 2).setValue(subtitle || "");
  sheet.getRange(6, 2).setValue(description || "");
  return res({ success: true });
}

function getGroupSize() {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  const n = sheet.getRange(7, 2).getValue();
  return res({ maxGroupSize: n || 1 });
}

function saveGroupSize(maxGroupSize) {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  sheet.getRange(7, 2).setValue(parseInt(maxGroupSize, 10) || 1);
  return res({ success: true });
}

function getItemsConfig() {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  const raw = sheet.getRange(8, 2).getValue();
  let items = [];
  try { items = raw ? JSON.parse(raw) : []; } catch (e) { items = []; }
  return res({ items });
}

function saveItemsConfig(items) {
  const sheet = ensureSettingsSheet(getSpreadsheet());
  sheet.getRange(8, 2).setValue(JSON.stringify(items || []));
  return res({ success: true });
}

// ──「總表」欄位：ID, 暱稱, 手機, 部門, 人數, 場次(JSON), 場次摘要, 報名時間 ──
function ensureSummarySheet(ss) {
  let sheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SUMMARY_SHEET_NAME);
    const headers = ["ID", "暱稱", "手機", "部門", "人數", "場次(JSON)", "場次摘要", "報名時間"];
    sheet.appendRow(headers);
    formatHeader(sheet, 1, headers.length, "#D97706");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getRegs() {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!sheet) return res({ regs: [] });

  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return res({ regs: [] });

  const headers = rows[0];
  const regs = rows.slice(1).filter(r => r[0] !== "").map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
  return res({ regs });
}

// 依目前的場次設定，把選擇結果組成易讀文字，例如「電影一: 12/20 19:00 場；電影二: 12/22 19:00 場」
function buildSelectionsSummary(selections) {
  const ss = getSpreadsheet();
  const settingsSheet = ensureSettingsSheet(ss);
  const raw = settingsSheet.getRange(8, 2).getValue();
  let items = [];
  try { items = raw ? JSON.parse(raw) : []; } catch (e) { items = []; }

  const parts = [];
  items.forEach(it => {
    const ids = (selections && selections[it.id]) || [];
    if (!ids.length) return;
    const labels = ids.map(sid => {
      const s = (it.sessions || []).find(x => x.id === sid);
      return s ? s.label : sid;
    });
    parts.push(`${it.label}: ${labels.join("、")}`);
  });
  return parts.join("；");
}

function addReg(data) {
  const ss = getSpreadsheet();
  const sheet = ensureSummarySheet(ss);

  const nickname = (data.nickname || "").trim();
  if (!nickname) return res({ error: "請填寫暱稱" });

  const rows = sheet.getDataRange().getValues();
  const nicknameCol = rows[0].indexOf("暱稱");

  const dup = rows.slice(1).some(r => String(r[nicknameCol]) === nickname);
  if (dup) return res({ error: "此暱稱已報名過" });

  const id = new Date().getTime().toString();
  const now = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm");
  const peopleCount = parseInt(data.peopleCount, 10) || 1;
  const selectionsSummary = buildSelectionsSummary(data.selections || {});

  sheet.appendRow([
    id, nickname, data.phone || "", data.department || "", peopleCount,
    JSON.stringify(data.selections || {}), selectionsSummary,
    now,
  ]);

  return res({ success: true, id });
}

function updateReg(data) {
  deleteReg({ id: data.id });
  return addReg(data);
}

function deleteReg(data) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!sheet) return res({ error: "找不到工作表" });

  const rows = sheet.getDataRange().getValues();
  const idCol = rows[0].indexOf("ID");

  for (let i = 1; i < rows.length; i++) {
    if (rows[i][idCol] == data.id) {
      sheet.deleteRow(i + 1);
      return res({ success: true });
    }
  }
  return res({ error: "找不到此筆資料" });
}

function formatHeader(sheet, row, cols, color) {
  const range = sheet.getRange(row, 1, 1, cols);
  range.setBackground(color).setFontColor("#ffffff").setFontWeight("bold");
}

function res(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
