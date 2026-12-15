/**
 * =========================================================================
 * RUN-OFF INSPECTION TRACKER - GOOGLE APPS SCRIPT BACKEND (PWA + LIVE API)
 * Plant: Milacron India Pvt. Ltd., Ahmedabad
 * Spreadsheet ID: 1_9QipPHg_xyW8cEGE39jBi7Wui1fLhp3NsBs9HrsIf8
 * Features:
 * - JSON API (doGet / doPost) for GitHub Pages PWA & PC Live Sync
 * - Main Log Sheet: RunOff_Defects_Log (14 Columns)
 * - Auto-Generated Summary Tabs: Daily_Summary, Monthly_Summary, Yearly_Summary
 * - LockService concurrency protection for multi-engineer mobile logging
 * =========================================================================
 */

var SPREADSHEET_ID = "1_9QipPHg_xyW8cEGE39jBi7Wui1fLhp3NsBs9HrsIf8";
var LOG_SHEET_NAME = "RunOff_Defects_Log";
var DAILY_SHEET_NAME = "Daily_Summary";
var MONTHLY_SHEET_NAME = "Monthly_Summary";
var YEARLY_SHEET_NAME = "Yearly_Summary";

var LOG_HEADERS = [
  "Timestamp (IST)",             // Col 1 (A)
  "Date",                        // Col 2 (B) - dd/MM/yyyy
  "Month",                       // Col 3 (C) - MMM-yyyy (e.g. Dec-2026)
  "Year",                        // Col 4 (D) - yyyy
  "Shop Order No (S.O.)",        // Col 5 (E)
  "Machine Model",               // Col 6 (F)
  "Injection IU",                // Col 7 (G)
  "Run-Off Engineer",            // Col 8 (H)
  "Problem Category",            // Col 9 (I)
  "Sub-Category (Cell)",         // Col 10 (J)
  "Problem Reason / Description",// Col 11 (K)
  "Responsible Dept / Cell",     // Col 12 (L)
  "Total Lost Hours",            // Col 13 (M)
  "Status"                       // Col 14 (N)
];

var CATEGORIES = [
  "Assembly workmanship",
  "Assembly delay",
  "Part shortage",
  "Hydraulic workmanship",
  "Paint Quality",
  "Part Quality",
  "Electrical workmanship",
  "Design",
  "Development",
  "Sales delay"
];

var DEPT_MAP = {
  "Assembly workmanship": "Assembly Cell",
  "Assembly delay": "Assembly Cell",
  "Part shortage": "Assembly Cell",
  "Hydraulic workmanship": "Assembly Cell",
  "Paint Quality": "Paint Cell",
  "Part Quality": "Quality (QA)",
  "Electrical workmanship": "Electrical Cell",
  "Design": "R&D / Design Eng",
  "Development": "Development Team",
  "Sales delay": "Sales & Marketing"
};

/**
 * Helper to return JSON response for PWA / External API calls
 */
function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Web App GET Entry Point (Supports both PWA JSON API & GAS HTML fallback)
 */
function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : "";
  if (action === "getInitialData" || action === "ping") {
    if (action === "ping") {
      return jsonResponse_({ success: true, status: "online", time: new Date().toISOString() });
    }
    return jsonResponse_(getInitialData());
  }

  // Fallback if opened directly in Apps Script Web App URL without ?action=
  try {
    return HtmlService.createHtmlOutputFromFile("Index")
      .setTitle("Run-Off Inspection Tracker")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no");
  } catch (err) {
    return jsonResponse_(getInitialData());
  }
}

/**
 * Web App POST Entry Point (Handles writes from PWA Mobile & PC)
 */
function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    var body = JSON.parse(raw);
    var action = body.action || "";
    var payload = body.payload || {};

    if (action === "logMultiDefects") {
      return jsonResponse_(logMultiDefects(payload));
    } else if (action === "updateProblemStatus") {
      return jsonResponse_(updateProblemStatus(payload));
    } else if (action === "updateProblemLostHours") {
      return jsonResponse_(updateProblemLostHours(payload));
    } else {
      return jsonResponse_({ success: false, error: "Unknown action: " + action });
    }
  } catch (err) {
    return jsonResponse_({ success: false, error: err.toString() });
  }
}

/**
 * Get Spreadsheet safely
 */
function getSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  try {
    ss.setSpreadsheetTimeZone("Asia/Kolkata");
  } catch (err) {}
  return ss;
}

/**
 * Get or initialize the main log sheet
 */
function getLogSheet_() {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(LOG_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(LOG_HEADERS);
    var headerRange = sheet.getRange(1, 1, 1, LOG_HEADERS.length);
    headerRange.setBackground("#1e3a8a");
    headerRange.setFontColor("#ffffff");
    headerRange.setFontWeight("bold");
    headerRange.setHorizontalAlignment("center");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Parse numeric hours safely from strings like "2.5", "2.5 Hrs", "1 hr"
 */
function parseHoursNumber_(val) {
  if (val === null || val === undefined || val === "") return 0;
  var str = String(val).replace(/,/g, ".");
  var m = str.match(/(\d+(?:\.\d+)?)/);
  return m ? parseFloat(m[1]) : 0;
}

/**
 * Fetch initial data for frontend
 */
function getInitialData() {
  try {
    var sheet = getLogSheet_();
    var lastRow = sheet.getLastRow();
    var logs = [];

    if (lastRow > 1) {
      var numRows = lastRow - 1;
      var values = sheet.getRange(2, 1, numRows, LOG_HEADERS.length).getDisplayValues();
      for (var i = values.length - 1; i >= 0; i--) {
        var r = values[i];
        var actualRow = i + 2;
        if (!r[4] && !r[10] && !r[8]) continue; // skip completely blank rows
        logs.push({
          rowIndex: actualRow,
          timestamp: r[0] || "",
          dateStr: r[1] || "",
          monthStr: r[2] || "",
          yearStr: r[3] || "",
          shopOrder: r[4] || "",
          model: r[5] || "",
          iu: r[6] || "",
          engineer: r[7] || "",
          category: r[8] || "",
          subCategory: r[9] || "",
          desc: r[10] || "",
          dept: r[11] || (DEPT_MAP[r[8]] || "Assembly Cell"),
          lostHours: r[12] || "",
          status: r[13] || "Open"
        });
      }
    }

    return {
      success: true,
      data: {
        categories: CATEGORIES,
        logs: logs
      }
    };
  } catch (err) {
    return {
      success: false,
      error: err.toString()
    };
  }
}

/**
 * Save 1 or multiple defects for a machine in a single submission
 */
function logMultiDefects(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var sheet = getLogSheet_();
    var now = new Date();
    var ts = Utilities.formatDate(now, "Asia/Kolkata", "dd/MM/yyyy HH:mm:ss");
    var dateStr = Utilities.formatDate(now, "Asia/Kolkata", "dd/MM/yyyy");
    var monthStr = Utilities.formatDate(now, "Asia/Kolkata", "MMM-yyyy");
    var yearStr = Utilities.formatDate(now, "Asia/Kolkata", "yyyy");

    var problems = payload.problems || [];
    if (problems.length === 0) {
      return { success: false, error: "No defects provided." };
    }

    var rowsToAppend = [];
    for (var i = 0; i < problems.length; i++) {
      var p = problems[i];
      var cat = p.category || "Assembly workmanship";
      var dept = DEPT_MAP[cat] || "Assembly Cell";
      rowsToAppend.push([
        ts,
        dateStr,
        monthStr,
        yearStr,
        String(payload.shopOrder || "").trim(),
        String(payload.model || "").trim(),
        String(payload.iu || "").trim(),
        String(payload.engineer || "").trim(),
        cat,
        String(p.subCategory || "").trim(),
        String(p.desc || "").trim(),
        dept,
        String(p.lostHours || "").trim(),
        "Open"
      ]);
    }

    var startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rowsToAppend.length, LOG_HEADERS.length).setValues(rowsToAppend);

    SpreadsheetApp.flush();
    rebuildSummarySheets_();

    return {
      success: true,
      message: "Logged " + rowsToAppend.length + " defect(s) successfully."
    };
  } catch (err) {
    return {
      success: false,
      error: err.toString()
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Update defect status (Open / In Progress / Closed)
 */
function updateProblemStatus(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sheet = getLogSheet_();
    var rowIndex = parseInt(payload.rowIndex, 10);
    var totalRows = sheet.getLastRow();
    if (isNaN(rowIndex) || rowIndex < 2 || rowIndex > totalRows) {
      return { success: false, error: "Invalid row index: " + payload.rowIndex };
    }

    sheet.getRange(rowIndex, 14).setValue(payload.status || "Closed");
    SpreadsheetApp.flush();
    rebuildSummarySheets_();

    return { success: true };
  } catch (err) {
    return { success: false, error: err.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Update Total Lost Hours for an existing defect row
 */
function updateProblemLostHours(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sheet = getLogSheet_();
    var rowIndex = parseInt(payload.rowIndex, 10);
    var totalRows = sheet.getLastRow();
    if (isNaN(rowIndex) || rowIndex < 2 || rowIndex > totalRows) {
      return { success: false, error: "Invalid row index: " + payload.rowIndex };
    }

    sheet.getRange(rowIndex, 13).setValue(String(payload.lostHours || "").trim());
    SpreadsheetApp.flush();
    rebuildSummarySheets_();

    return { success: true };
  } catch (err) {
    return { success: false, error: err.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Rebuild Daily_Summary, Monthly_Summary, and Yearly_Summary tabs automatically
 */
function rebuildSummarySheets_() {
  var ss = getSpreadsheet_();
  var logSheet = getLogSheet_();
  var lastRow = logSheet.getLastRow();
  if (lastRow <= 1) return;

  var data = logSheet.getRange(2, 1, lastRow - 1, LOG_HEADERS.length).getDisplayValues();

  var dailyMap = {};
  var monthlyMap = {};
  var yearlyMap = {};

  for (var i = 0; i < data.length; i++) {
    var r = data[i];
    var dateStr = r[1] || "Unknown";
    var monthStr = r[2] || "Unknown";
    var yearStr = r[3] || "Unknown";
    var cat = r[8] || "Other";
    var subCat = r[9] || "-";
    var hrs = parseHoursNumber_(r[12]);
    var isClosed = String(r[13] || "").toLowerCase().indexOf("closed") !== -1;

    var dKey = dateStr + "||" + cat + "||" + subCat;
    if (!dailyMap[dKey]) {
      dailyMap[dKey] = { date: dateStr, cat: cat, subCat: subCat, total: 0, open: 0, closed: 0, hrs: 0 };
    }
    dailyMap[dKey].total++;
    if (isClosed) dailyMap[dKey].closed++; else dailyMap[dKey].open++;
    dailyMap[dKey].hrs += hrs;

    var mKey = monthStr + "||" + cat + "||" + subCat;
    if (!monthlyMap[mKey]) {
      monthlyMap[mKey] = { month: monthStr, cat: cat, subCat: subCat, total: 0, open: 0, closed: 0, hrs: 0 };
    }
    monthlyMap[mKey].total++;
    if (isClosed) monthlyMap[mKey].closed++; else monthlyMap[mKey].open++;
    monthlyMap[mKey].hrs += hrs;

    var yKey = yearStr + "||" + cat + "||" + subCat;
    if (!yearlyMap[yKey]) {
      yearlyMap[yKey] = { year: yearStr, cat: cat, subCat: subCat, total: 0, open: 0, closed: 0, hrs: 0 };
    }
    yearlyMap[yKey].total++;
    if (isClosed) yearlyMap[yKey].closed++; else yearlyMap[yKey].open++;
    yearlyMap[yKey].hrs += hrs;
  }

  writeSummaryTab_(ss, DAILY_SHEET_NAME, ["Date", "Problem Category", "Sub-Category (Cell)", "Total Defects", "Open", "Closed", "Total Lost Hours"],
    Object.keys(dailyMap).map(function(k) {
      var o = dailyMap[k];
      return [o.date, o.cat, o.subCat, o.total, o.open, o.closed, Number(o.hrs.toFixed(2))];
    })
  );

  writeSummaryTab_(ss, MONTHLY_SHEET_NAME, ["Month", "Problem Category", "Sub-Category (Cell)", "Total Defects", "Open", "Closed", "Total Lost Hours"],
    Object.keys(monthlyMap).map(function(k) {
      var o = monthlyMap[k];
      return [o.month, o.cat, o.subCat, o.total, o.open, o.closed, Number(o.hrs.toFixed(2))];
    })
  );

  writeSummaryTab_(ss, YEARLY_SHEET_NAME, ["Year", "Problem Category", "Sub-Category (Cell)", "Total Defects", "Open", "Closed", "Total Lost Hours"],
    Object.keys(yearlyMap).map(function(k) {
      var o = yearlyMap[k];
      return [o.year, o.cat, o.subCat, o.total, o.open, o.closed, Number(o.hrs.toFixed(2))];
    })
  );
}

/**
 * Helper to write formatted summary sheet
 */
function writeSummaryTab_(ss, name, headers, rows) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  var hRange = sheet.getRange(1, 1, 1, headers.length);
  hRange.setBackground("#0f172a");
  hRange.setFontColor("#ffffff");
  hRange.setFontWeight("bold");
  hRange.setHorizontalAlignment("center");
  sheet.setFrozenRows(1);

  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }
}
