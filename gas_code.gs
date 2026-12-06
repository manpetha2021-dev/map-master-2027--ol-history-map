// =========================================================================
// SL MAP LAB PRO & SOCIAL MASTER - GOOGLE APPS SCRIPT BACKEND (Code.gs)
// Spreadsheet ID: 1NIjoa4vSr01bPGXsDhw5bHp7EYjfwCoPf_5rC1gxxTI
// =========================================================================

const SPREADSHEET_ID = "1NIjoa4vSr01bPGXsDhw5bHp7EYjfwCoPf_5rC1gxxTI";
const RESULTS_SHEET_NAME = "Student_Results";
const CONFIG_FILE_NAME = "SL_Map_Lab_Unified_Data.json";

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const payload = JSON.parse(raw);

    // 1. Automatic Student Map Marking Result Logging
    if (payload.action === "log_result") {
      const ss = SpreadsheetApp.openById(payload.sheetId || SPREADSHEET_ID);
      let sheet = ss.getSheetByName(RESULTS_SHEET_NAME);

      if (!sheet) {
        sheet = ss.insertSheet(RESULTS_SHEET_NAME);
      }

      // Create header row if sheet is empty
      if (sheet.getLastRow() === 0) {
        const headers = [
          "දිනය සහ වේලාව (Timestamp)",
          "ශිෂ්‍යයාගේ නම (Student Name)",
          "ශ්‍රේණිය / පන්තිය (Grade)",
          "සිතියම් වර්ගය (Map Category)",
          "වර්ෂය / පිටුව (Year / Page)",
          "ලෝක සිතියමේ ස්ථාන (ලකුණු කළ / මුළු)",
          "ලංකා සිතියමේ ස්ථාන (ලකුණු කළ / මුළු)",
          "වත්මන් පිටුවේ ලකුණු (Current Score)",
          "ලෝක සිතියමේ මුළු ලකුණු (World Score)",
          "ලංකා සිතියමේ මුළු ලකුණු (SL Score)",
          "සිතියම් සඳහා මුළු ලකුණු (Total Map Score)",
          "ලකුණු කළ ස්ථාන විස්තර (Marked Locations)",
          "නිවැරදි ස්ථාන (Correct)",
          "වැරදි ස්ථාන (Wrong)",
          "උපාංගය (Device)"
        ];
        sheet.appendRow(headers);
        sheet.getRange(1, 1, 1, headers.length)
          .setFontWeight("bold")
          .setBackground("#1e293b")
          .setFontColor("#ffffff");
        sheet.setFrozenRows(1);
      }

      const row = [
        payload.timestamp || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss"),
        payload.studentName || "නිර්නාමික ශිෂ්‍යයා",
        payload.studentGrade || "-",
        payload.categoryLabel || payload.category || "-",
        payload.yearOrPage || "-",
        (payload.worldMapLocationsMarked ?? 0) + " / " + (payload.worldMapLocationsTotal ?? 0),
        (payload.slMapLocationsMarked ?? 0) + " / " + (payload.slMapLocationsTotal ?? 0),
        (payload.currentPageScore ?? 0) + " / " + (payload.currentPageTotalCount ?? 0),
        payload.worldMapScore ?? 0,
        payload.slMapScore ?? 0,
        (payload.totalMapScore ?? 0) + " / " + (payload.totalMapPossible ?? 0),
        payload.markedLocationsList || "-",
        payload.correctLocations || "-",
        payload.wrongLocations || "-",
        payload.deviceType || "-"
      ];

      sheet.appendRow(row);

      return ContentService.createTextOutput(
        JSON.stringify({ status: "success", action: "log_result", row: sheet.getLastRow() })
      ).setMimeType(ContentService.MimeType.JSON);
    }

    // 2. Save Full Map Configuration JSON to Google Drive
    const dataToSave = payload.action === "save_map_data" ? payload.data : payload;
    saveConfigToDrive_(JSON.stringify(dataToSave));

    return ContentService.createTextOutput(
      JSON.stringify({ status: "success", action: "save_map_data" })
    ).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ status: "error", message: err.toString() })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "load_map_data";

    if (action === "get_results") {
      const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
      const sheet = ss.getSheetByName(RESULTS_SHEET_NAME);
      if (!sheet || sheet.getLastRow() <= 1) {
        return ContentService.createTextOutput(JSON.stringify({ results: [] }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const data = sheet.getDataRange().getValues();
      const headers = data[0];
      const rows = data.slice(1).map(r => {
        const obj = {};
        headers.forEach((h, i) => obj[h] = r[i]);
        return obj;
      });
      return ContentService.createTextOutput(JSON.stringify({ results: rows }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Default: Load saved map configuration JSON from Google Drive
    const jsonText = loadConfigFromDrive_();
    if (jsonText) {
      return ContentService.createTextOutput(jsonText).setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(
      JSON.stringify({ status: "ok", message: "SL Map Lab Pro GAS Backend Active" })
    ).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ status: "error", message: err.toString() })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

function saveConfigToDrive_(jsonString) {
  const files = DriveApp.getFilesByName(CONFIG_FILE_NAME);
  if (files.hasNext()) {
    const file = files.next();
    file.setContent(jsonString);
  } else {
    DriveApp.createFile(CONFIG_FILE_NAME, jsonString, MimeType.PLAIN_TEXT);
  }
}

function loadConfigFromDrive_() {
  const files = DriveApp.getFilesByName(CONFIG_FILE_NAME);
  if (files.hasNext()) {
    return files.next().getBlob().getDataAsString();
  }
  return null;
}
