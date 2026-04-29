// ============================================================
// GOOGLE APPS SCRIPT - PR Reminder
// Paste script ini di Google Sheets > Extensions > Apps Script
// ============================================================

const SHEET_NAME = "PR List"; // nama sheet tab

function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  const action = e.parameter.action || (e.postData ? JSON.parse(e.postData.contents).action : null);
  const data = e.postData ? JSON.parse(e.postData.contents) : e.parameter;

  let result;

  try {
    if (action === "getAll") {
      result = getAllPR();
    } else if (action === "add") {
      result = addPR(data);
    } else if (action === "toggleDone") {
      result = toggleDone(data.id);
    } else if (action === "delete") {
      result = deletePR(data.id);
    } else {
      result = { success: false, message: "Action tidak dikenal" };
    }
  } catch (err) {
    result = { success: false, message: err.toString() };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  // Buat sheet baru kalau belum ada
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    // Buat header
    sheet.getRange(1, 1, 1, 6).setValues([["ID", "Judul", "Mapel", "Hari", "Catatan", "Selesai"]]);
    sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#6366f1").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
  }

  return sheet;
}

function getAllPR() {
  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();

  if (data.length <= 1) return { success: true, data: [] };

  const rows = data.slice(1).map(row => ({
    id: row[0].toString(),
    title: row[1],
    subject: row[2],
    day: row[3],
    note: row[4],
    done: row[5] === true || row[5] === "TRUE" || row[5] === "true"
  }));

  return { success: true, data: rows };
}

function addPR(data) {
  const sheet = getSheet();
  const id = Date.now().toString();

  sheet.appendRow([
    id,
    data.title,
    data.subject,
    data.day,
    data.note || "",
    false
  ]);

  return { success: true, id: id };
}

function toggleDone(id) {
  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === id.toString()) {
      const currentVal = data[i][5];
      const newVal = !(currentVal === true || currentVal === "TRUE" || currentVal === "true");
      sheet.getRange(i + 1, 6).setValue(newVal);
      return { success: true };
    }
  }

  return { success: false, message: "PR tidak ditemukan" };
}

function deletePR(id) {
  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === id.toString()) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }

  return { success: false, message: "PR tidak ditemukan" };
}
