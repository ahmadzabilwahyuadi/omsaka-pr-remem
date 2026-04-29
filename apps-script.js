// ============================================================
// GOOGLE APPS SCRIPT - PR Reminder
// Paste script ini di Google Sheets > Extensions > Apps Script
// ============================================================

const SHEET_NAME      = "PR List";
const QUESTIONS_SHEET = "Pertanyaan Murid";
const DONE_SHEET      = "Murid Selesai"; // sheet baru: tracking siapa yang selesai

function doGet(e)  { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }

function handleRequest(e) {
  const action = e.parameter.action || (e.postData ? JSON.parse(e.postData.contents).action : null);
  const data   = e.postData ? JSON.parse(e.postData.contents) : e.parameter;

  let result;
  try {
    if      (action === "getAll")         result = getAllPR();
    else if (action === "add")            result = addPR(data);
    else if (action === "markDone")       result = markDone(data);       // murid centang selesai
    else if (action === "getDoneList")    result = getDoneList(data.prId); // guru lihat siapa yg selesai
    else if (action === "delete")         result = deletePR(data.id);
    else if (action === "addQuestion")    result = addQuestion(data);
    else if (action === "getQuestions")   result = getQuestions();
    else result = { success: false, message: "Action tidak dikenal" };
  } catch (err) {
    result = { success: false, message: err.toString() };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// =================== PR SHEET ===================

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    // Kolom: ID | Judul | Mapel | Hari | Catatan | Jumlah Selesai
    sheet.getRange(1, 1, 1, 6).setValues([["ID", "Judul", "Mapel", "Hari", "Catatan", "Jumlah Selesai"]]);
    sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#462C7D").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getAllPR() {
  const sheet = getSheet();
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return { success: true, data: [] };

  const rows = data.slice(1).map(row => ({
    id:          row[0].toString(),
    title:       row[1],
    subject:     row[2],
    day:         row[3],
    note:        row[4],
    doneCount:   parseInt(row[5]) || 0   // angka berapa murid selesai
  }));
  return { success: true, data: rows };
}

function addPR(data) {
  const sheet = getSheet();
  const id    = Date.now().toString();
  sheet.appendRow([id, data.title, data.subject, data.day, data.note || "", 0]);
  return { success: true, id: id };
}

function deletePR(id) {
  const sheet = getSheet();
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === id.toString()) {
      sheet.deleteRow(i + 1);
      // Hapus juga data done murid untuk PR ini
      deleteDoneByPR(id);
      return { success: true };
    }
  }
  return { success: false, message: "PR tidak ditemukan" };
}

// =================== DONE TRACKING ===================

function getDoneSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(DONE_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(DONE_SHEET);
    // Kolom: ID | PR ID | Judul PR | Nama Murid | Absen | Waktu
    sheet.getRange(1, 1, 1, 6).setValues([["ID", "PR ID", "Judul PR", "Nama Murid", "Absen", "Waktu"]]);
    sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#10b981").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function markDone(data) {
  const doneSheet = getDoneSheet();
  const prSheet   = getSheet();

  // Cek apakah murid ini sudah pernah centang PR yang sama
  const existing = doneSheet.getDataRange().getValues();
  for (let i = 1; i < existing.length; i++) {
    if (existing[i][1].toString() === data.prId.toString() &&
        existing[i][3].toString().toLowerCase() === data.studentName.toString().toLowerCase() &&
        existing[i][4].toString() === data.studentAbsen.toString()) {
      return { success: false, message: "Kamu sudah menandai PR ini selesai sebelumnya!" };
    }
  }

  // Tambah ke sheet done
  const id = Date.now().toString();
  doneSheet.appendRow([id, data.prId, data.prTitle, data.studentName, data.studentAbsen,
    new Date().toLocaleString('id-ID')]);

  // Update counter di PR sheet
  const prData = prSheet.getDataRange().getValues();
  for (let i = 1; i < prData.length; i++) {
    if (prData[i][0].toString() === data.prId.toString()) {
      const current = parseInt(prData[i][5]) || 0;
      prSheet.getRange(i + 1, 6).setValue(current + 1);
      break;
    }
  }

  return { success: true };
}

function getDoneList(prId) {
  const sheet = getDoneSheet();
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return { success: true, data: [] };

  const rows = data.slice(1)
    .filter(row => row[1].toString() === prId.toString())
    .map(row => ({
      id:          row[0].toString(),
      studentName: row[3],
      studentAbsen: row[4],
      timestamp:   row[5]
    }))
    .sort((a, b) => parseInt(a.studentAbsen) - parseInt(b.studentAbsen)); // urut absen

  return { success: true, data: rows };
}

function deleteDoneByPR(prId) {
  const sheet = getDoneSheet();
  const data  = sheet.getDataRange().getValues();
  // Hapus dari bawah biar index tidak geser
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][1].toString() === prId.toString()) {
      sheet.deleteRow(i + 1);
    }
  }
}

// =================== QUESTIONS SHEET ===================

function getQuestionsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(QUESTIONS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(QUESTIONS_SHEET);
    sheet.getRange(1, 1, 1, 7).setValues([["ID", "Nama Murid", "Absen", "Judul PR", "Hari PR", "Pertanyaan", "Waktu"]]);
    sheet.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#f59e0b").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function addQuestion(data) {
  const sheet = getQuestionsSheet();
  const id    = Date.now().toString();
  sheet.appendRow([id, data.studentName, data.studentAbsen, data.prTitle, data.prDay, data.question, data.timestamp]);
  return { success: true, id: id };
}

function getQuestions() {
  const sheet = getQuestionsSheet();
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return { success: true, data: [] };
  const rows = data.slice(1).map(row => ({
    id: row[0].toString(), studentName: row[1], studentAbsen: row[2],
    prTitle: row[3], prDay: row[4], question: row[5], timestamp: row[6]
  }));
  return { success: true, data: rows.reverse() };
}
