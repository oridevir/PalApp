// ═══════════════════════════════════════════════════════════
//  ESAS Questionnaire — Google Apps Script
//  הדבק קוד זה ב-Google Apps Script ופרסם כ-Web App
//  הגדר: Execute as = Me | Who has access = Anyone
// ═══════════════════════════════════════════════════════════

const SHEET_NAME = 'ESAS';   // שם הגיליון (ניתן לשנות)

// ── כותרות עמודות ───────────────────────────────────────────
const HEADERS = [
  'תאריך ושעה',
  'שם פרטי',
  'שם משפחה',
  'כאב',
  'עייפות',
  'ישנוניות',
  'בחילות',
  'חוסר תיאבון',
  'קוצר נשימה',
  'דיכאון',
  'חרדה',
  'הרגשה כללית',
];

// ── יצירת כותרות אם הגיליון ריק ────────────────────────────
function ensureHeaders(sheet) {
  if (sheet.getLastRow() === 0) {
    const headerRow = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRow.setValues([HEADERS]);
    headerRow.setFontWeight('bold');
    headerRow.setBackground('#1565C0');
    headerRow.setFontColor('#ffffff');
    headerRow.setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    // רוחב עמודות
    sheet.setColumnWidth(1, 160);  // תאריך
    sheet.setColumnWidth(2, 100);  // שם פרטי
    sheet.setColumnWidth(3, 100);  // שם משפחה
    for (let c = 4; c <= HEADERS.length; c++) sheet.setColumnWidth(c, 80);
  }
}

// ── טיפול ב-OPTIONS (CORS preflight) ────────────────────────
function doOptions() {
  return ContentService.createTextOutput('')
    .setMimeType(ContentService.MimeType.TEXT);
}

// ── קבלת POST ────────────────────────────────────────────────
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    const ss    = SpreadsheetApp.getActiveSpreadsheet();
    let sheet   = ss.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
    ensureHeaders(sheet);

    // עיצוב תאריך לקריאה
    const dtRaw    = data.datetime || '';
    const dtFormatted = dtRaw ? dtRaw.replace('T', ' ') : new Date().toLocaleString('he-IL');

    const row = [
      dtFormatted,
      data.firstName   || '',
      data.lastName    || '',
      data.pain        !== undefined ? Number(data.pain)       : '',
      data.fatigue     !== undefined ? Number(data.fatigue)    : '',
      data.drowsiness  !== undefined ? Number(data.drowsiness) : '',
      data.nausea      !== undefined ? Number(data.nausea)     : '',
      data.appetite    !== undefined ? Number(data.appetite)   : '',
      data.dyspnea     !== undefined ? Number(data.dyspnea)    : '',
      data.depression  !== undefined ? Number(data.depression) : '',
      data.anxiety     !== undefined ? Number(data.anxiety)    : '',
      data.wellbeing   !== undefined ? Number(data.wellbeing)  : '',
    ];

    sheet.appendRow(row);

    // צבע שורות סירוגיות לקריאות
    const lastRow = sheet.getLastRow();
    if (lastRow % 2 === 0) {
      sheet.getRange(lastRow, 1, 1, HEADERS.length).setBackground('#E3F2FD');
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', row: lastRow }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── בדיקה ידנית (GET) ────────────────────────────────────────
function doGet() {
  return ContentService
    .createTextOutput('ESAS Apps Script is running ✓')
    .setMimeType(ContentService.MimeType.TEXT);
}
