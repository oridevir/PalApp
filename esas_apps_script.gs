// ═══════════════════════════════════════════════════════════
//  ESAS Questionnaire — Google Apps Script
//  הדבק קוד זה ב-Google Apps Script ופרסם כ-Web App
//  הגדר: Execute as = Me | Who has access = Anyone
//
//  !! חובה: מלא את SPREADSHEET_ID !!
//  מצא אותו ב-URL של הגיליון:
//  https://docs.google.com/spreadsheets/d/<SPREADSHEET_ID>/edit
// ═══════════════════════════════════════════════════════════

const SPREADSHEET_ID = '1jTVa7OfpjG5UZqUcpvkv1k4gIQlhvDUFIuszwMg7fqQ';
const SHEET_NAME     = 'ESAS';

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
    Logger.log('ensureHeaders: creating header row');
    const headerRow = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRow.setValues([HEADERS]);
    headerRow.setFontWeight('bold');
    headerRow.setBackground('#1565C0');
    headerRow.setFontColor('#ffffff');
    headerRow.setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 100);
    sheet.setColumnWidth(3, 100);
    for (let c = 4; c <= HEADERS.length; c++) sheet.setColumnWidth(c, 80);
  }
}

// ── קבלת POST ────────────────────────────────────────────────
function doPost(e) {
  Logger.log('doPost called');

  try {
    // ── פענוח גוף הבקשה ──────────────────────────────────────
    // נשלח כ-text/plain (no-cors) או application/json
    Logger.log('postData type: ' + (e.postData ? e.postData.type : 'NO_POST_DATA'));
    Logger.log('postData contents: ' + (e.postData ? e.postData.contents : 'EMPTY'));

    if (!e.postData || !e.postData.contents) {
      throw new Error('postData is empty or missing');
    }

    const data = JSON.parse(e.postData.contents);
    Logger.log('parsed data: ' + JSON.stringify(data));

    // ── פתיחת הגיליון ────────────────────────────────────────
    Logger.log('opening spreadsheet: ' + SPREADSHEET_ID);
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    if (!ss) throw new Error('Spreadsheet not found: ' + SPREADSHEET_ID);

    let sheet = ss.getSheetByName(SHEET_NAME);
    Logger.log('sheet found: ' + (sheet ? 'YES' : 'NO, will create'));
    if (!sheet) sheet = ss.insertSheet(SHEET_NAME);

    ensureHeaders(sheet);

    // ── בניית השורה ──────────────────────────────────────────
    const dtRaw       = data.datetime || '';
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

    Logger.log('appending row: ' + JSON.stringify(row));
    sheet.appendRow(row);

    const lastRow = sheet.getLastRow();
    Logger.log('row written at line: ' + lastRow);

    if (lastRow % 2 === 0) {
      sheet.getRange(lastRow, 1, 1, HEADERS.length).setBackground('#E3F2FD');
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', row: lastRow }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    Logger.log('ERROR: ' + err.message + '\n' + err.stack);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── בדיקת חיבור (GET) ────────────────────────────────────────
function doGet() {
  try {
    const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    return ContentService
      .createTextOutput('ESAS Apps Script is running ✓\nSpreadsheet: ' + ss.getName() + '\nSheet: ' + (sheet ? SHEET_NAME + ' (found)' : 'NOT FOUND'))
      .setMimeType(ContentService.MimeType.TEXT);
  } catch (err) {
    return ContentService
      .createTextOutput('ERROR: ' + err.message)
      .setMimeType(ContentService.MimeType.TEXT);
  }
}

// ── בדיקה ידנית מה-Editor ────────────────────────────────────
function testWrite() {
  const ss = SpreadsheetApp.openById('1jTVa7OfpjG5UZqUcpvkv1k4gIQlhvDUFIuszwMg7fqQ');
  let sheet = ss.getSheetByName('ESAS');
  if (!sheet) sheet = ss.insertSheet('ESAS');
  sheet.appendRow(['בדיקה', 'שם פרטי', 'שם משפחה', 1, 2, 3, 4, 5, 6, 7, 8, 9]);
  Logger.log('נכתב בהצלחה');
}
