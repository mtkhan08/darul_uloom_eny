/**
 * Receives survey submissions, saves each one as a row in a Google Sheet in your
 * Drive ("Maktab Survey Responses"), and emails you a copy.
 * Setup: script.google.com > New project > paste this > Deploy > New deployment >
 * type "Web app", Execute as: Me, Who has access: Anyone > Deploy. Approve permissions.
 * Copy the Web app URL (ends in /exec) into ENDPOINT in maktab-survey.html.
 */
var NOTIFY_EMAIL = 'mtkhan0768@gmail.com';

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return handle_(e); } finally { lock.releaseLock(); }
}

function handle_(e) {
  var data = JSON.parse(e.postData.contents);
  var sheet = getSheet_();
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getLastRow() ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].filter(String) : [];
  Object.keys(data).forEach(function (k) { if (headers.indexOf(k) < 0) headers.push(k); });
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  var row = headers.map(function (h) {
    var v = data[h];
    return Array.isArray(v) ? v.join('; ') : (v === undefined ? '' : v);
  });
  // If this email already submitted, overwrite that row instead of adding a new one.
  var existing = findRowByEmail_(sheet, headers, data['Email']);
  var updated = existing > 0;
  if (updated) {
    sheet.getRange(existing, 1, 1, sheet.getLastColumn()).clearContent();
    sheet.getRange(existing, 1, 1, row.length).setValues([row]);
  } else {
    sheet.appendRow(row);
  }
  var body = Object.keys(data).map(function (k) {
    var v = data[k]; return k + ': ' + (Array.isArray(v) ? v.join('; ') : v);
  }).join('\n\n');
  MailApp.sendEmail(NOTIFY_EMAIL, (updated ? 'Updated' : 'New') + ' Maktab survey response', body + '\n\nAll responses: ' + sheet.getParent().getUrl());
  return ContentService.createTextOutput('ok');
}

function findRowByEmail_(sheet, headers, email) {
  email = String(email || '').trim().toLowerCase();
  var col = headers.indexOf('Email') + 1;
  var last = sheet.getLastRow();
  if (!email || !col || last < 2) return 0;
  var vals = sheet.getRange(2, col, last - 1, 1).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]).trim().toLowerCase() === email) return i + 2;
  }
  return 0;
}

function getSheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id).getSheets()[0];
  var ss = SpreadsheetApp.create('Maktab Survey Responses');
  props.setProperty('SHEET_ID', ss.getId());
  return ss.getSheets()[0];
}
