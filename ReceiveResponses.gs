/**
 * Receives survey submissions, saves each one as a row in the "Responses" tab of
 * the "Maktab Survey Responses" Google Sheet in your Drive, and emails you a copy.
 * Only the questions listed in COLUMNS are saved.
 * A repeat submission with the same email updates that person's earlier row.
 *
 * Setup: script.google.com > New project > paste this > Deploy > New deployment >
 * type "Web app", Execute as: Me, Who has access: Anyone > Deploy. Approve permissions.
 * Copy the Web app URL (ends in /exec) into ENDPOINT in index.html.
 *
 * Updating: paste the new code, Deploy > Manage deployments > Edit > New version.
 * Earlier tabs in the spreadsheet are left as they are.
 */
var NOTIFY_EMAIL = 'mtkhan0768@gmail.com';
var TAB_NAME = 'Responses';

// The columns of the sheet, in the order the form asks the questions.
// key = the question text the survey sends (q.t in index.html), header = the
// short column title. Keep these in step with index.html: an answer whose key is
// not listed here is not saved.
var COLUMNS = [
  { key: 'submitted', header: 'Submitted', width: 150 },
  { key: 'Your Name', header: 'Name', width: 150 },
  { key: 'Email', header: 'Email', width: 200 },
  { key: 'Phone Number', header: 'Phone', width: 120 },
  { key: 'Which program would you enroll your children in? (tick all that apply) (boys ages 5–14, girls ages 5–10)', header: 'Enroll In', width: 260 },
  { key: 'How are you connected to Masjid An Namirah?', header: 'Connection to Masjid', width: 220 },
  { key: 'Your address, ZIP code, or nearest intersection', header: 'Address / ZIP', width: 160 },
  { key: 'How many children would you enroll?', header: '# Children', width: 90 },
  { key: 'Child 1', header: 'Child 1', width: 220 },
  { key: 'Child 2', header: 'Child 2', width: 220 },
  { key: 'Child 3', header: 'Child 3', width: 220 },
  { key: 'In the future, would you be interested in a separate class for girls ages 11 and older, taught by a female teacher?', header: 'Girls 11+ Class', width: 130 },
  { key: 'When would you like us to start the program?', header: 'Preferred Start', width: 240 },
  { key: 'Which time works best?', header: 'Best Time', width: 120 },
  { key: 'What monthly fee per child would be manageable for your family?', header: 'Monthly Fee / Child', width: 150 },
  { key: 'Any suggestions for the Maktab?', header: 'Suggestions', width: 360 }
];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return handle_(e); } finally { lock.releaseLock(); }
}

function handle_(e) {
  var data = JSON.parse(e.postData.contents);
  var sheet = getSheet_();

  var row = COLUMNS.map(function (c) {
    var v = data[c.key];
    if (c.key === 'submitted') return toDate_(v);
    return Array.isArray(v) ? v.join('; ') : (v === undefined ? '' : v);
  });

  // If this email already submitted, overwrite that row instead of adding a new one.
  var existing = findRowByEmail_(sheet, data['Email']);
  var target = existing || sheet.getLastRow() + 1;
  var range = sheet.getRange(target, 1, 1, row.length);
  range.setValues([row]).setWrap(true).setVerticalAlignment('top');
  sheet.getRange(target, 1).setNumberFormat('mmm d, yyyy h:mm AM/PM');

  var body = COLUMNS.map(function (c, i) {
    return row[i] === '' ? '' : c.header + ': ' + row[i];
  }).filter(String).join('\n\n');
  MailApp.sendEmail(NOTIFY_EMAIL, (existing ? 'Updated' : 'New') + ' Maktab survey response',
    body + '\n\nAll responses: ' + sheet.getParent().getUrl());
  return ContentService.createTextOutput('ok');
}

/** Run once by hand to create the tab without waiting for a submission. */
function setupSheet() {
  getSheet_();
}

// Returns the responses tab, creating the spreadsheet and the tab if needed,
// and writes the header row.
function getSheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  var ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('Maktab Survey Responses');
  if (!id) props.setProperty('SHEET_ID', ss.getId());

  var sheet = ss.getSheetByName(TAB_NAME) || ss.insertSheet(TAB_NAME, 0);
  var headers = COLUMNS.map(function (c) { return c.header; });
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground('#2f7d5b')
    .setVerticalAlignment('middle').setWrap(true);
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);
  COLUMNS.forEach(function (c, i) { sheet.setColumnWidth(i + 1, c.width); });
  return sheet;
}

function toDate_(v) {
  var d = new Date(v);
  return isNaN(d.getTime()) ? new Date() : d;
}

// Returns the row number of the latest response with this email, or 0.
function findRowByEmail_(sheet, email) {
  email = String(email || '').trim().toLowerCase();
  var col = COLUMNS.map(function (c) { return c.key; }).indexOf('Email') + 1;
  var last = sheet.getLastRow();
  if (!email || last < 2) return 0;
  var vals = sheet.getRange(2, col, last - 1, 1).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]).trim().toLowerCase() === email) return i + 2;
  }
  return 0;
}
