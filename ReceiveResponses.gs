/**
 * Receives survey submissions, saves each one as a row in a Google Sheet in your
 * Drive ("Maktab Survey Responses"), and emails you a copy.
 * A repeat submission with the same email updates that person's earlier row.
 *
 * Setup: script.google.com > New project > paste this > Deploy > New deployment >
 * type "Web app", Execute as: Me, Who has access: Anyone > Deploy. Approve permissions.
 * Copy the Web app URL (ends in /exec) into ENDPOINT in index.html.
 *
 * Updating: paste the new code, Deploy > Manage deployments > Edit > New version.
 * The first submission after that (or running setupSheet once by hand) converts the
 * existing sheet to the short headers and layout below, keeping all old rows.
 */
var NOTIFY_EMAIL = 'mtkhan0768@gmail.com';

// Sheet layout. key = the question text the survey sends (q.t in index.html),
// header = the short column title shown in the sheet, aliases = older titles.
// Keep these keys in step with index.html if you reword a question.
var COLUMNS = [
  { key: 'submitted', header: 'Submitted', width: 150 },
  { key: 'Your Name', header: 'Name', width: 150, aliases: ['Your name'] },
  { key: 'Email', header: 'Email', width: 200 },
  { key: 'Phone Number', header: 'Phone', width: 120, aliases: ['Phone number or email, so we can follow up'] },
  { key: 'How are you connected to Masjid An Namirah?', header: 'Connection to Masjid', width: 220 },
  { key: 'Your address, ZIP code, or nearest intersection', header: 'Address / ZIP', width: 160 },
  { key: 'Do you have children ages 5–14 you would like to enroll in the maktab?', header: 'Has Children 5–14', width: 160 },
  { key: 'Which program would you enroll your children in? (tick all that apply) (boys ages 5–14, girls ages 5–10)', header: 'Enroll In', width: 260 },
  { key: 'Which type of program would you prefer for your children?', header: 'Program Preference', width: 260 },
  { key: 'How many children would you enroll?', header: '# Children', width: 90 },
  { key: 'Child 1', header: 'Child 1', width: 220 },
  { key: 'Child 2', header: 'Child 2', width: 220 },
  { key: 'Child 3', header: 'Child 3', width: 220 },
  { key: 'Child 4', header: 'Child 4', width: 220 },
  { key: 'Child 5', header: 'Child 5', width: 220 },
  { key: 'In the future, would you be interested in a separate class for girls ages 11 and older, taught by a female teacher?', header: 'Girls 11+ Class', width: 130 },
  { key: 'When would you like us to start the program?', header: 'Preferred Start', width: 240 },
  { key: 'Which time works best?', header: 'Best Time', width: 120 },
  { key: 'What monthly fee per child would be manageable for your family?', header: 'Monthly Fee / Child', width: 150 },
  { key: 'Which subjects matter most to you?', header: 'Top Subjects (max 3)', width: 320 },
  { key: 'Any suggestions for the Maktab?', header: 'Suggestions', width: 360 }
];

var KEY_TO_HEADER = {};
COLUMNS.forEach(function (c) {
  KEY_TO_HEADER[c.key] = c.header;
  (c.aliases || []).forEach(function (a) { KEY_TO_HEADER[a] = c.header; });
});
var EMAIL_HEADER = 'Email';
var SUBMITTED_HEADER = 'Submitted';

function headerFor_(key) { return KEY_TO_HEADER[key] || key; }

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return handle_(e); } finally { lock.releaseLock(); }
}

function handle_(e) {
  var data = JSON.parse(e.postData.contents);
  var sheet = getSheet_();
  var headers = ensureHeaders_(sheet, data);

  var byHeader = {};
  Object.keys(data).forEach(function (k) { byHeader[headerFor_(k)] = data[k]; });
  var row = headers.map(function (h) {
    var v = byHeader[h];
    if (h === SUBMITTED_HEADER) return toDate_(v);
    return Array.isArray(v) ? v.join('; ') : (v === undefined ? '' : v);
  });

  // If this email already submitted, overwrite that row instead of adding a new one.
  var existing = findRowByEmail_(sheet, headers, byHeader[EMAIL_HEADER]);
  var updated = existing > 0;
  if (updated) {
    sheet.getRange(existing, 1, 1, sheet.getLastColumn()).clearContent();
    sheet.getRange(existing, 1, 1, row.length).setValues([row]);
  } else {
    sheet.appendRow(row);
  }
  formatBody_(sheet);

  var body = Object.keys(data).map(function (k) {
    var v = data[k]; return headerFor_(k) + ': ' + (Array.isArray(v) ? v.join('; ') : v);
  }).join('\n\n');
  MailApp.sendEmail(NOTIFY_EMAIL, (updated ? 'Updated' : 'New') + ' Maktab survey response',
    body + '\n\nAll responses: ' + sheet.getParent().getUrl());
  return ContentService.createTextOutput('ok');
}

/** Run once by hand if you want to convert the sheet without waiting for a submission. */
function setupSheet() {
  var sheet = getSheet_();
  ensureHeaders_(sheet, {});
}

// Returns the sheet's header row, converting an old-layout sheet and adding a
// column for any answer the layout does not know about.
function ensureHeaders_(sheet, data) {
  var headers = readHeaders_(sheet);
  if (!headers.length || headers[0] !== SUBMITTED_HEADER) {
    migrate_(sheet);
    headers = readHeaders_(sheet);
  }
  var added = false;
  Object.keys(data).forEach(function (k) {
    var h = headerFor_(k);
    if (headers.indexOf(h) < 0) { headers.push(h); added = true; }
  });
  if (added) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    formatHeader_(sheet, headers.length);
  }
  return headers;
}

function readHeaders_(sheet) {
  if (!sheet.getLastRow()) return [];
  return sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0]
    .map(function (h) { return String(h).trim(); })
    .filter(String);
}

// Rewrites the sheet into the COLUMNS layout, keeping every old answer.
function migrate_(sheet) {
  var newHeaders = COLUMNS.map(function (c) { return c.header; });
  var old = sheet.getLastRow() ? sheet.getDataRange().getValues() : [];
  var rows = [];
  if (old.length > 1) {
    var map = old[0].map(function (h, j) {
      h = String(h).trim();
      if (!h) return j === 0 ? SUBMITTED_HEADER : '';
      return headerFor_(h);
    });
    map.forEach(function (h) { if (h && newHeaders.indexOf(h) < 0) newHeaders.push(h); });
    old.slice(1).forEach(function (r) {
      var out = newHeaders.map(function () { return ''; });
      var hasAnswers = false;
      r.forEach(function (v, j) {
        var h = map[j];
        if (!h || v === '') return;
        if (h !== SUBMITTED_HEADER) hasAnswers = true;
        out[newHeaders.indexOf(h)] = h === SUBMITTED_HEADER ? toDate_(v) : v;
      });
      if (hasAnswers) rows.push(out); // drops blank test rows that only have a timestamp
    });
  }
  sheet.clear();
  sheet.getRange(1, 1, 1, newHeaders.length).setValues([newHeaders]);
  if (rows.length) sheet.getRange(2, 1, rows.length, newHeaders.length).setValues(rows);
  formatHeader_(sheet, newHeaders.length);
  formatBody_(sheet);
}

function formatHeader_(sheet, ncols) {
  var range = sheet.getRange(1, 1, 1, ncols);
  range.setFontWeight('bold').setFontColor('#ffffff').setBackground('#2f7d5b')
    .setVerticalAlignment('middle').setWrap(true);
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);
  var headers = range.getValues()[0];
  headers.forEach(function (h, i) {
    var col = COLUMNS.filter(function (c) { return c.header === h; })[0];
    sheet.setColumnWidth(i + 1, col ? col.width : 200);
  });
}

function formatBody_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return;
  var body = sheet.getRange(2, 1, last - 1, sheet.getLastColumn());
  body.setWrap(true).setVerticalAlignment('top');
  sheet.getRange(2, 1, last - 1, 1).setNumberFormat('mmm d, yyyy h:mm AM/PM');
  // Phone numbers like (646) 707-7024 stay as text.
  var headers = readHeaders_(sheet);
  var ph = headers.indexOf('Phone') + 1;
  if (ph) sheet.getRange(2, ph, last - 1, 1).setNumberFormat('@');
}

function toDate_(v) {
  if (v instanceof Date) return v;
  var d = new Date(v);
  return isNaN(d.getTime()) ? (v === undefined ? '' : v) : d;
}

function findRowByEmail_(sheet, headers, email) {
  email = String(email || '').trim().toLowerCase();
  var col = headers.indexOf(EMAIL_HEADER) + 1;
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
