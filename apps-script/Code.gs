/**
 * Lillian's Address Book backend (Google Apps Script web app).
 *
 * The addresses live in a PRIVATE Google Sheet. This script is the only way in.
 * It returns data only when the PIN matches the PIN stored in Script Properties.
 * The PIN is never written in this file or anywhere in the repo.
 *
 * Script Properties to set (Project Settings > Script Properties):
 *   PIN   the PIN Lillian types in (digits or letters, 4 to 12 characters)
 *
 * The script must be created from the Sheet (Extensions > Apps Script) so it is
 * bound to it. Deploy as a Web app: Execute as "Me", access "Anyone".
 */

var SHEET_NAME = 'Addresses';
var HEADERS = ['Name', 'Street', 'City', 'State', 'Zip', 'Email', 'Notes'];
var MAX_TRIES = 5;      // wrong guesses allowed in a row
var LOCK_MINUTES = 15;  // lockout length after too many wrong guesses
var MAX_LEN = 200;

function doGet(e) {
  var p = (e && e.parameter) || {};
  var out;
  try {
    out = handle_(p);
  } catch (err) {
    out = { ok: false, error: 'server', message: 'Something went wrong. Try again.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function handle_(p) {
  var auth = checkPin_(String(p.pin || ''));
  if (!auth.ok) return auth;

  var action = String(p.action || 'list');
  if (action === 'list') return { ok: true, entries: readAll_() };
  if (action === 'add') return addEntry_(p);
  if (action === 'update') return updateEntry_(p);
  return { ok: false, error: 'bad_action', message: 'Unknown request.' };
}

/* ---------- PIN check with lockout ---------- */

function checkPin_(given) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var props = PropertiesService.getScriptProperties();
    var now = Date.now();
    var until = Number(props.getProperty('LOCK_UNTIL') || 0);
    if (now < until) {
      return {
        ok: false, error: 'locked',
        minutes: Math.ceil((until - now) / 60000),
        message: 'Too many wrong tries. Please wait and try again later.'
      };
    }
    var pin = props.getProperty('PIN');
    if (!pin) {
      return { ok: false, error: 'not_configured', message: 'The PIN has not been set up yet.' };
    }
    if (safeEqual_(given, String(pin))) {
      props.deleteProperty('FAILS');
      return { ok: true };
    }
    var fails = Number(props.getProperty('FAILS') || 0) + 1;
    if (fails >= MAX_TRIES) {
      props.setProperty('LOCK_UNTIL', String(now + LOCK_MINUTES * 60000));
      props.deleteProperty('FAILS');
      return {
        ok: false, error: 'locked', minutes: LOCK_MINUTES,
        message: 'Too many wrong tries. Please wait and try again later.'
      };
    }
    props.setProperty('FAILS', String(fails));
    Utilities.sleep(700); // slow down guessing
    return {
      ok: false, error: 'wrong_pin', triesLeft: MAX_TRIES - fails,
      message: 'That PIN is not right.'
    };
  } finally {
    lock.releaseLock();
  }
}

// Compares every character so timing does not leak how much matched.
function safeEqual_(a, b) {
  var diff = a.length === b.length ? 0 : 1;
  var len = Math.max(a.length, b.length);
  for (var i = 0; i < len; i++) {
    diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  }
  return diff === 0;
}

/* ---------- Sheet access ---------- */

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.getRange(1, 1, 500, HEADERS.length).setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readAll_() {
  var sh = sheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    if (!String(r[0]).trim() && !String(r[1]).trim()) continue;
    out.push({
      id: i + 2, name: r[0], street: r[1], city: r[2],
      state: r[3], zip: r[4], email: r[5], notes: r[6]
    });
  }
  return out;
}

function clean_(v) {
  var s = String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, MAX_LEN);
  // Stop anything that looks like a spreadsheet formula
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function rowFrom_(p) {
  return [clean_(p.name), clean_(p.street), clean_(p.city), clean_(p.state),
          clean_(p.zip), clean_(p.email), clean_(p.notes)];
}

function addEntry_(p) {
  var row = rowFrom_(p);
  if (!row[0]) return { ok: false, error: 'need_name', message: 'Please enter a name.' };
  var sh = sheet_();
  var next = Math.max(sh.getLastRow() + 1, 2);
  var range = sh.getRange(next, 1, 1, HEADERS.length);
  range.setNumberFormat('@');
  range.setValues([row]);
  return { ok: true, entries: readAll_() };
}

function updateEntry_(p) {
  var id = Number(p.id);
  var sh = sheet_();
  if (!id || id < 2 || id > sh.getLastRow()) {
    return { ok: false, error: 'bad_row', message: 'That entry was not found.' };
  }
  var row = rowFrom_(p);
  if (!row[0]) return { ok: false, error: 'need_name', message: 'Please enter a name.' };
  var range = sh.getRange(id, 1, 1, HEADERS.length);
  range.setNumberFormat('@');
  range.setValues([row]);
  return { ok: true, entries: readAll_() };
}

/* ---------- One-time helpers (run from the Apps Script editor) ---------- */

// Creates the Addresses tab with made-up sample entries. Safe to delete the rows later.
function setupSampleData() {
  var sh = sheet_();
  if (sh.getLastRow() > 1) return; // never overwrite real data
  var rows = [
    ['Sample Friend One', '123 Example Street', 'Anytown', 'ZZ', '00001', 'friend.one@example.com', 'Made-up sample'],
    ['Sample Friend Two', '45 Pretend Lane', 'Faketown', 'ZZ', '00002', '', 'Made-up sample, no email'],
    ['Sample Friend Three', '9 Imaginary Road', 'Nowhereville', 'ZZ', '00003', 'friend.three@example.com', 'Made-up sample']
  ];
  var range = sh.getRange(2, 1, rows.length, HEADERS.length);
  range.setNumberFormat('@');
  range.setValues(rows);
}
