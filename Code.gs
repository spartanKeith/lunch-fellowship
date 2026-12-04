/**
 * Lunch Fellowship Minutes — Google Apps Script
 *
 * Paste this into Extensions > Apps Script of the "Lunch Fellowship Minutes"
 * Google Sheet, together with an HTML file named "Index" (Index.html).
 *
 * The web app shows the minutes form. Each submission adds:
 *   - one row to the "Submissions" tab (the group's minutes), and
 *   - one row per member to the "Member answers" tab (their Q1–Q3 sharing).
 */

const SUBMISSIONS_SHEET = 'Submissions';
const ANSWERS_SHEET = 'Member answers';
const SUBMISSIONS_HEADERS = ['Submission ID', 'Submitted at', 'Fellowship date', 'Topic',
  'Minute-taker', 'Members present', 'Prayer requests', 'Other notes'];
const ANSWERS_HEADERS = ['Submission ID', 'Submitted at', 'Fellowship date', 'Topic',
  'Minute-taker', 'Member #', 'Member name', 'Q1 sharing', 'Q2 sharing', 'Q3 sharing'];
const MAX_MEMBERS = 30;
const MAX_TEXT = 5000;

/** Serves the form when someone opens the web app link. */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Lunch Fellowship Minutes')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Called from the form with google.script.run.submitMinutes(data). */
function submitMinutes(data) {
  if (!data || typeof data !== 'object') throw new Error('No data received.');

  const taker = clean_(data.taker);
  const date = clean_(data.date);
  if (!taker) throw new Error('Minute-taker is required.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Please pick a valid date.');

  const members = Array.isArray(data.members) ? data.members.slice(0, MAX_MEMBERS) : [];
  if (!members.length) throw new Error('Add at least one member.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const subs = getSheet_(ss, SUBMISSIONS_SHEET, SUBMISSIONS_HEADERS);
    const answers = getSheet_(ss, ANSWERS_SHEET, ANSWERS_HEADERS);

    const id = 'M-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') +
      '-' + Math.floor(Math.random() * 1000).toString().padStart(3, '0');
    const now = new Date();
    const topic = clean_(data.topic);
    const fellowshipDate = toDate_(date);

    subs.appendRow([id, now, fellowshipDate, topic, taker, members.length,
      clean_(data.prayer), clean_(data.notes)].map(safe_));

    const rows = members.map((m, i) => [id, now, fellowshipDate, topic, taker, i + 1,
      clean_(m && m.name) || ('Member ' + (i + 1)),
      clean_(m && m.q1), clean_(m && m.q2), clean_(m && m.q3)].map(safe_));
    answers.getRange(answers.getLastRow() + 1, 1, rows.length, ANSWERS_HEADERS.length).setValues(rows);

    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

/** Run once from the editor if the tabs or headers ever go missing. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  getSheet_(ss, SUBMISSIONS_SHEET, SUBMISSIONS_HEADERS);
  getSheet_(ss, ANSWERS_SHEET, ANSWERS_HEADERS);
}

function getSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function clean_(v) {
  return String(v == null ? '' : v).trim().slice(0, MAX_TEXT);
}

/** Stops typed text like "=SUM(...)" or "+63..." from being read as a formula. */
function safe_(v) {
  if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v;
  return v;
}

function toDate_(s) {
  const p = s.split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2]);
}
