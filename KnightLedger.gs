/**
 * KNIGHT'S LEDGER - Google Sheets script for the Knight's Quest app.  (version 2)
 *
 * 1. Change SECRET below to your own long password (letters and numbers only,
 *    20+ characters). The app's Settings tab can make one for you.
 * 2. Run setup() once (pick it in the function menu, press Run, allow access).
 * 3. Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone".
 *    Updating an existing script? Use Deploy > Manage deployments > pencil >
 *    Version: New version > Deploy, so the web app URL stays the same.
 * 4. Paste the Web app URL and the same SECRET into the app's Settings tab.
 *
 * The SECRET lives only here (in your Google account) and on your phone.
 * Never put it in the app's code or on GitHub.
 */

const SECRET = 'CHANGE-ME-123';

const LOG = 'Log';
const SUMMARY = 'Summary';
const HEAD = ['Date', 'Strength', 'Wisdom', 'Discipline', 'Chivalry', 'Stewardship',
  'Strength XP', 'Wisdom XP', 'Discipline XP', 'Chivalry XP', 'Stewardship XP',
  'Discipline bonus', 'Streak bonus', 'Day total XP', 'Prestige', 'Glory', 'Glory XP'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let log = ss.getSheetByName(LOG) || ss.insertSheet(LOG);
  log.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
  log.getRange('A:A').setNumberFormat('@');
  log.setFrozenRows(1);
  log.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#2a2d40').setFontColor('#f2c14e');

  let sum = ss.getSheetByName(SUMMARY) || ss.insertSheet(SUMMARY);
  sum.clear();
  const rows = [
    ['Stat', 'Lifetime XP', 'Good days', 'Good days (last 30)'],
    ['Strength', '=SUM(Log!G2:G)', '=COUNTIF(Log!B2:B,"Yes")', '=SUMPRODUCT((Log!B2:B="Yes")*(Log!A2:A>=TEXT(TODAY()-29,"yyyy-mm-dd")))'],
    ['Wisdom', '=SUM(Log!H2:H)', '=COUNTIF(Log!C2:C,"Yes")', '=SUMPRODUCT((Log!C2:C="Yes")*(Log!A2:A>=TEXT(TODAY()-29,"yyyy-mm-dd")))'],
    ['Discipline', '=SUM(Log!I2:I)', '=COUNTIF(Log!D2:D,"Yes")', '=SUMPRODUCT((Log!D2:D="Yes")*(Log!A2:A>=TEXT(TODAY()-29,"yyyy-mm-dd")))'],
    ['Chivalry', '=SUM(Log!J2:J)', '=COUNTIF(Log!E2:E,"Yes")', '=SUMPRODUCT((Log!E2:E="Yes")*(Log!A2:A>=TEXT(TODAY()-29,"yyyy-mm-dd")))'],
    ['Stewardship', '=SUM(Log!K2:K)', '=COUNTIF(Log!F2:F,"Yes")', '=SUMPRODUCT((Log!F2:F="Yes")*(Log!A2:A>=TEXT(TODAY()-29,"yyyy-mm-dd")))'],
    ['Glory', '=SUM(Log!Q2:Q)', '=COUNTIF(Log!P2:P,"Yes")', '=SUMPRODUCT((Log!P2:P="Yes")*(Log!A2:A>=TEXT(TODAY()-29,"yyyy-mm-dd")))'],
    ['Streak bonuses', '=SUM(Log!M2:M)', '', ''],
    ['Lifetime total', '=SUM(Log!N2:N)', '=COUNTA(Log!A2:A)&" days logged"', '']
  ];
  sum.getRange(1, 1, rows.length, 4).setValues(rows);
  sum.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#2a2d40').setFontColor('#f2c14e');
  sum.autoResizeColumns(1, 4);
}

// Each day is  YYYY-MM-DD:abcdef:disciplineBonus:streakBonus:prestige  (1 = Good, 0 = Bad, - = not asked)
function parseDays_(list) {
  const days = [];
  list.forEach(function (s) {
    const f = String(s).split(':');
    if (f.length !== 5 || !/^\d{4}-\d{2}-\d{2}$/.test(f[0]) || !/^[01]{5}[01-]?$/.test(f[1])) return;
    const a = f[1].slice(0, 5).split('').map(Number);
    const gl = f[1].charAt(5);
    const xp = a.map(function (v) { return v ? 20 : 0; });
    const db = Number(f[2]) || 0, sb = Number(f[3]) || 0;
    const gxp = gl === '1' ? 25 : 0;
    xp[2] += db;
    const total = xp.reduce(function (s, v) { return s + v; }, 0) + sb + gxp;
    days.push([f[0]].concat(a.map(function (v) { return v ? 'Yes' : 'No'; }), xp,
      [db, sb, total, Number(f[4]) || 0, gl === '1' ? 'Yes' : gl === '0' ? 'No' : '', gl === '' || gl === '-' ? '' : gxp]));
  });
  return days;
}

// Adds new days and replaces days that are already in the Sheet (matched by date).
function upsert_(days) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(LOG);
    if (!sh) { setup(); sh = ss.getSheetByName(LOG); }
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
    const last = sh.getLastRow();
    const dates = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];
    days.forEach(function (row) {
      const i = dates.indexOf(row[0]);
      if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
      else { sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]); dates.push(row[0]); }
    });
    if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).sort(1);
  } finally {
    lock.releaseLock();
  }
  return days.length;
}

// Reads every day back out of the Sheet as [date, 'abcdef', prestige].
function readDays_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG);
  if (!sh || sh.getLastRow() < 2) return [];
  const yn = function (v) { return v === 'Yes' ? '1' : v === 'No' ? '0' : '-'; };
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getDisplayValues()
    .filter(function (r) { return /^\d{4}-\d{2}-\d{2}$/.test(r[0]); })
    .map(function (r) { return [r[0], r.slice(1, 6).map(yn).join('') + yn(r[15]), Number(r[14]) || 0]; });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// The hosted app talks to this. The key travels inside the request body, not the web address.
//   {k: SECRET, action: 'save', days: ['2026-12-07:111101:0:0:0', ...]}
//   {k: SECRET, action: 'load'}
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad request' }); }
  if (!b || b.k !== SECRET) return json_({ ok: false, error: 'wrong key' });
  if (b.action === 'load') return json_({ ok: true, days: readDays_() });
  if (b.action === 'save') {
    const days = parseDays_(Array.isArray(b.days) ? b.days : []);
    return json_({ ok: true, saved: days.length ? upsert_(days) : 0 });
  }
  return json_({ ok: false, error: 'unknown action' });
}

// Older link-style sync (?k=SECRET&d=day_day_day), kept so the old Claude version still works
// during the move. You can delete doGet once you only use the hosted app.
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.k !== SECRET) return page_('Wrong key', 'The secret key in the app does not match this script.', false);
  const days = parseDays_(String(p.d || '').split('_').filter(String));
  if (!days.length) return page_('Nothing to save', 'No days were sent.', false);
  upsert_(days);
  return page_('Ledger updated', days.length + (days.length === 1 ? ' day' : ' days') + ' recorded in your Google Sheet. You can close this tab.', true);
}

function page_(title, msg, ok) {
  const c = ok ? '#5fbf4a' : '#e0533d';
  const html = '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<link href="https://fonts.googleapis.com/css2?family=Press+Start+2P&family=VT323&display=swap" rel="stylesheet">' +
    '<div style="min-height:100vh;margin:0;background:#15161f;display:flex;align-items:center;justify-content:center;padding:20px;box-sizing:border-box">' +
    '<div style="background:#2a2d40;border:4px solid #000;box-shadow:inset 4px 4px 0 #3d4160,inset -4px -4px 0 #1b1d2a;padding:24px;max-width:420px;text-align:center">' +
    '<h1 style="font:16px \'Press Start 2P\',monospace;color:' + c + ';margin:0 0 16px;line-height:1.5">' + title + '</h1>' +
    '<p style="font:22px/1.3 VT323,monospace;color:#e9dcb5;margin:0">' + msg + '</p></div></div>';
  return HtmlService.createHtmlOutput(html).setTitle("Knight's Ledger");
}
