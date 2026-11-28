/**
 * YSchool family log: Google Apps Script bound to a Google Sheet.
 *
 * Setup (once):
 *  1. Create a Google Sheet (any name, e.g. "YSchool Log").
 *  2. Extensions → Apps Script → replace everything with this file → Save.
 *  3. Change PIN below to your own PIN (letters/numbers). Save again.
 *  4. Deploy → New deployment → type "Web app"
 *       Execute as: Me · Who has access: Anyone → Deploy → allow access.
 *  5. Copy the Web app URL (ends with /exec).
 *
 * POST  (from YSchool apps)  body {"events":[...]}  → appends rows, ignores ids it already has
 * GET   ?pin=PIN&days=60     (from DJ Hub)          → {"ok":true,"rows":[...]}
 */
const PIN = 'CHANGE-ME';
const SHEET = 'Log';
const COLS = ['id', 'received', 'ts', 'local', 'tz', 'device', 'app', 'subject', 'type', 'mode',
              'stage', 'title', 'score', 'total', 'pct', 'secs', 'xp', 'done', 'extra'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, sh.getMaxRows(), COLS.length).setNumberFormat('@'); // keep text as text (no auto dates)
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const events = (body.events || []).slice(0, 100);
    const sh = sheet_();
    const last = sh.getLastRow();
    const have = new Set(last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : []);
    const now = new Date().toISOString();
    const rows = events
      .filter(ev => ev && ev.id && !have.has(String(ev.id)))
      .map(ev => COLS.map(c => {
        if (c === 'received') return now;
        if (c === 'extra') return JSON.stringify(ev.extra || {});
        const v = ev[c];
        return v === undefined || v === null ? '' : String(v).slice(0, 500);
      }));
    if (rows.length) {
      const r = sh.getRange(sh.getLastRow() + 1, 1, rows.length, COLS.length);
      r.setNumberFormat('@');
      r.setValues(rows);
    }
    return out_({ ok: true, added: rows.length });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (PIN === 'CHANGE-ME' || p.pin !== PIN) return out_({ ok: false, error: 'pin' });
  const days = Math.max(1, Math.min(400, Number(p.days) || 60));
  const since = Date.now() - days * 864e5;
  const values = sheet_().getDataRange().getValues();
  const head = values.shift();
  const rows = values
    .map(r => Object.fromEntries(head.map((k, i) => [k, r[i]])))
    .filter(r => new Date(r.ts).getTime() >= since);
  return out_({ ok: true, rows });
}
