// Accountability Tracker sync endpoint for csnyder5606.github.io/accountability-tracker
// Paste into the tracker's Google Sheet: Extensions > Apps Script. Deploy as a Web app
// (Execute as: Me, Who has access: Anyone). The app's sync link is <Web app URL>?key=<SYNC_KEY>.
//
// Secrets live in Project Settings > Script Properties, never in this file (the repo is public):
//   SYNC_KEY       a private key you make up (long and random); the sync link carries it as ?key=
//   AGENDA_DOC_ID  optional: ID of the meeting agenda Google Doc, used only for the app's "Open doc" link.
//                  Meeting goals come from the Sheet's "Agenda" tab (Claude keeps it in step with the doc).
//   AGENDA_OWNER   optional: whose rows the app can tick off (default Scott)
//
// Tabs (created automatically on first sync):
//   Daily   one row per day          (key: date, yyyy-mm-dd)
//   Weekly  one row per Mon–Sun week (key: week = the Monday, yyyy-mm-dd)
//   Goals   one row per goal         (key: id) with text, list, status and timestamps
// New fields the app sends become new columns automatically.
const PROPS = PropertiesService.getScriptProperties();
const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
const TABLES = {
  daily:  { sheet: 'Daily',  key: 'date', valid: (k) => DATE_RE.test(k), sort: true },
  weekly: { sheet: 'Weekly', key: 'week', valid: (k) => DATE_RE.test(k), sort: true },
  goals:  { sheet: 'Goals',  key: 'id',   valid: (k) => /^[A-Za-z0-9_-]{4,40}$/.test(k), sort: false },
};

function doGet(e) { return handle_(e, null); }
function doPost(e) {
  let body;
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return out_({ ok: false, error: 'Bad JSON' }); }
  return handle_(e, body);
}

function handle_(e, body) {
  const key = PROPS.getProperty('SYNC_KEY');
  if (!key || !e || !e.parameter || e.parameter.key !== key) return out_({ ok: false, error: 'Bad key' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const res = { ok: true };
    Object.keys(TABLES).forEach(name => {
      const t = TABLES[name];
      const sh = sheet_(t);
      const rows = body && body.tables && body.tables[name];
      if (rows && typeof rows === 'object') applyRows_(sh, t, rows);
      res[name] = readAll_(sh, t);
    });
    if (SpreadsheetApp.getActive().getSheetByName('Agenda')) {
      try { res.agenda = agenda_(body && body.agenda); }
      catch (err) { res.agendaError = String(err && err.message || err); }
    }
    return out_(res);
  } finally {
    lock.releaseLock();
  }
}

function sheet_(t) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(t.sheet) || ss.insertSheet(t.sheet);
  if (sh.getLastRow() === 0) { sh.getRange(1, 1).setValue(t.key); sh.setFrozenRows(1); }
  sh.getRange('A:A').setNumberFormat('@'); // keys stay plain text (no auto dates)
  return sh;
}

function keyStr_(v) {
  return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v).trim();
}

function readAll_(sh, t) {
  const out = {};
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2) return out;
  const vals = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const head = vals[0].map(String);
  for (let r = 1; r < vals.length; r++) {
    const k = keyStr_(vals[r][0]);
    if (!t.valid(k)) continue;
    const rec = {};
    for (let c = 1; c < head.length; c++) {
      const v = vals[r][c];
      if (!head[c] || v === '' || v === null) continue;
      rec[head[c]] = v instanceof Date ? v.toISOString() : v;
    }
    if (Object.keys(rec).length) out[k] = rec;
  }
  return out;
}

// rows: { key: record | null }  (null = delete that row)
function applyRows_(sh, t, rows) {
  let head = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
  const newCols = [];
  Object.keys(rows).forEach(k => {
    const rec = rows[k];
    if (rec && typeof rec === 'object') Object.keys(rec).forEach(c => { if (head.indexOf(c) < 0 && newCols.indexOf(c) < 0) newCols.push(c); });
  });
  if (newCols.length) {
    sh.getRange(1, head.length + 1, 1, newCols.length).setValues([newCols]);
    head = head.concat(newCols);
  }
  const lastRow = sh.getLastRow();
  const keys = lastRow > 1 ? sh.getRange(2, 1, lastRow - 1, 1).getValues().map(r => keyStr_(r[0])) : [];
  const toDelete = [];
  Object.keys(rows).forEach(k => {
    if (!t.valid(k)) return;
    const rec = rows[k];
    const idx = keys.indexOf(k);
    if (!rec || typeof rec !== 'object') { if (idx >= 0) toDelete.push(idx + 2); return; }
    const line = head.map((h, i) => (i === 0 ? k : cell_(rec[h])));
    const row = idx >= 0 ? idx + 2 : keys.length + 2;
    sh.getRange(row, 1, 1, head.length).setValues([line]);
    if (idx < 0) keys.push(k);
  });
  toDelete.sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
  if (t.sort && sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).sort(1);
}

// ---------- Meeting goals: the "Agenda" tab, a copy of the goals table in the meeting agenda doc ----------
// Claude copies the doc's table into this tab, and copies completions back to the doc, on request.
// Columns: key | owner | goal | details | due | done.  ticks: { key: 1 | 0 } from the app.
// Only rows owned by AGENDA_OWNER are ever changed, and only their "done" cell.
const AGENDA_HEAD = ['key', 'owner', 'goal', 'details', 'due', 'done'];
function agenda_(ticks) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Agenda');
  const id = PROPS.getProperty('AGENDA_DOC_ID');
  const docUrl = id ? 'https://docs.google.com/document/d/' + id + '/edit' : '';
  if (!sh || sh.getLastRow() < 2) return { rows: [], written: [], docUrl };
  const owner = (PROPS.getProperty('AGENDA_OWNER') || 'Scott').trim().toLowerCase();
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, AGENDA_HEAD.length).getValues();
  const rows = [], written = [];
  vals.forEach((v, i) => {
    const key = String(v[0]).trim(), ownerTxt = String(v[1]).trim(), goal = String(v[2]).trim();
    if (!key || !goal) return;
    let done = v[5] === true || /^(y|yes|true|1)$/i.test(String(v[5]).trim());
    if (ticks && Object.prototype.hasOwnProperty.call(ticks, key) && ownerTxt.toLowerCase() === owner) {
      const want = Number(ticks[key]) === 1;
      if (want !== done) { sh.getRange(i + 2, 6).setValue(want ? 'Yes' : 'No'); done = want; }
      written.push(key);
    }
    rows.push({ key, owner: ownerTxt, goal, details: String(v[3]), due: String(v[4]), done });
  });
  return { rows, written, docUrl };
}

// Strings get a leading apostrophe so Sheets stores them as typed (no auto dates/formulas).
function cell_(v) {
  if (v === undefined || v === null) return '';
  return typeof v === 'string' ? "'" + v : v;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
