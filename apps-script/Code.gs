// Accountability Tracker sync endpoint for csnyder5606.github.io/accountability-tracker
// Paste into the tracker's Google Sheet: Extensions > Apps Script. Deploy as a Web app
// (Execute as: Me, Who has access: Anyone). The app's sync link is <Web app URL>?key=<SYNC_KEY>.
//
// Secrets live in Project Settings > Script Properties, never in this file (the repo is public):
//   SYNC_KEY       a private key you make up (long and random); the sync link carries it as ?key=
//   AGENDA_DOC_ID  optional: ID of the meeting agenda Google Doc (the long string in its URL after /d/).
//                  When set, the app shows its goals table and can mark the owner's goals complete in it.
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
    if (PROPS.getProperty('AGENDA_DOC_ID')) {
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

// ---------- Meeting agenda doc: the table with Owner / Goal / ... / Completed columns ----------
// ticks: { rowKey: 1 | 0 } from the app. Only rows owned by AGENDA_OWNER are ever written,
// and only their "Completed" cell (set to Yes / No). Everything else in the doc is read-only here.
function agenda_(ticks) {
  const id = PROPS.getProperty('AGENDA_DOC_ID');
  const owner = (PROPS.getProperty('AGENDA_OWNER') || 'Scott').trim().toLowerCase();
  const doc = DocumentApp.openById(id);
  const table = findGoalTable_(doc.getBody());
  if (!table) return { rows: [], docUrl: doc.getUrl(), error: 'No table with Owner and Goal columns found' };
  const head = rowTexts_(table.getRow(0)).map(h => h.toLowerCase());
  const col = (name) => head.findIndex(h => h === name || h.indexOf(name) === 0);
  const C = { owner: col('owner'), goal: col('goal'), details: col('details'), due: col('complete date'), done: col('completed') };
  const rows = [], written = [];
  for (let r = 1; r < table.getNumRows(); r++) {
    const tr = table.getRow(r);
    const t = rowTexts_(tr);
    const get = (k) => (C[k] >= 0 && C[k] < t.length ? t[C[k]] : '');
    const ownerTxt = get('owner'), goal = get('goal');
    if (!goal) continue;
    const key = rowKey_(ownerTxt, goal);
    let done = /^y(es)?$/i.test(get('done'));
    if (ticks && Object.prototype.hasOwnProperty.call(ticks, key) && ownerTxt.toLowerCase() === owner && C.done >= 0 && C.done < tr.getNumCells()) {
      const want = Number(ticks[key]) === 1;
      if (want !== done) {
        const cell = tr.getCell(C.done);
        cell.setText(want ? 'Yes' : 'No');
        cell.editAsText().setBold(true);
        done = want;
      }
      written.push(key);
    }
    rows.push({ key, owner: ownerTxt, goal, details: get('details'), due: get('due'), done });
  }
  return { rows, written, docUrl: doc.getUrl() };
}

function findGoalTable_(body) {
  const tables = body.getTables();
  for (let i = 0; i < tables.length; i++) {
    const h = rowTexts_(tables[i].getRow(0)).map(x => x.toLowerCase());
    if (h.indexOf('owner') >= 0 && h.some(x => x.indexOf('goal') === 0)) return tables[i];
  }
  return null;
}

function rowTexts_(row) {
  const out = [];
  for (let c = 0; c < row.getNumCells(); c++) out.push(row.getCell(c).getText().replace(/\s+/g, ' ').trim());
  return out;
}

// Stable id for a row: owner + goal text (editing a goal's wording makes it a new row in the app)
function rowKey_(owner, goal) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, owner.toLowerCase() + '|' + goal.toLowerCase(), Utilities.Charset.UTF_8);
  return 'a' + raw.slice(0, 8).map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

// Strings get a leading apostrophe so Sheets stores them as typed (no auto dates/formulas).
function cell_(v) {
  if (v === undefined || v === null) return '';
  return typeof v === 'string' ? "'" + v : v;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
