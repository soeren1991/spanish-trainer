/**
 * Vocab Trainer — Apps Script backend
 * Paste into Extensions > Apps Script > Code.gs
 * Reads/writes the "Vocabulario" sheet by header name, so you can reorder or sort columns freely.
 */

const SHEET_NAME = 'Vocabulario';
const HEADERS = {
  es: 'Spanish',
  en: 'English',
  ex: 'Example',
  imp: 'Importance',
  correct: 'Times Correct',
  seen: 'Times Seen',
  last: 'Last Practised',
  streak: 'Streak'
};
const KNOWN_LEVEL = 4;
const KNOWN_STREAK = 5;   // correct answers in a row before a word moves to Known

/* ---------- Menu + entry points ---------- */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🇪🇸 Spanish Trainer')
    .addItem('Practise now', 'openTrainer')
    .addItem('Offline app setup', 'showAppSetup')
    .addToUi();
}

// Desktop: opens the trainer as a dialog over the sheet
function openTrainer() {
  const html = HtmlService.createHtmlOutputFromFile('Trainer')
    .setWidth(460)
    .setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, 'Spanish Trainer');
}

// Phone: the same trainer served as a web app (Deploy > New deployment > Web app)
function doGet(e) {
  // The web app is deployed for "Anyone" so the offline app can sync. The page itself needs the key.
  if (!e || !e.parameter || e.parameter.key !== getApiKey_()) {
    return HtmlService.createHtmlOutput('<p style="font-family:Arial;padding:20px">Spanish Trainer: use the offline app, or add ?key=YOUR_KEY to this link.</p>');
  }
  return HtmlService.createHtmlOutputFromFile('Trainer')
    .setTitle('Spanish Trainer')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setFaviconUrl('https://fonts.gstatic.com/s/e/notoemoji/latest/1f1ea_1f1f8/512.png');
}

/* ---------- Data helpers ---------- */

function getSheet_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('Sheet "' + SHEET_NAME + '" not found.');
  return sh;
}

// Maps header names to 1-based column numbers; adds missing tracking columns
function getCols_(sh) {
  const lastCol = sh.getLastColumn();
  const header = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const cols = {};
  Object.keys(HEADERS).forEach(k => {
    let i = header.indexOf(HEADERS[k]);
    if (i === -1 && k === 'correct') i = header.indexOf('No. of Times Correct'); // old file
    if (i === -1) {
      if (['es', 'en'].includes(k)) throw new Error('Missing column "' + HEADERS[k] + '".');
      header.push(HEADERS[k]);
      i = header.length - 1;
      sh.getRange(1, i + 1).setValue(HEADERS[k]);
    }
    cols[k] = i + 1;
  });
  return cols;
}

function readRows_() {
  const sh = getSheet_();
  const cols = getCols_(sh);
  const n = sh.getLastRow() - 1;
  if (n < 1) return { sh, cols, rows: [] };
  const data = sh.getRange(2, 1, n, sh.getLastColumn()).getValues();
  const rows = [];
  data.forEach((r, i) => {
    const es = String(r[cols.es - 1]).trim();
    const en = String(r[cols.en - 1]).trim();
    if (!es || !en) return; // skip blanks / half-filled rows
    rows.push({
      row: i + 2,
      es: es,
      en: en,
      ex: String(r[cols.ex - 1] || '').trim(),
      imp: Number(r[cols.imp - 1]) || 1,
      correct: Number(r[cols.correct - 1]) || 0,
      seen: Number(r[cols.seen - 1]) || 0,
      streak: Number(r[cols.streak - 1]) || 0
    });
  });
  return { sh, cols, rows };
}

/* ---------- Called from the trainer ---------- */

function getSetup() {
  const { rows } = readRows_();
  return levelStats_(rows, KNOWN_LEVEL);
}

/**
 * opts: { count: number|0 (0 = all), levels: number[] (empty = all except known), direction: 'en-es'|'es-en'|'mix' }
 * Words you get right less often come up more.
 */
function getDeck(opts) {
  const { rows } = readRows_();
  const want = (opts.levels && opts.levels.length) ? opts.levels : null;
  let pool = rows.filter(r => want ? want.includes(r.imp) : r.imp !== KNOWN_LEVEL);
  pool.forEach(r => {
    const accuracy = r.seen ? r.correct / r.seen : 0;
    r._score = Math.random() + accuracy * 0.6 + Math.min(r.correct, 10) * 0.04;
  });
  pool.sort((a, b) => a._score - b._score);
  if (opts.count > 0) pool = pool.slice(0, opts.count);
  // final shuffle so the order isn't hardest-first
  for (let i = pool.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [pool[i], pool[j]] = [pool[j], pool[i]];
  }
  return pool.map(r => {
    const dir = opts.direction === 'mix' ? (Math.random() < 0.5 ? 'en-es' : 'es-en') : (opts.direction || 'en-es');
    delete r._score;
    r.dir = dir;
    return r;
  });
}

// Finds the row again by Spanish text in case the sheet was sorted mid-session
function locate_(sh, cols, row, es) {
  if (row >= 2 && row <= sh.getLastRow() && String(sh.getRange(row, cols.es).getValue()).trim() === es) return row;
  const vals = sh.getRange(2, cols.es, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  const i = vals.findIndex(v => String(v[0]).trim() === es);
  return i === -1 ? null : i + 2;
}

function recordResult(row, es, ok) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const cols = getCols_(sh);
    const r = locate_(sh, cols, row, es);
    if (!r) return false;
    const seen = sh.getRange(r, cols.seen);
    seen.setValue((Number(seen.getValue()) || 0) + 1);
    if (ok) {
      const c = sh.getRange(r, cols.correct);
      c.setValue((Number(c.getValue()) || 0) + 1);
    }
    sh.getRange(r, cols.last).setValue(new Date());
    const st = sh.getRange(r, cols.streak), streak = ok ? (Number(st.getValue()) || 0) + 1 : 0;
    st.setValue(streak);
    if (streak >= KNOWN_STREAK) {
      const imp = sh.getRange(r, cols.imp);
      if (Number(imp.getValue()) !== KNOWN_LEVEL) { imp.setValue(KNOWN_LEVEL); return { known: true }; }
    }
    return true;
  } finally {
    lock.releaseLock();
  }
}

// Reverses a recordResult call (Undo button)
function undoResult(row, es, wasOk, prevStreak, prevImp) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const cols = getCols_(sh);
    const r = locate_(sh, cols, row, es);
    if (!r) return false;
    const seen = sh.getRange(r, cols.seen);
    seen.setValue(Math.max((Number(seen.getValue()) || 0) - 1, 0));
    if (wasOk) {
      const c = sh.getRange(r, cols.correct);
      c.setValue(Math.max((Number(c.getValue()) || 0) - 1, 0));
    }
    if (prevStreak !== undefined && prevStreak !== null) sh.getRange(r, cols.streak).setValue(prevStreak);
    if (prevImp !== undefined && prevImp !== null) sh.getRange(r, cols.imp).setValue(prevImp);
    return true;
  } finally {
    lock.releaseLock();
  }
}

// Per-level counts plus a breakdown for the progress panel (same logic runs offline in the app)
function levelStats_(rows, known) {
  const L = {};
  rows.forEach(r => {
    const s = L[r.imp] || (L[r.imp] = { level: r.imp, count: 0, fresh: 0, learning: 0, close: 0, correct: 0, seen: 0, known: r.imp === known });
    s.count++; s.correct += r.correct || 0; s.seen += r.seen || 0;
    if (!r.seen) s.fresh++; else if ((r.streak || 0) >= 3) s.close++; else s.learning++;
  });
  return { total: rows.length, levels: Object.keys(L).map(Number).sort((a, b) => a - b).map(l => L[l]) };
}

// Move a word to another level from the card during practice (4 = Known)
function setLevel(row, es, imp) {
  const sh = getSheet_();
  const cols = getCols_(sh);
  const r = locate_(sh, cols, row, es);
  if (r) sh.getRange(r, cols.imp).setValue(Number(imp) || 1);
  return !!r;
}

function markKnown(row, es) {
  const sh = getSheet_();
  const cols = getCols_(sh);
  const r = locate_(sh, cols, row, es);
  if (r) sh.getRange(r, cols.imp).setValue(KNOWN_LEVEL);
  return !!r;
}

/* ---------- Progress log ---------- */
const PROG_SHEET = 'Progress';

function progSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(PROG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PROG_SHEET);
    sh.appendRow(['Date', 'Section', 'Correct', 'Total', 'Score', 'Key', 'Id']);
    sh.setFrozenRows(1);
    sh.getRange('1:1').setFontWeight('bold').setBackground('#1E2433').setFontColor('#FFFFFF');
    sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 220);
    sh.hideColumns(6, 2);
  }
  return sh;
}

// Called (via the offline queue) after every round. Id makes retries safe.
function logRound(id, key, label, correct, total, ts) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = progSheet_();
    const last = sh.getLastRow();
    if (last > 1) {
      const ids = sh.getRange(2, 7, last - 1, 1).getValues().map(r => String(r[0]));
      if (ids.indexOf(String(id)) !== -1) return true;
    }
    sh.appendRow([new Date(ts), label, correct, total, total ? correct / total : 0, key, String(id)]);
    const r = sh.getLastRow();
    sh.getRange(r, 1).setNumberFormat('dd mmm yyyy, hh:mm');
    sh.getRange(r, 5).setNumberFormat('0%');
    return true;
  } finally {
    lock.releaseLock();
  }
}

function getProgress() {
  const sh = SpreadsheetApp.getActive().getSheetByName(PROG_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues()
    .filter(r => r[5])
    .map(r => ({ id: String(r[6]), k: String(r[5]), c: Number(r[2]), n: Number(r[3]),
                 t: r[0] instanceof Date ? r[0].getTime() : Date.parse(r[0]) || 0 }));
}

// Removes a logged round (used when you undo the last card after a round has finished)
function deleteRound(id) {
  const sh = SpreadsheetApp.getActive().getSheetByName(PROG_SHEET);
  if (!sh || sh.getLastRow() < 2) return true;
  const ids = sh.getRange(2, 7, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  if (i !== -1) sh.deleteRow(i + 2);
  return true;
}


/* ---------- Offline app API (used by the installable app on GitHub Pages) ---------- */
function getApiKey_() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('API_KEY');
  if (!key) { key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8); props.setProperty('API_KEY', key); }
  return key;
}

function showAppSetup() {
  const url = ScriptApp.getService().getUrl();
  const ui = SpreadsheetApp.getUi();
  if (!url) { ui.alert('Deploy first', 'Extensions > Apps Script > Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).', ui.ButtonSet.OK); return; }
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial;font-size:13px;line-height:1.5">' +
    '<p>Paste these into the app’s ⚙ settings:</p>' +
    '<p><b>Sheet link</b><br><input style="width:100%" value="' + url + '" onclick="this.select()"></p>' +
    '<p><b>Key</b><br><input style="width:100%" value="' + getApiKey_() + '" onclick="this.select()"></p>' +
    '<p style="color:#7A7468">Keep the key private. Anyone with both can read and change this vocab list.</p></div>'
  ).setWidth(440).setHeight(260);
  ui.showModalDialog(html, 'Offline app setup');
}

// Link for the app's "Edit in Google Sheets" button
function getSheetUrl() {
  return getSheet_().getParent().getUrl() + '#gid=' + getSheet_().getSheetId();
}

function getAll() {
  return readRows_().rows;
}

const API_FNS = { getAll: getAll, addWord: addWord, updateWord: updateWord, setLevel: setLevel, getSheetUrl: getSheetUrl, recordResult: recordResult, undoResult: undoResult, markKnown: markKnown,
                  logRound: logRound, deleteRound: deleteRound, getProgress: getProgress };

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.key !== getApiKey_()) throw new Error('Wrong key');
    const fn = API_FNS[req.fn];
    if (!fn) throw new Error('Unknown action: ' + req.fn);
    out = { ok: true, data: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// Run this from the Apps Script editor (works on a tablet): shows the Sheet link + Key in the Execution log.
function appSetupInfo() {
  Logger.log('Sheet link: ' + (ScriptApp.getService().getUrl() || 'not deployed yet: Deploy > New deployment > Web app'));
  Logger.log('Key: ' + getApiKey_());
}


// Adds a word from the app's + button. Skips duplicates (same Spanish).
function addWord(es, en, ex, imp) {
  es = String(es || '').trim(); en = String(en || '').trim();
  if (!es || !en) throw new Error('Spanish and English are both needed');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const cols = getCols_(sh);
    const last = sh.getLastRow();
    if (last > 1) {
      const have = sh.getRange(2, cols.es, last - 1, 1).getValues().map(r => String(r[0]).trim().toLowerCase());
      if (have.indexOf(es.toLowerCase()) !== -1) return { dup: true };
    }
    const row = last + 1, vals = new Array(sh.getLastColumn()).fill('');
    vals[cols.es - 1] = es; vals[cols.en - 1] = en; vals[cols.ex - 1] = String(ex || '').trim();
    vals[cols.imp - 1] = Number(imp) || 1; vals[cols.correct - 1] = 0;
    sh.getRange(row, 1, 1, vals.length).setValues([vals]);
    return { row: row };
  } finally {
    lock.releaseLock();
  }
}


// Edits a word from the app's search. Finds it by row, falling back to the original Spanish.
function updateWord(row, origEs, es, en, ex, imp) {
  es = String(es || '').trim(); en = String(en || '').trim();
  if (!es || !en) throw new Error('Spanish and English are both needed');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const cols = getCols_(sh);
    const r = locate_(sh, cols, row, String(origEs || '').trim());
    if (!r) return { missing: true };
    sh.getRange(r, cols.es).setValue(es);
    sh.getRange(r, cols.en).setValue(en);
    sh.getRange(r, cols.ex).setValue(String(ex || '').trim());
    sh.getRange(r, cols.imp).setValue(Number(imp) || 1);
    return { row: r };
  } finally {
    lock.releaseLock();
  }
}
