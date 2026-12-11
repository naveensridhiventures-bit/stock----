/*****************************************************************
 *  COLD ROOM STOCK LEDGER – Google Apps Script backend
 *  Database  : this Google Sheet (tabs are created automatically)
 *  Photos    : Google Drive folder "Stock Ledger Photos" (sub-folder per date)
 *
 *  1. Change SECRET_KEY below (this is the PIN you type in the app).
 *  2. Run  setup  once (Run ▶ setup) and allow permissions.
 *  3. Deploy ▶ New deployment ▶ Web app
 *        Execute as : Me
 *        Who has access : Anyone
 *  4. Open the Web app URL on your phone ▶ "Add to Home screen".
 *****************************************************************/

const SECRET_KEY   = 'CHANGE_ME';              // <-- CHANGE THIS PIN
const IMAGE_FOLDER = 'Stock Ledger Photos';

const TABLES = {
  entries: { name: 'Entries', key: 'id',
    cols: ['id','date','type','qty','packets','sign','refDate','status','doneDate','note','createdAt','updatedAt'] },
  days:    { name: 'Days', key: 'date',
    cols: ['date','opening','closing','prevOverride','remark','notes','updatedAt'] },
  images:  { name: 'Images', key: 'id',
    cols: ['id','date','category','caption','fileId','url','createdAt'] }
};

const SUMMARY_COLS = ['Date','Yesterday Closing','Opening','Purchase / Production','Vehicle Loaded',
  'Porter Loaded','Porter Packets','Vehicle Return','Mixing','Damage','Others','Stock Balance',
  'Purchase Bill','Bill Difference','Counted Closing','Count Difference','Final Closing','Remark'];

/* ---------- web entry points ---------- */

function doGet() {
  // Serves the app itself (Index.html) – open this URL on the phone.
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Stock Ledger')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Used when the app is hosted outside (GitHub Pages / Netlify) and calls with fetch()
function doPost(e) {
  return ContentService.createTextOutput(handle(e.postData.contents))
    .setMimeType(ContentService.MimeType.JSON);
}

// Used when the app is opened from the Apps Script URL (google.script.run)
function handle(body) {
  try {
    const req = JSON.parse(body);
    if (String(req.key) !== String(SECRET_KEY)) return JSON.stringify({ ok: false, error: 'Wrong PIN' });
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      let out;
      switch (req.action) {
        case 'ping':        out = { ok: true }; break;
        case 'pull':        out = { ok: true, data: pull_() }; break;
        case 'push':        out = { ok: true, done: push_(req.ops || [], req.summary) }; break;
        case 'uploadImage': out = { ok: true, image: uploadImage_(req.image) }; break;
        default:            out = { ok: false, error: 'Unknown action' };
      }
      return JSON.stringify(out);
    } finally { lock.releaseLock(); }
  } catch (err) {
    return JSON.stringify({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- setup ---------- */

function setup() {
  Object.keys(TABLES).forEach(k => sheet_(TABLES[k]));
  summarySheet_();
  folder_();
  SpreadsheetApp.getActive().toast('Stock Ledger ready ✔');
}

function sheet_(def) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.getRange('A:Z').setNumberFormat('@');            // keep everything as plain text (no auto dates)
    sh.getRange(1, 1, 1, def.cols.length).setValues([def.cols]).setFontWeight('bold').setBackground('#dbe8f7');
    sh.setFrozenRows(1);
  }
  return sh;
}

function summarySheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Summary');
  if (!sh) {
    sh = ss.insertSheet('Summary', 0);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange(1, 1, 1, SUMMARY_COLS.length).setValues([SUMMARY_COLS]).setFontWeight('bold').setBackground('#0b5cab').setFontColor('#fff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function folder_() {
  const it = DriveApp.getFoldersByName(IMAGE_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(IMAGE_FOLDER);
}

function dateFolder_(date) {
  const root = folder_();
  const it = root.getFoldersByName(date);
  return it.hasNext() ? it.next() : root.createFolder(date);
}

/* ---------- data ---------- */

function read_(def) {
  const sh = sheet_(def);
  const values = sh.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();
  const head = values.shift() || [];
  return values.filter(r => r[0] !== '').map(r => {
    const o = {};
    head.forEach((h, i) => {
      let v = r[i];
      if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
      o[h] = v === null ? '' : v;
    });
    return o;
  });
}

function pull_() {
  return { entries: read_(TABLES.entries), days: read_(TABLES.days), images: read_(TABLES.images) };
}

function findRow_(sh, key) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const keys = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (let i = 0; i < keys.length; i++) if (String(keys[i][0]) === String(key)) return i + 2;
  return -1;
}

function upsert_(def, row) {
  const sh = sheet_(def);
  const vals = [def.cols.map(c => row[c] === undefined || row[c] === null ? '' : String(row[c]))];
  const r = findRow_(sh, row[def.key]);
  if (r > 0) sh.getRange(r, 1, 1, def.cols.length).setValues(vals);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, def.cols.length).setValues(vals);
}

function remove_(def, key) {
  const sh = sheet_(def);
  const r = findRow_(sh, key);
  if (r < 0) return;
  if (def === TABLES.images) {
    const fileId = sh.getRange(r, def.cols.indexOf('fileId') + 1).getDisplayValue();
    if (fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {} }
  }
  sh.deleteRow(r);
}

function push_(ops, summary) {
  ops.forEach(o => {
    const def = TABLES[o.table];
    if (!def) return;
    if (o.op === 'upsert') upsert_(def, o.row);
    else if (o.op === 'delete') remove_(def, o.key);
  });
  if (summary && summary.length !== undefined) writeSummary_(summary);
  return ops.length;
}

function writeSummary_(rows) {
  const sh = summarySheet_();
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, SUMMARY_COLS.length).clearContent();
  if (!rows.length) return;
  const data = rows.map(r => SUMMARY_COLS.map((_, i) => r[i] === null || r[i] === undefined ? '' : r[i]));
  sh.getRange(2, 1, data.length, SUMMARY_COLS.length).setValues(data);
}

function uploadImage_(img) {
  const m = String(img.dataUrl).match(/^data:(.+?);base64,(.*)$/);
  if (!m) throw new Error('Bad image data');
  const name = img.date + '_' + img.category + '_' + img.id + '.jpg';
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name);
  const file = dateFolder_(img.date).createFile(blob);
  if (img.caption) file.setDescription(img.caption);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  const row = {
    id: img.id, date: img.date, category: img.category, caption: img.caption || '',
    fileId: file.getId(), url: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1600',
    createdAt: img.createdAt || new Date().toISOString()
  };
  upsert_(TABLES.images, row);
  return row;
}
