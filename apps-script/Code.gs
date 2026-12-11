/** @OnlyCurrentDoc */
// Shared talking-point edits for the MEE-360L presenter guide.
// Deployed as a web app (execute as the owner, access: anyone).
// Each save or restore is appended as a row, so the sheet keeps the full history.

const SHEET = 'Edits';
const KEY_RE = /^(?:[1-9]|5a|5b)\|(?:\d{1,2}|hand)$/;

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(['Time', 'Key', 'Action', 'By', 'Bullets (JSON)']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function current_() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const out = {};
  rows.forEach(r => {
    const [at, key, action, by, json] = r;
    if (action === 'restore') { delete out[key]; return; }
    try { out[key] = { say: JSON.parse(json), by: String(by), at: new Date(at).toISOString() }; } catch (e) {}
  });
  return out;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, edits: current_() });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad json' }); }
  const key = String(b.key || '');
  const action = b.action === 'restore' ? 'restore' : 'save';
  const by = String(b.by || 'someone').replace(/^[=+\-@]+/, '').slice(0, 40);
  if (!KEY_RE.test(key)) return json_({ ok: false, error: 'bad key' });
  let say = [];
  if (action === 'save') {
    if (!Array.isArray(b.say)) return json_({ ok: false, error: 'bad bullets' });
    say = b.say.map(s => String(s).trim().slice(0, 600)).filter(Boolean).slice(0, 12);
    if (!say.length) return json_({ ok: false, error: 'empty' });
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet_().appendRow([new Date(), key, action, by, action === 'save' ? JSON.stringify(say) : '']);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true, edits: current_() });
}
