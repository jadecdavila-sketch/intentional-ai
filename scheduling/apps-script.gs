// Discovery session picks: Google Apps Script backend.
// Paste this into the Sheet's Extensions > Apps Script, then Deploy > New deployment > Web app
// (Execute as: Me, Who has access: Anyone). Copy the web app URL into config.js on the site.

const SHEET_NAME = 'Picks';
const HEADERS = ['Updated', 'Name', 'Picks', 'Voter ID'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function readAll_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 4).getValues().map(r => ({
    updated: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
    name: String(r[1]),
    picks: String(r[2]).split(',').map(s => s.trim()).filter(Boolean),
    id: String(r[3]),
  }));
}

function doGet() {
  return json_({ ok: true, responses: readAll_().map(r => ({ name: r.name, picks: r.picks, id: r.id })) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const id = String(body.id || '').slice(0, 64);
    const name = String(body.name || '').trim().slice(0, 40);
    const picks = (Array.isArray(body.picks) ? body.picks : [])
      .map(p => String(p).replace(/[^a-z0-9-]/gi, '').slice(0, 20))
      .filter(Boolean)
      .slice(0, 50);
    if (!id) return json_({ ok: false, error: 'missing id' });

    const sh = sheet_();
    const last = sh.getLastRow();
    const ids = last >= 2 ? sh.getRange(2, 4, last - 1, 1).getValues().map(r => String(r[0])) : [];
    const row = [new Date(), name, picks.join(', '), id];
    const idx = ids.indexOf(id);
    if (idx >= 0) {
      sh.getRange(idx + 2, 1, 1, 4).setValues([row]);
    } else {
      sh.appendRow(row);
    }
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
