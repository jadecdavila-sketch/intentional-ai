// Intentional AI discovery session: shared question page backend (Google Apps Script).
// 1. Create a new Google Sheet (any name), then Extensions > Apps Script.
// 2. Replace the code there with this file and save.
// 3. Deploy > New deployment > type "Web app". Execute as: Me. Who has access: Anyone. Deploy.
// 4. Copy the web app URL (ends in /exec) into questions/config.js on the site.

const SHEET_NAME = 'Shared';
const HEADERS = ['Updated', 'Kind', 'Key', 'Value'];
const KINDS = ['asked', 'answer', 'question', 'note'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  } else if (String(sh.getRange(1, 2).getValue()) !== 'Kind') {
    // An earlier version could write over the header row; put the header back above it.
    sh.insertRowBefore(1);
    sh.getRange(1, 1, 1, 4).setValues([HEADERS]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const sh = sheet_();
  const last = sh.getLastRow();
  const rows = last >= 2 ? sh.getRange(2, 1, last - 1, 4).getValues() : [];
  return json_({ ok: true, items: rows.map(r => ({ kind: String(r[1]), key: String(r[2]), value: r[3] === true ? 'true' : r[3] === false ? 'false' : String(r[3]) })) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    const items = (Array.isArray(body.items) ? body.items : []).slice(0, 50);
    const sh = sheet_();
    const last = sh.getLastRow();
    const ids = last >= 2 ? sh.getRange(2, 2, last - 1, 2).getValues().map(r => r[0] + '|' + r[1]) : [];
    items.forEach(it => {
      const kind = String(it.kind || '');
      const key = String(it.key || '').replace(/[^a-z0-9-]/gi, '').slice(0, 60);
      if (KINDS.indexOf(kind) < 0 || !key) return;
      let value = it.value;
      value = kind === 'asked' ? String(value === true || value === 'true') : String(value == null ? '' : value).slice(0, 20000);
      // Store text as plain text so the Sheet never treats it as a formula.
      const row = [new Date(), kind, key, value];
      const idx = ids.indexOf(kind + '|' + key);
      if (idx >= 0) {
        sh.getRange(idx + 2, 1, 1, 4).setNumberFormat('@').setValues([row]);
        sh.getRange(idx + 2, 1).setNumberFormat('yyyy-mm-dd hh:mm');
      } else {
        const r = sh.getLastRow() + 1;
        sh.getRange(r, 1, 1, 4).setNumberFormat('@').setValues([row]);
        sh.getRange(r, 1).setNumberFormat('yyyy-mm-dd hh:mm');
        ids.push(kind + '|' + key);
      }
    });
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
