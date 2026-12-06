/**
 * Receiver for the onboarding app (paste into: Google Sheet > Extensions > Apps Script).
 * Each confirmed employee is added (or updated) as one row in the first sheet,
 * and the ID / bank photos are saved to a Drive folder with links in the row.
 */
const TOKEN = 'PUT_YOUR_PASSWORD_HERE'; // must match "رمز الإرسال" in the app settings
const FOLDER_NAME = 'صور التعيين';

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.token !== TOKEN) return out_({ ok: false, error: 'unauthorized' });

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
      const headers = ['المعرف'].concat(body.headers, ['صورة الهوية', 'صورة البنك', 'وقت الاستلام']);
      if (sh.getLastRow() === 0) {
        sh.appendRow(headers);
        sh.setFrozenRows(1);
        sh.setRightToLeft(true);
        sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e3f2ef');
      }

      // Update the employee's row if it was sent before, else add a new row.
      const rec = body.record;
      let row = 0;
      const last = sh.getLastRow();
      if (last > 1) {
        const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
        const i = ids.indexOf(rec.id);
        if (i >= 0) row = i + 2;
      }
      const prev = row ? sh.getRange(row, 1, 1, headers.length).getValues()[0] : [];
      const n = headers.length;
      const idUrl = body.id_image ? saveImage_(body.id_image, rec.id_number + ' - هوية') : (prev[n - 3] || '');
      const bankUrl = body.bank_image ? saveImage_(body.bank_image, rec.id_number + ' - بنك') : (prev[n - 2] || '');

      const values = [rec.id].concat(body.values, [idUrl, bankUrl, new Date().toISOString()]);
      if (!row) row = sh.getLastRow() + 1;
      const range = sh.getRange(row, 1, 1, values.length);
      range.setNumberFormat('@'); // keep ID / IBAN / account numbers as text
      range.setValues([values.map(v => String(v == null ? '' : v))]);
      return out_({ ok: true, row: row, id_image_url: idUrl, bank_image_url: bankUrl });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doGet() {
  return out_({ ok: true, msg: 'ready' });
}

function saveImage_(dataUrl, name) {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  const blob = Utilities.newBlob(Utilities.base64Decode(dataUrl.split(',')[1]), 'image/jpeg', name + '.jpg');
  return folder.createFile(blob).getUrl();
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
