// Google Apps Script backend for Bishworang Talent Station.
// Deploy as a Web App: Execute as "Me", access "Anyone".
// Keep this project private. Change ADMIN_PASSWORD before deployment if desired.
const ADMIN_PASSWORD = 'ADMIN69';
const SHEET_NAME = 'Submissions';

function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('BTS_SPREADSHEET_ID');
  let ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('Bishworang Talent Station - Contact Submissions');
    props.setProperty('BTS_SPREADSHEET_ID', ss.getId());
  }
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['ID', 'Full name', 'Phone / Gmail', 'Source', 'Submitted at']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(data.action || '');
    const sheet = getSheet_();

    if (action === 'add') {
      const name = String(data.fullName || '').trim();
      const contact = String(data.contact || '').trim();
      if (!name || !contact) return json_({ error: 'Name and contact are required.' });
      const id = Utilities.getUuid();
      const submittedAt = String(data.submittedAt || new Date().toISOString());
      lock.waitLock(10000);
      sheet.appendRow([id, name, contact, String(data.source || 'contact-page'), submittedAt]);
      lock.releaseLock();
      return json_({ success: true, id: id });
    }

    if (String(data.password || '') !== ADMIN_PASSWORD) {
      return json_({ error: 'Incorrect admin password.' });
    }

    if (action === 'list') {
      const values = sheet.getDataRange().getValues();
      const rows = values.slice(1).filter(r => r[0]).map(r => ({
        id: String(r[0]),
        fullName: String(r[1] || ''),
        contact: String(r[2] || ''),
        source: String(r[3] || ''),
        submittedAt: r[4] instanceof Date ? r[4].toISOString() : String(r[4] || '')
      }));
      return json_({ rows: rows });
    }

    if (action === 'delete') {
      const id = String(data.id || '');
      const values = sheet.getDataRange().getValues();
      for (let i = values.length - 1; i >= 1; i--) {
        if (String(values[i][0]) === id) {
          sheet.deleteRow(i + 1);
          return json_({ success: true });
        }
      }
      return json_({ error: 'Submission not found.' });
    }

    return json_({ error: 'Unknown action.' });
  } catch (err) {
    try { if (lock.hasLock()) lock.releaseLock(); } catch (_) {}
    return json_({ error: String(err && err.message ? err.message : err) });
  }
}
