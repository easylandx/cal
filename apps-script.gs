/* Zenit access requests -> Google Sheet.
   Setup: create a new Google Sheet, then Extensions > Apps Script, paste this file.
   Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
   Copy the /exec URL into ACCESS_URL in index.html. */
const TAB = 'Requests';
const SHEET_ID = '1zQrXCbiS5zFGJPaCmHL-9CfcMAN9n0ufbK2aV_3gamw';

function doPost(e) {
  try {
    const d = JSON.parse((e.postData && e.postData.contents) || '{}');
    const email = String(d.email || '').trim().toLowerCase();
    if (d.hp || email.length > 120 || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return out('ignored');
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const ss = SpreadsheetApp.openById(SHEET_ID);
      const sh = ss.getSheetByName(TAB) || ss.insertSheet(TAB);
      if (!sh.getLastRow()) sh.appendRow(['Timestamp', 'Gmail Address', 'Status', 'Notes']);
      const n = sh.getLastRow() - 1;
      const known = n > 0 ? sh.getRange(2, 2, n, 1).getValues().flat().map(v => String(v).toLowerCase()) : [];
      if (!known.includes(email)) {
        sh.appendRow([new Date(), email, 'Pending', String(d.note || '').slice(0, 200)]);
        try {
          MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Zenit access request',
            email + ' asked for access.\nAdd them in Google Auth Platform > Audience > Test users, then set Status to Added.');
        } catch (mailErr) {}
      }
    } finally { lock.releaseLock(); }
    return out('ok');
  } catch (err) { return out('error'); }
}

const out = t => ContentService.createTextOutput(t);
