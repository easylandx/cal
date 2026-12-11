/* Zenit access requests -> "Test Users" tab of the Google Sheet.
   Layout (rows 9-108, row 9 = slot #1):
   B: #   C: Gmail Address   D: Status   E: Source   F: Date Added   G: Notes
   After pasting: Deploy > Manage deployments > pencil > Version: New version > Deploy
   (keeps the same /exec URL). */
const SHEET_ID  = '1zQrXCbiS5zFGJPaCmHL-9CfcMAN9n0ufbK2aV_3gamw';
const TAB       = 'Test Users';
const FIRST_ROW = 9;     // slot #1
const SLOTS     = 100;   // rows 9-108
const FIRST_COL = 2;     // column B
const NUM_COLS  = 6;     // B..G

function doPost(e) {
  try {
    const d = JSON.parse((e.postData && e.postData.contents) || '{}');
    const email = String(d.email || '').trim().toLowerCase();
    if (d.hp || email.length > 120 || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return out('ignored');

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const ss = SpreadsheetApp.openById(SHEET_ID);
      const sh = ss.getSheetByName(TAB);
      if (!sh) return out('error');

      // Columns B-G for all 100 slots: [0]=#, [1]=Gmail, [2]=Status, [3]=Source, [4]=Date, [5]=Notes
      const rows = sh.getRange(FIRST_ROW, FIRST_COL, SLOTS, NUM_COLS).getValues();

      // Duplicate check across existing rows (column C)
      if (rows.some(r => String(r[1]).trim().toLowerCase() === email)) return out('duplicate');

      // Next empty slot = first row with empty Gmail Address (column C)
      const idx = rows.findIndex(r => String(r[1]).trim() === '');
      const me = Session.getEffectiveUser().getEmail();

      if (idx === -1) {
        try {
          MailApp.sendEmail(me, 'Zenit access request - all slots full',
            email + ' asked for access, but all ' + SLOTS + ' slots are used.');
        } catch (mailErr) {}
        return out('full');
      }

      const row = FIRST_ROW + idx;
      const today = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
      sh.getRange(row, 2).setValue(idx + 1);          // B: #
      sh.getRange(row, 3).setValue(email);            // C: Gmail Address
      sh.getRange(row, 4).setValue('Pending');        // D: Status
      sh.getRange(row, 5).setValue('Form');           // E: Source
      const dateCell = sh.getRange(row, 6);           // F: Date Added
      dateCell.setNumberFormat('yyyy-mm-dd');
      dateCell.setValue(today);
      sh.getRange(row, 7).setValue(String(d.note || '').slice(0, 200)); // G: Notes
      SpreadsheetApp.flush();

      // Slot counts after this request (C = Gmail, D = Status)
      const after = sh.getRange(FIRST_ROW, 3, SLOTS, 2).getValues();
      const used  = after.filter(r => String(r[0]).trim() !== '').length;
      const added = after.filter(r => String(r[1]).trim().toLowerCase().indexOf('added') === 0).length;

      try {
        MailApp.sendEmail(me, 'Zenit access request (' + used + '/' + SLOTS + ' slots used)',
          email + ' asked for access (slot #' + (idx + 1) + ').\n\n' +
          'Slots used: ' + used + ' / ' + SLOTS + '\n' +
          'Marked Added: ' + added + ' / ' + SLOTS + '\n\n' +
          'Add them in Google Auth Platform > Audience > Test users, then set Status to "Added in Cloud Console".');
      } catch (mailErr) {}
    } finally { lock.releaseLock(); }
    return out('ok');
  } catch (err) { return out('error'); }
}

const out = t => ContentService.createTextOutput(t);
