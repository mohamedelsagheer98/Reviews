// Leave empty to email your own Google account, or add addresses separated by commas.
const NOTIFY = '';

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (!d.name || !d.phone || !d.branch || !d.message) return ContentService.createTextOutput('missing');
  // The leading quote stops customer text from running as a formula.
  const safe = v => "'" + String(v).slice(0, 2000);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  const sheet = SpreadsheetApp.getActive().getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Date', 'Type', 'Branch', 'Stars', 'Name', 'Phone', 'Message']);
    sheet.setFrozenRows(1);
  }
  sheet.appendRow([new Date(), safe(d.type), safe(d.branch), Number(d.rating) || '', safe(d.name), safe(d.phone), safe(d.message)]);
  lock.releaseLock();
  // Email each submission. The row is already saved, so a mail error must not fail the send.
  try {
    MailApp.sendEmail(
      NOTIFY || Session.getEffectiveUser().getEmail(),
      (d.type === 'complaint' ? 'COMPLAINT' : 'Review ' + d.rating + '/5') + ' - ' + d.branch,
      'Branch: ' + d.branch + '\nName: ' + d.name + '\nPhone: ' + d.phone + '\n\n' + String(d.message).slice(0, 2000)
    );
  } catch (err) {
    console.error(err);
  }
  return ContentService.createTextOutput('ok');
}
