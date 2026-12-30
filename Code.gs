// Google Sheet > Extensions > Apps Script. Replace everything there with this.
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const book = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = book.getSheetByName('Birthdays');
    if (!sheet) {
      sheet = book.insertSheet('Birthdays');
    }
    // Add the headings if they're missing, without overwriting anything
    if (sheet.getRange('A1').getValue() !== 'ID') {
      if (sheet.getLastRow() > 0) sheet.insertRowBefore(1);
      sheet.getRange('A1:D1').setValues([['ID', 'Name', 'Day', 'Month']]).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    const ids = sheet.getDataRange().getValues().map(r => String(r[0]));

    if (data.action === 'add') {
      const p = data.person;
      const months = ['January','February','March','April','May','June','July',
                      'August','September','October','November','December'];
      // The apostrophe stops a name being run as a formula
      const name = /^[=+\-@]/.test(p.name) ? "'" + p.name : p.name;
      if (ids.indexOf(p.id) === -1) sheet.appendRow([p.id, name, p.day, months[p.month]]);
    } else if (data.action === 'remove') {
      const row = ids.indexOf(data.id);
      if (row > 0) sheet.deleteRow(row + 1);
    } else if (data.action !== 'ping') {
      throw new Error('Unknown action');
    }

    SpreadsheetApp.flush();
    return reply({ ok: true });
  } catch (err) {
    return reply({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function reply(body) {
  return ContentService.createTextOutput(JSON.stringify(body))
    .setMimeType(ContentService.MimeType.JSON);
}
