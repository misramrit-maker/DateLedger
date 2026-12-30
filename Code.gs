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
    // Add the headings if they're missing, without overwriting any dates
    const headings = ['ID', 'Name', 'Day', 'Month', 'Added by', 'Type'];
    if (sheet.getRange('A1').getValue() !== 'ID' && sheet.getLastRow() > 0) sheet.insertRowBefore(1);
    sheet.getRange('A1:F1').setValues([headings]).setFontWeight('bold');
    sheet.setFrozenRows(1);

    const months = ['January','February','March','April','May','June','July',
                    'August','September','October','November','December'];
    // The apostrophe keeps names as plain text, never a formula, number or date
    const text = t => "'" + t;
    // An account is just a name; capitals and extra spaces don't matter
    const account = n => String(n).trim().replace(/\s+/g, ' ').toLowerCase();
    // Accept "March", "march" or "Mar" when someone types in the Sheet
    const monthNumber = v => {
      const t = String(v).trim().toLowerCase();
      return months.findIndex(m => m.toLowerCase() === t || m.slice(0, 3).toLowerCase() === t);
    };

    const user = account(data.user || '');
    if (!user) throw new Error('No account name');
    const rows = sheet.getDataRange().getValues();
    const ids = rows.map(r => String(r[0]));
    const result = { ok: true };

    if (data.action === 'dladd') {
      const p = data.person;
      if (ids.indexOf(p.id) === -1) {
        const type = p.type === 'anniversary' ? 'Anniversary' : 'Birthday';
        sheet.appendRow([p.id, text(p.name), p.day, months[p.month], text(data.user), type]);
      }
    } else if (data.action === 'dlremove') {
      const row = ids.indexOf(data.id);
      if (row > 0 && account(rows[row][4]) === user) sheet.deleteRow(row + 1);
    } else if (data.action === 'dllist') {
      result.people = [];
      rows.forEach((r, i) => {
        if (i === 0) return;
        // Move dates saved by an early version of the app into this account
        if (data.device && r[4] === data.device) {
          sheet.getRange('E' + (i + 1)).setValues([[text(data.user)]]);
          r[4] = data.user;
        }
        const name = String(r[1]).trim(), day = Number(r[2]), month = monthNumber(r[3]);
        if (account(r[4]) !== user || !name || month === -1) return;
        if (!Number.isInteger(day) || day < 1 || day > new Date(2000, month + 1, 0).getDate()) return;
        // A row typed straight into the Sheet gets an ID, so the app can remove it
        if (!r[0]) {
          r[0] = Utilities.getUuid();
          sheet.getRange('A' + (i + 1)).setValues([[r[0]]]);
        }
        const type = /^\s*a/i.test(String(r[5])) ? 'anniversary' : 'birthday';
        result.people.push({ id: String(r[0]), name, day, month, type });
      });
    } else {
      throw new Error('Unknown action');
    }

    SpreadsheetApp.flush();
    return reply(result);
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
