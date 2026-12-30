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
    if (String(sheet.getRange('A1').getValue()).trim().toUpperCase() !== 'ID' && sheet.getLastRow() > 0) sheet.insertRowBefore(1);
    sheet.getRange('A1:F1').setValues([headings]).setFontWeight('bold');
    sheet.setFrozenRows(1);

    const months = ['January','February','March','April','May','June','July',
                    'August','September','October','November','December'];
    // The apostrophe keeps names as plain text, never a formula, number or date
    const text = t => "'" + t;
    // An account is just a name; capitals and extra spaces don't matter
    const account = n => String(n).trim().replace(/\s+/g, ' ').toLowerCase();
    // Accept "March", "mar", "Sept" or 3 when someone types in the Sheet
    const monthNumber = v => {
      const t = String(v).trim().toLowerCase();
      if (/^\d+$/.test(t)) return t >= 1 && t <= 12 ? Number(t) - 1 : -1;
      return t.length < 3 ? -1 : months.findIndex(m => m.toLowerCase().indexOf(t) === 0);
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
      // Match the account too, in case a row was copied along with its ID
      const row = rows.findIndex((r, i) => i > 0 && String(r[0]) === data.id && account(r[4]) === user);
      if (row > 0) sheet.deleteRow(row + 1);
    } else if (data.action === 'dllist') {
      result.people = [];
      const seen = {};
      rows.forEach((r, i) => {
        if (i === 0) return;
        // Move dates saved by an early version of the app into this account
        if (data.device && r[4] === data.device) {
          sheet.getRange('E' + (i + 1)).setValues([[text(data.user)]]);
          r[4] = data.user;
        }
        // A copied row has the same ID as the original, so give it its own
        const copy = r[0] !== '' && seen[r[0]];
        seen[r[0]] = true;
        const name = String(r[1]).trim(), month = monthNumber(r[3]);
        const day = Number(String(r[2]).trim().replace(/(st|nd|rd|th)$/i, ''));
        if (account(r[4]) !== user || !name || month === -1) return;
        if (!Number.isInteger(day) || day < 1 || day > new Date(2000, month + 1, 0).getDate()) return;
        // A row typed straight into the Sheet gets an ID, so the app can remove it
        if (!r[0] || copy) {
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
