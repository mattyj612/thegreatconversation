/**
 * Saves addresses from the subscribe bar on thegreatconversation.ca into this Google Sheet.
 * Paste into Extensions > Apps Script, then Deploy > New deployment > Web app
 * (Execute as: Me. Who has access: Anyone).
 *
 * The next line limits the script to this one spreadsheet.
 * @OnlyCurrentDoc
 */

var SHEET_NAME = 'Subscribers';
var WORDING = 'To receive occasional updates on our goings-on.'; // what people saw when they subscribed
var MAX_ROWS = 20000; // stops a bot from filling the sheet without end

function doPost(e) {
  var p = (e && e.parameter) || {};

  // Hidden field that people never see. Bots tend to fill it in: act normal, save nothing.
  if (p.leave_blank) return reply({ ok: true });

  var email = String(p.email || '').trim().toLowerCase();
  if (email.length > 254 || !/^[a-z0-9_][a-z0-9.!#$%&'*+\/=?^_`{|}~-]*@[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(email)) {
    return reply({ ok: false, error: 'invalid' });
  }

  // One visitor at a time, so the duplicate check can be trusted.
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return reply({ ok: false, error: 'busy' });
  try {
    var sheet = getSheet();
    var last = sheet.getLastRow();
    if (last >= MAX_ROWS) return reply({ ok: false, error: 'full' });

    if (last > 1) {
      var existing = sheet.getRange(2, 2, last - 1, 1).getValues();
      for (var i = 0; i < existing.length; i++) {
        // Already there: the same answer as a new address, so nobody can probe the list.
        if (String(existing[i][0]).trim().toLowerCase() === email) return reply({ ok: true });
      }
    }

    // A sheet starts with 1,000 rows: add more as it fills.
    if (last >= sheet.getMaxRows()) sheet.insertRowsAfter(last, 500);

    // Plain text, so an address can never be read as a spreadsheet formula.
    var when = Utilities.formatDate(new Date(), 'America/Toronto', 'yyyy-MM-dd HH:mm:ss');
    sheet.getRange(last + 1, 1, 1, 3).setNumberFormat('@').setValues([[when, email, WORDING]]);
    SpreadsheetApp.flush();
    return reply({ ok: true });
  } catch (err) {
    console.error(err);
    return reply({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}

// Opening the web app address in a browser shows this. It never shows the list.
function doGet() {
  return reply({ ok: true, message: 'Subscribe endpoint is running.' });
}

function getSheet() {
  var book = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = book.insertSheet(SHEET_NAME);
    sheet.getRange(1, 1, 1, 3).setValues([['Date (Toronto)', 'Email', 'Wording they agreed to']]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function reply(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
