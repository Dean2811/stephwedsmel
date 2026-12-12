/**
 * RSVP receiver for the wedding website.
 * Setup (5 minutes):
 * 1. Create a Google Sheet (e.g. "Stephanie & Melroy RSVPs").
 * 2. Extensions > Apps Script. Delete the sample code, paste this file, Save.
 * 3. Deploy > New deployment > type "Web app".
 *      Execute as: Me    |    Who has access: Anyone
 * 4. Authorise, then copy the Web app URL.
 * 5. Paste it into CONTENT.rsvp.sheetUrl in index.html.
 */
const SHEET_NAME = 'RSVPs';
const HEADERS = ['Submitted at', 'Response', 'Name', 'Phone', 'Guest count', 'All guest names', 'Transport needed', 'Message'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.setFrozenRows(1);
    }
    const d = JSON.parse(e.postData.contents || '{}');
    sheet.appendRow([
      new Date(),
      clean(d.response, 20),
      clean(d.name, 80),
      clean(d.phone, 20),
      Math.max(0, Math.min(20, parseInt(d.guestCount, 10) || 0)),
      clean(d.guestNames, 600),
      clean(d.transport, 5),
      clean(d.message, 600),
    ]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

// Trims length and stops spreadsheet formula injection (values starting with = + - @).
function clean(v, max) {
  let s = String(v == null ? '' : v).slice(0, max).trim();
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
