/**
 * Saumya & Indika - Wedding RSVP
 *
 * 1. Open the Google Sheet > Extensions > Apps Script, delete what is there, paste this file, Save.
 * 2. Choose "setup" at the top, press Run, and allow the permissions.
 * 3. Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone) > Deploy.
 * 4. Copy the Web app URL (ends with /exec) into googleScriptUrl in src/App.tsx.
 */

const SPREADSHEET_ID = '1ZA96zF3bfHus0sLYJWziT_BFd6zkPeJWWc2y9MMJyJo';
const SHEET_NAME = 'RSVP';
const TIME_ZONE = 'Asia/Colombo';

const HEADERS = ['Timestamp', 'Name', 'Attending', 'Invited As'];

function doPost(e) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const p = (e && e.parameter) || {};
    const name = clean_(p.name);
    if (!name) return json_({ ok: false, error: 'Name is required' });

    getSheet_().appendRow([
      Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd HH:mm:ss'),
      name,
      Number(p.guests || 0) > 0 ? 'ඔව් (Yes)' : 'නැත (No)',
      clean_(p.invitedAs),
    ]);

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Opening the web app URL in a browser shows this, handy to confirm the deployment works.
function doGet() {
  getSheet_();
  return json_({ ok: true, message: 'Saumya & Indika RSVP is running' });
}

// Run once from the editor to allow permissions and create the sheet with its headers.
function setup() {
  getSheet_();
}

function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#b08a3e')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 220);
    sheet.setColumnWidth(3, 120);
    sheet.setColumnWidth(4, 320);
  }
  return sheet;
}

// Stop names like "=SUM(...)" from being treated as formulas.
function clean_(value) {
  const text = String(value || '').trim();
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
