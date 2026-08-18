/**
 * Google Apps Script backend for the RSVP form.
 * Deploy this from a Google Sheet (Extensions > Apps Script), paste this code,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Copy the resulting /exec URL into the invitation form's `action` attribute.
 */

const SHEET_NAME = 'RSVPs';

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['Timestamp', 'Name', 'Guests']);
  }
  return sheet;
}

function doPost(e) {
  const sheet = getSheet_();
  const name = (e.parameter.name || '').toString().trim();
  const guests = Math.min(70, Math.max(1, Number(e.parameter.guests) || 1));

  if (!name) {
    return ContentService
      .createTextOutput(JSON.stringify({ result: 'error', message: 'Name is required.' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  sheet.appendRow([new Date(), name, guests]);
  notifyNewRsvp_(name, guests);

  return ContentService
    .createTextOutput(JSON.stringify({ result: 'success' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function notifyNewRsvp_(name, guests) {
  const recipient = Session.getEffectiveUser().getEmail();
  Logger.log('Sending RSVP notification to: "%s"', recipient);
  const subject = `New RSVP: ${name}`;
  const body = `${name} confirmed attendance for ${guests} guest${guests > 1 ? 's' : ''}.`;
  MailApp.sendEmail(recipient, subject, body);
}

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({ result: 'ok', message: 'RSVP endpoint is live.' }))
    .setMimeType(ContentService.MimeType.JSON);
}
