// Google Sheet that collects the RSVP replies and the wishes from the invitation site.
// 1. sheets.new → Extensions → Apps Script → paste this file → Save.
// 2. Deploy → New deployment → type "Web app" → Execute as: Me → Who has access: Anyone → Deploy.
// 3. Copy the web-app URL (…/exec) into WEDDING.sheetUrl in index.html.
function doPost(e) {
  const data = JSON.parse(e.postData.contents || '{}');
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const tab = name => book.getSheetByName(name) || book.insertSheet(name);
  if (data.type === 'rsvp') {
    const s = tab('RSVP');
    if (s.getLastRow() === 0) s.appendRow(['Time', 'Name', 'Attending', 'Guests']);
    s.appendRow([new Date(), data.name, data.attending === 'yes' ? 'Yes' : 'No', data.guests]);
  } else if (data.type === 'wish') {
    const s = tab('Wishes');
    if (s.getLastRow() === 0) s.appendRow(['Time', 'Name', 'Wishes']);
    s.appendRow([new Date(), data.name, data.text]);
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}
