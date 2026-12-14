// Google Apps Script: saves each submission to the Sheet and emails you.
const SHEET_ID = '1hZhdBfSe4iSLGsmR4rCaDfBwBmSZxgMiKhkHixyguIk';
const NOTIFY_EMAIL = Session.getEffectiveUser().getEmail(); // or put a fixed address in quotes

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];

  // Add any new question as a column automatically
  let headers = sheet.getLastColumn()
    ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] : [];
  if (!headers.length) headers = ['Timestamp'];
  Object.keys(data).forEach(k => { if (headers.indexOf(k) < 0) headers.push(k); });
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');

  const row = headers.map(h => h === 'Timestamp' ? new Date() : (data[h] || ''));
  sheet.appendRow(row);

  const body = Object.keys(data).map(k => k + ': ' + data[k]).join('\n');
  MailApp.sendEmail({
    to: NOTIFY_EMAIL,
    replyTo: data['Client Email'] || '',
    subject: 'New Cloud Requirement Form – ' + (data['Company Name'] || ''),
    body: body
  });
  return ContentService.createTextOutput('ok');
}
