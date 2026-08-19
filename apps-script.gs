const SHEET_NAME = 'RSVP';

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const sheet = getSheet_();
  sheet.appendRow([
    new Date(),
    data.name || '',
    data.attendance === 'yes' ? 'yes' : 'no',
    Number(data.count || 0)
  ]);
  return ContentService
    .createTextOutput(JSON.stringify({ok:true}))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = e.parameter.action || '';
  if (action !== 'list') {
    return ContentService.createTextOutput('Wedding RSVP is running');
  }

  const sheet = getSheet_();
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) {
    return ContentService
      .createTextOutput(JSON.stringify([]))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const rows = values.slice(1).map(r => ({
    timestamp: Utilities.formatDate(new Date(r[0]), Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm'),
    name: String(r[1] || ''),
    attendance: String(r[2] || ''),
    count: Number(r[3] || 0)
  }));

  return ContentService
    .createTextOutput(JSON.stringify(rows))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['Время ответа', 'Имя', 'Ответ', 'Количество человек']);
  }
  return sheet;
}
