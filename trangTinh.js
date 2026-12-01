const sheetName = 'Trang tính1';
const scriptProp = PropertiesService.getScriptProperties();
// Chú ý: file này dùng chung cho tất cả mọi tài khoản. Chỉ cần đổi sheetName Trang tính sang trang tính hoặc bất kỳ. File này là dán vào apps script 
function initialSetup () {
  // Đã điền sẵn ID file Google Sheets của bạn vào dòng dưới đây:
// Phần ID này có thể thay đổi theo từng tài khoản 
  const activeSpreadsheet = SpreadsheetApp.openById('1HvAKr7ifcgx8G8dbbmFoJ3mZrj4u-mb7qRJF2Uegk_k');
  scriptProp.setProperty('key', activeSpreadsheet.getId());
}

function doPost (e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    const doc = SpreadsheetApp.openById(scriptProp.getProperty('key'));
    const sheet = doc.getSheetByName(sheetName);

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues();
    const nextRow = sheet.getLastRow() + 1;

    const newRow = headers.map(function(header) {
      return header === 'Timestamp' ? new Date() : e.parameter[header];
    });

    sheet.getRange(nextRow, 1, 1, newRow.length).setValues([newRow]);

    return ContentService
      .createTextOutput(JSON.stringify({ 'result': 'success', 'row': nextRow }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  catch (e) {
    return ContentService
      .createTextOutput(JSON.stringify({ 'result': 'error', 'error': e }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  finally {
    lock.releaseLock();
  }
}
