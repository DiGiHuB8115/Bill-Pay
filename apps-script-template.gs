// Google Apps Script Backend for DiGi HuB PRO - DiGi Bill Pay
// Deploy as Web App ("Execute as: Me", "Who has access: Anyone")
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Bills') || ss.insertSheet('Bills');
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['Timestamp', 'ServiceType', 'ConsumerNo', 'CustomerName', 'BillAmount', 'DueDate', 'Phone', 'Status']);
    }
    sheet.appendRow([
      new Date().toISOString(),
      data.serviceType || 'KSEB Electricity',
      data.consumerNo || '',
      data.customerName || '',
      data.amount || '',
      data.dueDate || '',
      data.phone || '',
      data.status || 'CONFIRMED'
    ]);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, message: 'Synced to Sheet' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
