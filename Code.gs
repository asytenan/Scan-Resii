/**
 * RESISCAN — GOOGLE SHEETS CONNECTOR
 * Tempel di script.google.com, deploy sebagai Web app, lalu salin URL /exec.
 */
const SHEET_NAME = 'Data Resi';
const HEADERS = ['ID','No. Resi','Nama Pembeli','Nama Barang','Harga','Quantity','Hari','Tanggal','Marketplace','Waktu Scan'];

function doGet() {
  return jsonResponse({ ok: true, service: 'ResiScan Sheets Connector' });
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    if (!data.spreadsheetId) throw new Error('Spreadsheet ID tidak ditemukan');
    const spreadsheet = SpreadsheetApp.openById(data.spreadsheetId);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME) || spreadsheet.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#16382a').setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }
    const ids = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat() : [];
    if (!ids.includes(data.id)) {
      sheet.appendRow([data.id||'',data.receiptNo||'',data.buyerName||'',data.itemName||'',Number(data.price)||0,Number(data.quantity)||1,data.day||'',data.date||'',data.marketplace||'',data.scannedAt||'']);
      const row = sheet.getLastRow();
      sheet.getRange(row, 5).setNumberFormat('"Rp" #,##0');
      sheet.getRange(row, 1, 1, HEADERS.length).setBackground(row % 2 === 0 ? '#f2faf6' : '#ffffff');
      sheet.autoResizeColumns(1, HEADERS.length);
    }
    return jsonResponse({ ok: true });
  } catch (error) {
    return jsonResponse({ ok: false, error: String(error.message || error) });
  }
}

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}
