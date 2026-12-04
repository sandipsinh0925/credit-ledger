/**
 * K K Enterprise — Credit Card & QR Ledger
 * Free Google Sheets Backend (Google Apps Script)
 *
 * HOW TO SETUP (2 minutes, 100% free):
 * 1. Open https://sheets.new to create a new Google Sheet.
 * 2. Name it "K K Enterprise Ledger".
 * 3. Click Extensions -> Apps Script.
 * 4. Delete any existing code and paste this entire file.
 * 5. Click Deploy -> New deployment -> Select type: Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 6. Click Deploy, authorize permissions, and copy the Web App URL.
 * 7. Open your static website -> click "Excel / Sync" -> "Cloud Sync (Google Sheets)" -> paste the URL and Save!
 */

function getOrCreateSheet(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sheet;
}

function sheetToObjects(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  var headers = data[0];
  var rows = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (row[0] === '' || row[0] === null) continue;
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      var val = row[j];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
      obj[headers[j]] = val;
    }
    rows.push(obj);
  }
  return rows;
}

function writeObjectsToSheet(sheet, headers, items) {
  sheet.clearContents();
  var rows = [headers];
  for (var i = 0; i < items.length; i++) {
    var item = items[i];
    var row = [];
    for (var j = 0; j < headers.length; j++) {
      var key = headers[j];
      var val = item[key];
      row.push(val === undefined || val === null ? '' : val);
    }
    rows.push(row);
  }
  sheet.getRange(1, 1, rows.length, headers.length).setValues(rows);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
}

var ACC_HEADERS = ['id', 'person_name', 'qr_label', 'phone', 'qr_image', 'opening_balance', 'is_active'];
var TX_HEADERS  = ['id', 'qr_account_id', 'type', 'amount', 'transaction_date', 'card_tag', 'remarks'];

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var accSheet = getOrCreateSheet(ss, 'qr_accounts', ACC_HEADERS);
    var txSheet  = getOrCreateSheet(ss, 'transactions', TX_HEADERS);

    var payload = {
      ok: true,
      accounts: sheetToObjects(accSheet),
      transactions: sheetToObjects(txSheet)
    };
    return ContentService
      .createTextOutput(JSON.stringify(payload))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var accSheet = getOrCreateSheet(ss, 'qr_accounts', ACC_HEADERS);
    var txSheet  = getOrCreateSheet(ss, 'transactions', TX_HEADERS);

    if (body.action === 'sync_all') {
      if (Array.isArray(body.accounts)) {
        writeObjectsToSheet(accSheet, ACC_HEADERS, body.accounts);
      }
      if (Array.isArray(body.transactions)) {
        writeObjectsToSheet(txSheet, TX_HEADERS, body.transactions);
      }
      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, message: 'Synced successfully' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: 'Unknown action' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
