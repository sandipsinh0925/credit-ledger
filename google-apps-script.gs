/**
 * K K Enterprise — Credit Card & QR Ledger
 * Free Google Sheets Backend (Monthly Tabs: YYYY-MM)
 *
 * Every month's transactions are automatically saved in its own tab
 * (e.g., "2026-12", "2026-11", "2026-10") along with "qr_accounts".
 *
 * HOW TO SETUP / UPDATE:
 * 1. Open your Google Sheet -> Extensions -> Apps Script.
 * 2. Paste this entire file and Save.
 * 3. Click Deploy -> Manage deployments -> Edit (pencil) -> New version -> Deploy.
 *    (Or Deploy -> New deployment -> Web app -> Execute as: Me, Who has access: Anyone).
 */

var ACC_HEADERS = ['id', 'person_name', 'qr_label', 'phone', 'qr_image', 'opening_balance', 'is_active'];
var TX_HEADERS  = ['id', 'qr_account_id', 'type', 'amount', 'transaction_date', 'card_tag', 'remarks'];
var MONTH_REGEX = /^\d{4}-\d{2}$/;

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

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var accSheet = getOrCreateSheet(ss, 'qr_accounts', ACC_HEADERS);
    var allTransactions = [];
    var seenIds = {};
    var sheets = ss.getSheets();

    // Read all monthly tabs (YYYY-MM) + legacy "transactions" tab if present
    for (var i = 0; i < sheets.length; i++) {
      var name = sheets[i].getName();
      if (MONTH_REGEX.test(name) || name === 'transactions') {
        var rows = sheetToObjects(sheets[i]);
        for (var r = 0; r < rows.length; r++) {
          var id = String(rows[r].id);
          if (!seenIds[id]) {
            seenIds[id] = true;
            allTransactions.push(rows[r]);
          }
        }
      }
    }

    var payload = {
      ok: true,
      accounts: sheetToObjects(accSheet),
      transactions: allTransactions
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

    if (body.action === 'sync_all') {
      if (Array.isArray(body.accounts)) {
        writeObjectsToSheet(accSheet, ACC_HEADERS, body.accounts);
      }

      if (Array.isArray(body.transactions)) {
        // Group transactions by YYYY-MM into separate monthly tabs
        var byMonth = {};
        for (var i = 0; i < body.transactions.length; i++) {
          var tx = body.transactions[i];
          var ym = String(tx.transaction_date || '').slice(0, 7);
          if (!MONTH_REGEX.test(ym)) ym = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
          if (!byMonth[ym]) byMonth[ym] = [];
          byMonth[ym].push(tx);
        }

        // Write each month's transactions to its own tab
        var existingSheets = ss.getSheets();
        for (var s = 0; s < existingSheets.length; s++) {
          var sName = existingSheets[s].getName();
          if (MONTH_REGEX.test(sName) && !byMonth[sName]) {
            // Clear emptied month tab (keep header)
            writeObjectsToSheet(existingSheets[s], TX_HEADERS, []);
          }
        }

        var months = Object.keys(byMonth).sort();
        for (var m = 0; m < months.length; m++) {
          var monthName = months[m];
          var mSheet = getOrCreateSheet(ss, monthName, TX_HEADERS);
          writeObjectsToSheet(mSheet, TX_HEADERS, byMonth[monthName]);
        }
      }

      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, message: 'Synced to monthly sheets successfully' }))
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
