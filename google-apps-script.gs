/**
 * K K Enterprise — Credit Card & QR Ledger
 * Free Google Sheets Backend (Monthly Tabs: YYYY-MM + Person Names + Balances)
 *
 * Tabs maintained automatically:
 * - qr_accounts     : All people with opening_balance, total_credit, total_debit, closing_balance
 * - YYYY-MM         : One tab per month (e.g. "2026-12") with person_name included
 * - monthly_summary : Person-wise Opening, Credit, Debit, Net, Closing for each month
 *
 * HOW TO UPDATE:
 * 1. Open your Google Sheet -> Extensions -> Apps Script.
 * 2. Paste this entire file and Save (Ctrl+S).
 * 3. Click Deploy -> Manage deployments -> Edit (pencil) -> New version -> Deploy.
 */

var ACC_HEADERS = [
  'id', 'person_name', 'qr_label', 'phone', 'qr_image',
  'opening_balance', 'total_credit', 'total_debit', 'closing_balance', 'is_active'
];
var TX_HEADERS = [
  'id', 'qr_account_id', 'person_name', 'type', 'amount',
  'transaction_date', 'card_tag', 'remarks'
];
var SUMMARY_HEADERS = [
  'month', 'qr_account_id', 'person_name', 'qr_label',
  'opening_balance', 'monthly_credit', 'monthly_debit', 'monthly_net', 'closing_balance'
];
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
      var key = headers[j];
      var val = row[j];
      if (val instanceof Date && key === 'transaction_date') {
        val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else if (val instanceof Date) {
        // Guard against misformatted numeric cells (Excel epoch 1899-12-30)
        val = Math.round((val.getTime() - new Date(Date.UTC(1899, 11, 30)).getTime()) / 86400000);
      }
      obj[key] = val;
    }
    rows.push(obj);
  }
  return rows;
}

var NUMBER_COLS = {
  amount: '0.00',
  opening_balance: '0.00',
  total_credit: '0.00',
  total_debit: '0.00',
  closing_balance: '0.00',
  monthly_credit: '0.00',
  monthly_debit: '0.00',
  monthly_net: '0.00',
  id: '0',
  qr_account_id: '0',
  is_active: '0'
};

function writeObjectsToSheet(sheet, headers, items) {
  // Clear BOTH values and old column formats (prevents Date formatting from corrupting numbers)
  sheet.clear();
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
  var range = sheet.getRange(1, 1, rows.length, headers.length);
  range.setValues(rows);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');

  // Enforce clean column formats on data rows
  if (rows.length > 1) {
    for (var c = 0; c < headers.length; c++) {
      var colKey = headers[c];
      var colRange = sheet.getRange(2, c + 1, rows.length - 1, 1);
      if (NUMBER_COLS[colKey]) {
        colRange.setNumberFormat(NUMBER_COLS[colKey]);
      } else if (colKey === 'transaction_date' || colKey === 'month' || colKey === 'phone') {
        colRange.setNumberFormat('@');
      }
    }
  }
}

function round2(n) {
  return Math.round((Number(n) || 0) * 100) / 100;
}

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var accSheet = getOrCreateSheet(ss, 'qr_accounts', ACC_HEADERS);
    var allTransactions = [];
    var seenIds = {};
    var sheets = ss.getSheets();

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
      var accounts = Array.isArray(body.accounts) ? body.accounts : [];
      var transactions = Array.isArray(body.transactions) ? body.transactions : [];

      // Build account lookup + all-time totals
      var accMap = {};
      var accTotals = {};
      for (var a = 0; a < accounts.length; a++) {
        var acc = accounts[a];
        accMap[String(acc.id)] = acc;
        accTotals[String(acc.id)] = { credit: 0, debit: 0 };
      }

      // Group transactions by YYYY-MM and attach person_name
      var byMonth = {};
      for (var i = 0; i < transactions.length; i++) {
        var tx = transactions[i];
        var accIdStr = String(tx.qr_account_id);
        var owner = accMap[accIdStr];
        var amt = round2(tx.amount);
        if (accTotals[accIdStr]) {
          if (String(tx.type).toLowerCase() === 'debit') accTotals[accIdStr].debit += amt;
          else accTotals[accIdStr].credit += amt;
        }

        var ym = String(tx.transaction_date || '').slice(0, 7);
        if (!MONTH_REGEX.test(ym)) ym = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
        if (!byMonth[ym]) byMonth[ym] = [];

        byMonth[ym].push({
          id: tx.id,
          qr_account_id: tx.qr_account_id,
          person_name: owner ? owner.person_name : '',
          type: tx.type,
          amount: amt,
          transaction_date: tx.transaction_date,
          card_tag: tx.card_tag || '',
          remarks: tx.remarks || ''
        });
      }

      // Enrich qr_accounts with opening_balance, total_credit, total_debit, closing_balance
      var enrichedAccounts = [];
      for (var k = 0; k < accounts.length; k++) {
        var item = accounts[k];
        var t = accTotals[String(item.id)] || { credit: 0, debit: 0 };
        var openBal = round2(item.opening_balance);
        var totC = round2(t.credit);
        var totD = round2(t.debit);
        var closeBal = round2(openBal + totC - totD);

        enrichedAccounts.push({
          id: item.id,
          person_name: item.person_name || '',
          qr_label: item.qr_label || '',
          phone: item.phone || '',
          qr_image: item.qr_image || '',
          opening_balance: openBal,
          total_credit: totC,
          total_debit: totD,
          closing_balance: closeBal,
          is_active: item.is_active
        });
      }
      writeObjectsToSheet(accSheet, ACC_HEADERS, enrichedAccounts);

      // Clear emptied monthly tabs
      var existingSheets = ss.getSheets();
      for (var s = 0; s < existingSheets.length; s++) {
        var sName = existingSheets[s].getName();
        if (MONTH_REGEX.test(sName) && !byMonth[sName]) {
          writeObjectsToSheet(existingSheets[s], TX_HEADERS, []);
        }
      }

      // Write each month's transactions to its own tab
      var months = Object.keys(byMonth).sort();
      for (var m = 0; m < months.length; m++) {
        var monthName = months[m];
        var mSheet = getOrCreateSheet(ss, monthName, TX_HEADERS);
        writeObjectsToSheet(mSheet, TX_HEADERS, byMonth[monthName]);
      }

      // Build monthly_summary tab (Opening, Credit, Debit, Net, Closing per person per month)
      var summaryRows = [];
      var targetMonths = months.length > 0 ? months : [Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM')];
      for (var tm = 0; tm < targetMonths.length; tm++) {
        var ymStr = targetMonths[tm];
        var monthStart = ymStr + '-01';
        var monthEnd = ymStr + '-31';

        for (var ai = 0; ai < accounts.length; ai++) {
          var ac = accounts[ai];
          var prevC = 0, prevD = 0, mC = 0, mD = 0;
          for (var ti = 0; ti < transactions.length; ti++) {
            var tr = transactions[ti];
            if (String(tr.qr_account_id) !== String(ac.id)) continue;
            var dStr = String(tr.transaction_date || '').slice(0, 10);
            var aVal = round2(tr.amount);
            if (dStr < monthStart) {
              if (String(tr.type).toLowerCase() === 'debit') prevD += aVal;
              else prevC += aVal;
            } else if (dStr >= monthStart && dStr <= monthEnd) {
              if (String(tr.type).toLowerCase() === 'debit') mD += aVal;
              else mC += aVal;
            }
          }
          var mOpen = round2(round2(ac.opening_balance) + prevC - prevD);
          var mNet = round2(mC - mD);
          var mClose = round2(mOpen + mNet);

          summaryRows.push({
            month: ymStr,
            qr_account_id: ac.id,
            person_name: ac.person_name || '',
            qr_label: ac.qr_label || '',
            opening_balance: mOpen,
            monthly_credit: round2(mC),
            monthly_debit: round2(mD),
            monthly_net: mNet,
            closing_balance: mClose
          });
        }
      }
      var summarySheet = getOrCreateSheet(ss, 'monthly_summary', SUMMARY_HEADERS);
      writeObjectsToSheet(summarySheet, SUMMARY_HEADERS, summaryRows);

      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, message: 'Synced to monthly sheets with balances' }))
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
