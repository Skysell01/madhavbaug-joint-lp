/**
 * Madhavbaug Joint Pain Relief Shot -> Google Sheets Lead Capture Script
 *
 * Setup Steps:
 * 1. Open Google Sheets -> create a new sheet (e.g. "Madhavbaug Joint Shot Leads").
 * 2. Go to Extensions -> Apps Script.
 * 3. Delete existing code and paste this entire script, then Save.
 * 4. Click Deploy -> New deployment -> Select type: Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Click Deploy, authorize permissions, copy the Web app URL (.../exec),
 *    and paste it into FORM_ENDPOINT in index.html.
 *
 * Features:
 * - Auto-creates "Leads" sheet with bold frozen headers.
 * - Strictly prevents duplicate leads with the same 10-digit mobile number.
 * - Uses LockService to avoid race conditions on simultaneous submissions.
 */

var SHEET_NAME = 'Leads';
// Set to 0 to permanently block duplicate phone numbers across the entire sheet.
// Change to 24 if you only want to block duplicates within 24 hours.
var DUPLICATE_WINDOW_HOURS = 0;

function normalizePhone_(phone) {
  var digits = String(phone || '').replace(/\D/g, '');
  if (digits.length > 10) {
    digits = digits.slice(-10);
  }
  return digits;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'Timestamp',
      'Name',
      'Phone',
      'City',
      'Pack Selected',
      'Joint Pain Area',
      'UTM Source',
      'UTM Campaign',
      'Page URL'
    ]);
    sheet.getRange(1, 1, 1, 9).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doGet() {
  return jsonResponse_({ status: 'ok', message: 'Madhavbaug Joint Shot Lead Endpoint Active' });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    var raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    var data = JSON.parse(raw);

    var name = String(data.name || '').trim();
    var phone = normalizePhone_(data.phone);
    var city = String(data.city || '').trim();
    var pack = String(data.pack || '').trim();
    var painArea = String(data.painArea || '').trim();
    var source = String(data.source || '').trim();
    var campaign = String(data.campaign || '').trim();
    var page = String(data.page || '').trim();

    if (name.length < 2 || !/^[6-9]\d{9}$/.test(phone) || city.length < 2) {
      return jsonResponse_({
        status: 'error',
        message: 'Please enter valid name, 10-digit mobile number, and city.'
      });
    }

    var sheet = getOrCreateSheet_();
    var lastRow = sheet.getLastRow();
    var nowMs = Date.now();
    var windowMs = DUPLICATE_WINDOW_HOURS > 0 ? DUPLICATE_WINDOW_HOURS * 60 * 60 * 1000 : 0;

    if (lastRow > 1) {
      // Read Timestamp (col 1) through Phone (col 3) to check duplicates
      var rows = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
      for (var i = rows.length - 1; i >= 0; i--) {
        var rowPhone = normalizePhone_(rows[i][2]);
        if (rowPhone !== phone) continue;

        if (windowMs === 0) {
          return jsonResponse_({
            status: 'duplicate',
            message: 'This mobile number is already registered. Our team will contact you shortly.'
          });
        }

        var rowTime = rows[i][0] ? new Date(rows[i][0]).getTime() : 0;
        if (rowTime && (nowMs - rowTime) < windowMs) {
          return jsonResponse_({
            status: 'duplicate',
            message: 'You already submitted recently. Please wait ' + DUPLICATE_WINDOW_HOURS + ' hours.'
          });
        }
      }
    }

    sheet.appendRow([
      new Date(nowMs),
      name,
      "'" + phone,
      city,
      pack,
      painArea,
      source,
      campaign,
      page
    ]);

    return jsonResponse_({
      status: 'success',
      message: 'Lead saved successfully.'
    });
  } catch (err) {
    return jsonResponse_({
      status: 'error',
      message: err && err.message ? err.message : 'Server error'
    });
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}
