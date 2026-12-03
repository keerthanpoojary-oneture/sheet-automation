/**
 * OwnerSheets.gs
 * Per-owner personal Google Spreadsheets:
 * Creates one spreadsheet per To recipient, shares Viewer access with To + CC,
 * appends only event/remediation columns (deduplicated by finding_uid),
 * and reuses the same spreadsheet on subsequent notifications.
 * Compatible with Google Apps Script V8 runtime.
 */

/**
 * Ensures the personal spreadsheet has the My_Findings tab, bold/frozen headers,
 * and hidden finding_uid deduplication column.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} personalSs
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function ensurePersonalFindingsSheet(personalSs) {
  var sheet = personalSs.getSheetByName(OWNER_SHEET_TAB);
  if (!sheet) {
    var sheets = personalSs.getSheets();
    sheet = sheets && sheets.length > 0 ? sheets[0] : personalSs.insertSheet(OWNER_SHEET_TAB);
    if (sheet.getName() !== OWNER_SHEET_TAB) {
      sheet.setName(OWNER_SHEET_TAB);
    }
  }

  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    var headerRange = sheet.getRange(1, 1, 1, OWNER_SHEET_HEADERS.length);
    headerRange.setValues([OWNER_SHEET_HEADERS]);
    headerRange.setFontWeight('bold');
    sheet.setFrozenRows(1);
    applyStrictColumnFormats(sheet, OWNER_SHEET_HEADERS);
    if (typeof sheet.hideColumns === 'function') {
      sheet.hideColumns(OWNER_SHEET_HEADERS.length);
    }
  }

  return sheet;
}

/**
 * Looks up an existing Owner_Sheets row by normalized owner_email.
 * @param {string} normalizedOwner
 * @return {{ rowNumber: number, data: Object<string, *> }|null}
 */
function findOwnerSheetRecord(normalizedOwner) {
  var rows = readRowsAsObjects(SHEET_NAMES.OWNER_SHEETS);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i].data.owner_email || '').trim().toLowerCase() === normalizedOwner) {
      return rows[i];
    }
  }
  return null;
}

/**
 * Opens an existing personal spreadsheet for ownerEmail, or creates a new one
 * and records it in Owner_Sheets. Recreates automatically if the Drive file was deleted.
 * @param {string} ownerEmail
 * @return {{ spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet, sheet: GoogleAppsScript.Spreadsheet.Sheet, record: { rowNumber: number, data: Object<string, *> } }}
 */
function getOrCreateOwnerSpreadsheet(ownerEmail) {
  var normalized = String(ownerEmail || '').trim().toLowerCase();
  var existing = findOwnerSheetRecord(normalized);

  if (existing && existing.data.spreadsheet_id) {
    try {
      var opened = SpreadsheetApp.openById(String(existing.data.spreadsheet_id));
      var openedSheet = ensurePersonalFindingsSheet(opened);
      return {
        spreadsheet: opened,
        sheet: openedSheet,
        record: existing,
      };
    } catch (err) {
      console.warn('Could not open personal sheet for ' + normalized + ', creating a new one: ' + err.message);
    }
  }

  var nowIso = new Date().toISOString();
  var created = SpreadsheetApp.create('Security Findings - ' + normalized);
  var personalSheet = ensurePersonalFindingsSheet(created);
  var newId = created.getId();
  var newUrl = created.getUrl();

  if (existing) {
    updateRowFields(SHEET_NAMES.OWNER_SHEETS, existing.rowNumber, {
      spreadsheet_id: newId,
      spreadsheet_url: newUrl,
      shared_with: '',
      last_updated_at: nowIso,
    });
    existing.data.spreadsheet_id = newId;
    existing.data.spreadsheet_url = newUrl;
    existing.data.shared_with = '';
    existing.data.last_updated_at = nowIso;
    return {
      spreadsheet: created,
      sheet: personalSheet,
      record: existing,
    };
  }

  var newRowData = {
    owner_email: normalized,
    spreadsheet_id: newId,
    spreadsheet_url: newUrl,
    shared_with: '',
    created_at: nowIso,
    last_updated_at: nowIso,
  };
  var insertedRows = appendObjects(SHEET_NAMES.OWNER_SHEETS, [newRowData]);
  return {
    spreadsheet: created,
    sheet: personalSheet,
    record: { rowNumber: insertedRows[0], data: newRowData },
  };
}

/**
 * Grants Viewer access to the To owner if not already recorded in shared_with.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} personalSs
 * @param {{ rowNumber: number, data: Object<string, *> }} record
 * @param {string} ownerEmail
 */
function ensureOwnerSheetViewer(personalSs, record, ownerEmail) {
  var email = String(ownerEmail || '').trim().toLowerCase();
  if (!email || !EMAIL_REGEX.test(email)) {
    return;
  }

  var existingList = String(record.data.shared_with || '')
    .split(/[;,]+/)
    .map(function (e) { return e.trim().toLowerCase(); })
    .filter(Boolean);

  if (existingList.indexOf(email) !== -1) {
    return;
  }

  try {
    personalSs.addViewer(email);
    existingList.push(email);
    var joined = existingList.join(', ');
    updateRowFields(SHEET_NAMES.OWNER_SHEETS, record.rowNumber, { shared_with: joined });
    record.data.shared_with = joined;
  } catch (shareErr) {
    console.warn('Could not add viewer "' + email + '" to personal sheet: ' + shareErr.message);
  }
}

function buildOwnerSheetSignature(f) {
  var fields = [
    f.finding_uid,
    f.project,
    f.service,
    f.resource_id,
    f.resource_arn,
    f.severity,
    f.status_code,
    f.title,
    f.recommended_solution,
  ];
  return JSON.stringify(fields.map(function (v) {
    return String(v === null || v === undefined ? '' : v).trim();
  }));
}

/**
 * Appends new event/remediation rows into the personal spreadsheet, skipping only
 * rows whose full normalized content signature is already present.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} personalSheet
 * @param {Array<Object<string, *>>} linkedFindings
 * @param {string} notifiedAtIso
 * @return {number} Count of newly appended rows
 */
function appendFindingsToOwnerSheet(personalSheet, linkedFindings, notifiedAtIso) {
  var existingSigs = {};
  var lastRow = personalSheet.getLastRow();

  if (lastRow > 1) {
    var existingRows = personalSheet.getRange(2, 1, lastRow - 1, OWNER_SHEET_HEADERS.length).getValues();
    for (var r = 0; r < existingRows.length; r++) {
      var row = existingRows[r];
      var sig = buildOwnerSheetSignature({
        finding_uid: row[10],
        project: row[1],
        service: row[2],
        resource_id: row[3],
        resource_arn: row[4],
        severity: row[5],
        status_code: row[6],
        title: row[7],
        recommended_solution: row[8],
      });
      existingSigs[sig] = true;
    }
  }

  var rowsToWrite = [];
  for (var i = 0; i < linkedFindings.length; i++) {
    var f = linkedFindings[i];
    var fSig = buildOwnerSheetSignature(f);
    if (existingSigs[fSig]) {
      continue;
    }
    existingSigs[fSig] = true;

    rowsToWrite.push([
      f.sl_no !== undefined && f.sl_no !== null ? f.sl_no : '',
      f.project || '',
      f.service || '',
      f.resource_id || '',
      f.resource_arn || '',
      f.severity || '',
      f.status_code || '',
      f.title || '',
      f.recommended_solution || '',
      notifiedAtIso,
      String(f.finding_uid || '').trim(),
    ]);
  }

  if (rowsToWrite.length > 0) {
    var startRow = Math.max(personalSheet.getLastRow(), 1) + 1;
    personalSheet
      .getRange(startRow, 1, rowsToWrite.length, OWNER_SHEET_HEADERS.length)
      .setValues(rowsToWrite);
  }

  return rowsToWrite.length;
}

/**
 * Provisions/reuses the personal spreadsheet for recipientEmail, shares Viewer access
 * with recipientEmail, appends new findings, and returns its URL.
 * @param {string} recipientEmail
 * @param {Array<Object<string, *>>} linkedFindings
 * @return {string} Personal spreadsheet URL
 */
function syncOwnerPersonalSpreadsheet(recipientEmail, linkedFindings) {
  var nowIso = new Date().toISOString();
  var bundle = getOrCreateOwnerSpreadsheet(recipientEmail);

  ensureOwnerSheetViewer(bundle.spreadsheet, bundle.record, recipientEmail);
  var appended = appendFindingsToOwnerSheet(bundle.sheet, linkedFindings, nowIso);

  if (appended > 0) {
    updateRowFields(SHEET_NAMES.OWNER_SHEETS, bundle.record.rowNumber, {
      last_updated_at: nowIso,
    });
  }

  return bundle.spreadsheet.getUrl();
}
