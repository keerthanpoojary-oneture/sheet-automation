/**
 * SheetRepo.gs
 * Reusable header-aware spreadsheet read/write helpers using batch operations.
 * Compatible with Google Apps Script V8 runtime.
 */

/**
 * Returns the active spreadsheet, or throws a clear error if unavailable.
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function getActiveSpreadsheetOrThrow() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('No active spreadsheet found. Run from a container-bound Apps Script.');
  }
  return ss;
}

/**
 * Returns a sheet by name or throws if missing.
 * @param {string} sheetName
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getSheetOrThrow(sheetName) {
  var ss = getActiveSpreadsheetOrThrow();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('Missing required sheet tab: ' + sheetName);
  }
  return sheet;
}

/**
 * Reads row 1 headers and returns an object mapping headerName -> 0-based column index.
 * Throws if duplicate or blank headers are found inside the non-empty header range.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @return {{ headers: string[], indexByName: Object<string, number> }}
 */
function getHeaderMap(sheet) {
  var lastCol = sheet.getLastColumn();
  if (lastCol === 0) {
    return { headers: [], indexByName: {} };
  }

  var rawHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var headers = [];
  var indexByName = {};
  var duplicates = [];

  for (var i = 0; i < rawHeaders.length; i++) {
    var name = String(rawHeaders[i] === null || rawHeaders[i] === undefined ? '' : rawHeaders[i]).trim();
    headers.push(name);
    if (!name) {
      continue;
    }
    if (Object.prototype.hasOwnProperty.call(indexByName, name)) {
      duplicates.push(name);
    } else {
      indexByName[name] = i;
    }
  }

  if (duplicates.length > 0) {
    throw new Error(
      'Duplicate header(s) detected in "' + sheet.getName() + '": ' + duplicates.join(', ')
    );
  }

  return { headers: headers, indexByName: indexByName };
}

/**
 * Checks whether a row array contains at least one non-empty cell.
 * @param {Array<*>} rowValues
 * @return {boolean}
 */
function isRowNonEmpty(rowValues) {
  for (var i = 0; i < rowValues.length; i++) {
    if (rowValues[i] !== '' && rowValues[i] !== null && rowValues[i] !== undefined) {
      return true;
    }
  }
  return false;
}

/**
 * Reads all non-empty data rows from a sheet as plain objects keyed by header name.
 * @param {string} sheetName
 * @return {Array<{ rowNumber: number, data: Object<string, *> }>}
 */
function readRowsAsObjects(sheetName) {
  var sheet = getSheetOrThrow(sheetName);
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) {
    return [];
  }

  var headerInfo = getHeaderMap(sheet);
  var headers = headerInfo.headers;
  var values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var results = [];

  for (var r = 0; r < values.length; r++) {
    var row = values[r];
    if (!isRowNonEmpty(row)) {
      continue;
    }
    var obj = {};
    for (var c = 0; c < headers.length; c++) {
      if (headers[c]) {
        obj[headers[c]] = row[c];
      }
    }
    results.push({
      rowNumber: r + 2,
      data: obj,
    });
  }

  return results;
}

/**
 * Converts a plain object to a row array aligned to the sheet's headers.
 * @param {Object<string, *>} obj
 * @param {string[]} headers
 * @return {Array<*>}
 */
function objectToRowArray(obj, headers) {
  var row = new Array(headers.length);
  for (var c = 0; c < headers.length; c++) {
    var key = headers[c];
    if (!key || !Object.prototype.hasOwnProperty.call(obj, key) || obj[key] === undefined) {
      row[c] = '';
    } else {
      row[c] = obj[key];
    }
  }
  return row;
}

/**
 * Appends an array of objects to a sheet using a single batch setValues call.
 * @param {string} sheetName
 * @param {Array<Object<string, *>>} objects
 * @return {number[]} 1-based row numbers of the appended rows
 */
function appendObjects(sheetName, objects) {
  if (!objects || objects.length === 0) {
    return [];
  }

  var sheet = getSheetOrThrow(sheetName);
  var headerInfo = getHeaderMap(sheet);
  var headers = headerInfo.headers;
  if (headers.length === 0) {
    throw new Error('Cannot append to "' + sheetName + '": header row is empty.');
  }

  var rowsToAppend = [];
  for (var i = 0; i < objects.length; i++) {
    rowsToAppend.push(objectToRowArray(objects[i], headers));
  }

  var startRow = Math.max(sheet.getLastRow(), 1) + 1;
  sheet.getRange(startRow, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);

  var rowNumbers = [];
  for (var r = 0; r < rowsToAppend.length; r++) {
    rowNumbers.push(startRow + r);
  }
  return rowNumbers;
}

/**
 * Updates specific header-mapped fields on a single 1-based row.
 * @param {string} sheetName
 * @param {number} rowNumber
 * @param {Object<string, *>} patch
 */
function updateRowFields(sheetName, rowNumber, patch) {
  batchUpdateRows(sheetName, [{ rowNumber: rowNumber, patch: patch }]);
}

/**
 * Applies multiple row patches in a single read-modify-write batch operation.
 * @param {string} sheetName
 * @param {Array<{ rowNumber: number, patch: Object<string, *> }>} updates
 */
function batchUpdateRows(sheetName, updates) {
  if (!updates || updates.length === 0) {
    return;
  }

  var sheet = getSheetOrThrow(sheetName);
  var headerInfo = getHeaderMap(sheet);
  var headers = headerInfo.headers;
  var indexByName = headerInfo.indexByName;
  var lastRow = sheet.getLastRow();

  var minRow = Infinity;
  var maxRow = -Infinity;
  for (var i = 0; i < updates.length; i++) {
    var rn = updates[i].rowNumber;
    if (!Number.isInteger(rn) || rn < 2 || rn > lastRow) {
      throw new Error('Invalid rowNumber ' + rn + ' for sheet "' + sheetName + '" (lastRow=' + lastRow + ').');
    }
    if (rn < minRow) minRow = rn;
    if (rn > maxRow) maxRow = rn;
  }

  var numRows = maxRow - minRow + 1;
  var range = sheet.getRange(minRow, 1, numRows, headers.length);
  var matrix = range.getValues();

  for (var u = 0; u < updates.length; u++) {
    var rowOffset = updates[u].rowNumber - minRow;
    var patch = updates[u].patch || {};
    var keys = Object.keys(patch);
    for (var k = 0; k < keys.length; k++) {
      var colName = keys[k];
      if (!Object.prototype.hasOwnProperty.call(indexByName, colName)) {
        throw new Error('Unknown column "' + colName + '" on sheet "' + sheetName + '".');
      }
      var colIdx = indexByName[colName];
      matrix[rowOffset][colIdx] = patch[colName] === undefined ? '' : patch[colName];
    }
  }

  range.setValues(matrix);
}
