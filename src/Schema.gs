/**
 * Schema.gs
 * Phase 1: Spreadsheet Foundation — tab initialization, header setup,
 * schema validation, and custom Google Sheets menu.
 * Compatible with Google Apps Script V8 runtime.
 */

/**
 * Adds the Security Ops menu when the spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Security Ops')
    .addItem('Open Control Panel', 'openAdminSidebar')
    .addSeparator()
    .addItem('Initialize / Reset Sheet Foundation', 'runInitializeSpreadsheetUI')
    .addItem('Repair Missing Tabs & Config', 'runRepairSpreadsheetUI')
    .addItem('Validate Schema & Config', 'runValidateSchemaUI')
    .addSeparator()
    .addItem('Send All Pending Updates (Manual)', 'runManualDispatchUI')
    .addItem('Enqueue Instant Digest', 'runEnqueueInstantUI')
    .addItem('Enqueue Monthly Digest', 'runEnqueueMonthlyUI')
    .addItem('Process Email Queue', 'runProcessEmailQueueUI')
    .addItem('Run Retry Sweeper', 'runRetrySweeperUI')
    .addSeparator()
    .addItem('Install / Refresh Automated Triggers', 'runInstallTriggersUI')
    .addItem('View Installed Triggers', 'runViewTriggersUI')
    .addToUi();
}

var NUMERIC_COLUMNS = Object.freeze({
  sl_no: true,
  finding_count: true,
  retry_count: true,
});

var PROTECTED_SHEETS = Object.freeze({
  Email_Queue: true,
  Owner_Sheets: true,
});

/**
 * Applies strict column number formats: '0' for numeric counters/IDs and '@' (Plain Text)
 * for all other columns so Google Sheets never auto-converts strings or numbers into dates.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string[]} headers
 */
function applyStrictColumnFormats(sheet, headers) {
  if (typeof sheet.getMaxRows !== 'function') {
    return;
  }
  var maxRows = sheet.getMaxRows();
  if (maxRows <= 1) {
    return;
  }
  for (var c = 0; c < headers.length; c++) {
    var colRange = sheet.getRange(2, c + 1, maxRows - 1, 1);
    if (typeof colRange.setNumberFormat === 'function') {
      colRange.setNumberFormat(NUMERIC_COLUMNS[headers[c]] ? '0' : '@');
    }
  }
}

/**
 * Permanently protects managed internal tabs from edits by non-owner collaborators.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function protectManagedSheet(sheet) {
  if (typeof sheet.protect !== 'function') {
    return;
  }
  try {
    var protection = sheet.protect().setDescription('Managed by Security Ops — do not edit manually');
    if (typeof protection.removeEditors === 'function' && typeof protection.getEditors === 'function') {
      protection.removeEditors(protection.getEditors());
    }
  } catch (err) {
    console.warn('Could not protect sheet "' + sheet.getName() + '": ' + err.message);
  }
}

/**
 * Ensures a single tab exists and has its expected header row.
 * When resetExisting is true, clears any previous rows/config on the tab before writing headers.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} sheetName
 * @param {string[]} expectedHeaders
 * @param {boolean=} resetExisting
 * @return {{ createdTab: boolean, clearedTab: boolean, wroteHeaders: boolean }}
 */
function ensureTabAndHeaders(ss, sheetName, expectedHeaders, resetExisting) {
  var sheet = ss.getSheetByName(sheetName);
  var createdTab = false;
  var clearedTab = false;
  var wroteHeaders = false;

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    createdTab = true;
  } else if (resetExisting) {
    sheet.clear();
    clearedTab = true;
  }

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  var firstRowEmpty = lastRow === 0 || lastCol === 0;

  if (!firstRowEmpty) {
    var existingRow1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    firstRowEmpty = !isRowNonEmpty(existingRow1);
  }

  if (firstRowEmpty) {
    var headerRange = sheet.getRange(1, 1, 1, expectedHeaders.length);
    headerRange.setValues([expectedHeaders]);
    headerRange.setFontWeight('bold');
    sheet.setFrozenRows(1);
    applyStrictColumnFormats(sheet, expectedHeaders);
    wroteHeaders = true;
  }

  if (PROTECTED_SHEETS[sheetName] && (createdTab || clearedTab)) {
    protectManagedSheet(sheet);
  }

  return { createdTab: createdTab, clearedTab: clearedTab, wroteHeaders: wroteHeaders };
}

/**
 * Cleanly initializes (or resets) all four required tabs, wiping any previous
 * test rows/obsolete Config keys and creating fresh production tabs and defaults.
 * @return {{ tabs: Object, configAdded: string[], validation: Object }}
 */
function initializeSpreadsheet() {
  var ss = getActiveSpreadsheetOrThrow();
  var tabResults = {};
  var tabNames = Object.keys(SHEET_HEADERS);

  for (var i = 0; i < tabNames.length; i++) {
    var name = tabNames[i];
    tabResults[name] = ensureTabAndHeaders(ss, name, SHEET_HEADERS[name], true);
  }

  // Remove legacy Dispatch_Log tab if present from earlier versions.
  var legacyLog = ss.getSheetByName('Dispatch_Log');
  if (legacyLog && typeof ss.deleteSheet === 'function' && typeof ss.getSheets === 'function' && ss.getSheets().length > 1) {
    ss.deleteSheet(legacyLog);
  }

  var configInit = initConfigDefaults();
  var validation = validateSpreadsheetSchema();

  if (!validation.valid) {
    throw new Error(
      'Spreadsheet schema validation failed after initialization: ' +
        validation.errors.join(' | ')
    );
  }

  return {
    tabs: tabResults,
    configAdded: configInit.addedKeys,
    validation: validation,
  };
}

/**
 * Non-destructive repair: creates any missing tabs/headers and adds missing Config defaults
 * without clearing existing production rows.
 * @return {{ tabs: Object, configAdded: string[], validation: Object }}
 */
function repairSpreadsheetSchema() {
  var ss = getActiveSpreadsheetOrThrow();
  var tabResults = {};
  var tabNames = Object.keys(SHEET_HEADERS);

  for (var i = 0; i < tabNames.length; i++) {
    var name = tabNames[i];
    tabResults[name] = ensureTabAndHeaders(ss, name, SHEET_HEADERS[name], false);
  }

  var configInit = initConfigDefaults();
  var validation = validateSpreadsheetSchema();

  if (!validation.valid) {
    throw new Error(
      'Spreadsheet schema validation failed after repair: ' +
        validation.errors.join(' | ')
    );
  }

  return {
    tabs: tabResults,
    configAdded: configInit.addedKeys,
    validation: validation,
  };
}

/**
 * Validates that all required tabs exist, have all expected headers with no
 * duplicates, and that Config values pass validation.
 * @return {{ valid: boolean, errors: string[], warnings: string[], details: Object }}
 */
function validateSpreadsheetSchema() {
  var ss = getActiveSpreadsheetOrThrow();
  var errors = [];
  var warnings = [];
  var details = {};
  var tabNames = Object.keys(SHEET_HEADERS);

  for (var i = 0; i < tabNames.length; i++) {
    var sheetName = tabNames[i];
    var expected = SHEET_HEADERS[sheetName];
    var sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      errors.push('Missing required tab "' + sheetName + '".');
      details[sheetName] = { exists: false };
      continue;
    }

    var headerInfo;
    try {
      headerInfo = getHeaderMap(sheet);
    } catch (err) {
      errors.push(err.message);
      details[sheetName] = { exists: true, duplicateHeaders: true };
      continue;
    }

    var missingCols = [];
    for (var c = 0; c < expected.length; c++) {
      if (!Object.prototype.hasOwnProperty.call(headerInfo.indexByName, expected[c])) {
        missingCols.push(expected[c]);
      }
    }

    if (missingCols.length > 0) {
      errors.push(
        'Tab "' + sheetName + '" is missing required column(s): ' + missingCols.join(', ')
      );
    }

    var extraCols = [];
    for (var h = 0; h < headerInfo.headers.length; h++) {
      var colName = headerInfo.headers[h];
      if (colName && expected.indexOf(colName) === -1) {
        extraCols.push(colName);
      }
    }
    if (extraCols.length > 0) {
      warnings.push('Tab "' + sheetName + '" has extra column(s): ' + extraCols.join(', '));
    }

    details[sheetName] = {
      exists: true,
      missingCols: missingCols,
      extraCols: extraCols,
      rowCount: Math.max(0, sheet.getLastRow() - 1),
    };
  }

  if (details[SHEET_NAMES.CONFIG] && details[SHEET_NAMES.CONFIG].exists &&
      (!details[SHEET_NAMES.CONFIG].missingCols || details[SHEET_NAMES.CONFIG].missingCols.length === 0)) {
    var cfgCheck = validateConfig();
    if (!cfgCheck.valid) {
      for (var e = 0; e < cfgCheck.errors.length; e++) {
        errors.push(cfgCheck.errors[e]);
      }
    }
    details.configValidation = cfgCheck;
  }

  return {
    valid: errors.length === 0,
    errors: errors,
    warnings: warnings,
    details: details,
  };
}

/**
 * UI wrapper for resetting/initializing the spreadsheet foundation from the Security Ops menu.
 * Prompts for confirmation to protect existing production data.
 */
function runInitializeSpreadsheetUI() {
  var ui = SpreadsheetApp.getUi();
  var choice = ui.alert(
    'Reset & Initialize Sheet Foundation',
    'This will clear existing data in Findings, Email_Queue, Config, and Owner_Sheets and rebuild fresh tabs. Continue?',
    ui.ButtonSet.YES_NO
  );
  if (choice !== ui.Button.YES) {
    return;
  }

  var result = initializeSpreadsheet();
  var msg = 'Fresh foundation initialized.\n' +
    'Config keys initialized: ' + result.configAdded.join(', ') + '\n' +
    'Schema valid: ' + result.validation.valid;
  ui.alert('Security Ops — Initialize', msg, ui.ButtonSet.OK);
}

/**
 * UI wrapper for non-destructive repair from the Security Ops menu.
 */
function runRepairSpreadsheetUI() {
  var result = repairSpreadsheetSchema();
  var msg = 'Repair complete (existing rows preserved).\n' +
    'Config keys added: ' + (result.configAdded.length ? result.configAdded.join(', ') : 'none') + '\n' +
    'Schema valid: ' + result.validation.valid;
  SpreadsheetApp.getUi().alert('Security Ops — Repair', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * UI wrapper for validating schema & config from the Security Ops menu.
 */
function runValidateSchemaUI() {
  var result = validateSpreadsheetSchema();
  var lines = [
    'Valid: ' + result.valid,
    'Errors: ' + (result.errors.length ? '\n- ' + result.errors.join('\n- ') : 'None'),
    'Warnings: ' + (result.warnings.length ? '\n- ' + result.warnings.join('\n- ') : 'None'),
  ];
  SpreadsheetApp.getUi().alert('Schema Validation', lines.join('\n\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * UI wrapper to send all currently PENDING findings via Manual mode.
 */
function runManualDispatchUI() {
  var res = runManualPipeline();
  var enq = res.enqueueResult;
  var msg = enq.queuedCount === 0
    ? 'No PENDING findings to send.'
    : 'Batch: ' + enq.batchId +
      '\nDigests sent: ' + (res.queueResult ? res.queueResult.sent : 0) +
      '\nFindings covered: ' + enq.findingCount;
  SpreadsheetApp.getUi().alert('Manual Dispatch', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * UI wrapper to enqueue instant digests for PENDING findings.
 */
function runEnqueueInstantUI() {
  var res = enqueueInstantDigest();
  var msg = res.skipped
    ? 'Skipped: ' + res.reason
    : 'Batch: ' + res.batchId + '\nQueue entries created: ' + res.queuedCount + '\nFindings grouped: ' + res.findingCount;
  SpreadsheetApp.getUi().alert('Enqueue Instant Digest', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * UI wrapper to enqueue monthly digests for PENDING findings.
 */
function runEnqueueMonthlyUI() {
  var res = enqueueMonthlyDigest();
  var msg = res.skipped
    ? 'Skipped: ' + res.reason
    : 'Batch: ' + res.batchId + '\nQueue entries created: ' + res.queuedCount + '\nFindings grouped: ' + res.findingCount;
  SpreadsheetApp.getUi().alert('Enqueue Monthly Digest', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * UI wrapper to process eligible Email_Queue entries immediately.
 */
function runProcessEmailQueueUI() {
  var res = processEmailQueue();
  var msg = [
    'Processed: ' + res.processed,
    'Sent: ' + res.sent,
    'Retried: ' + res.retried,
    'Dead-lettered: ' + res.deadLettered,
    'Stopped reason: ' + res.stoppedReason,
    'Continuation scheduled: ' + res.continuationScheduled,
    'Remaining eligible: ' + res.remainingEligible,
  ].join('\n');
  SpreadsheetApp.getUi().alert('Process Email Queue', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * UI wrapper to recover stale PROCESSING rows and sweep due retries.
 */
function runRetrySweeperUI() {
  var res = runRetrySweeper();
  var msg = [
    'Stale scanned: ' + res.recovery.scanned,
    'Recovered to RETRY: ' + res.recovery.retried,
    'Recovered to DEAD_LETTER: ' + res.recovery.deadLettered,
    '---',
    'Queue processed: ' + res.queueResult.processed,
    'Sent: ' + res.queueResult.sent,
    'Retried: ' + res.queueResult.retried,
    'Dead-lettered: ' + res.queueResult.deadLettered,
  ].join('\n');
  SpreadsheetApp.getUi().alert('Retry Sweeper', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * UI wrapper to install/refresh automated monthly and retry sweeper triggers.
 */
function runInstallTriggersUI() {
  var res = installTriggers();
  var msg = [
    'Monthly trigger: Day ' + res.monthlyDay + ' at ' + res.monthlyHour + ':00',
    'Retry sweeper: Every ' + res.sweeperEveryMinutes + ' minutes',
    'Removed previous managed triggers: ' + res.removedDuplicates,
    'Active triggers count: ' + res.activeTriggers.length,
  ].join('\n');
  SpreadsheetApp.getUi().alert('Triggers Installed', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * UI wrapper to display currently installed project triggers.
 */
function runViewTriggersUI() {
  var list = getInstalledTriggersSummary();
  var msg = list.length === 0
    ? 'No project triggers currently installed.'
    : list.map(function (t, idx) {
        return (idx + 1) + '. ' + t.handler + ' (' + t.eventType + ')';
      }).join('\n');
  SpreadsheetApp.getUi().alert('Installed Triggers', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}
