/**
 * AdminApi.gs
 * Phase 7: Backend API, Administrator Authorization, and Monitoring State
 * for Sidebar.html Control Panel.
 * Compatible with Google Apps Script V8 runtime.
 */

var SIDEBAR_ALLOWED_TOGGLES = Object.freeze({
  INSTANT_ENABLED: true,
});

/**
 * Opens the Security Ops right-hand Admin Control Panel sidebar.
 */
function openAdminSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Security Ops Control Panel')
    .setWidth(320);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Returns the active user's email safely.
 * @return {string}
 */
function getActiveUserEmailSafe() {
  try {
    return String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  } catch (e) {
    return '';
  }
}

/**
 * Returns the spreadsheet owner's email safely.
 * @return {string}
 */
function getSpreadsheetOwnerEmailSafe() {
  try {
    var ss = getActiveSpreadsheetOrThrow();
    var owner = ss.getOwner();
    return owner ? String(owner.getEmail() || '').trim().toLowerCase() : '';
  } catch (e) {
    return '';
  }
}

/**
 * Checks whether the current user is an authorized administrator
 * (spreadsheet owner or configured ADMIN_ALERT_EMAIL).
 * @param {Object<string, *>=} config
 * @return {{ authorized: boolean, activeEmail: string, ownerEmail: string, adminEmail: string }}
 */
function checkAdminAuthorization(config) {
  var cfg = config || getConfig();
  var activeEmail = getActiveUserEmailSafe();
  var ownerEmail = getSpreadsheetOwnerEmailSafe();
  var adminEmail = String(cfg.ADMIN_ALERT_EMAIL || '').trim().toLowerCase();

  var authorized = false;
  if (activeEmail) {
    authorized =
      (ownerEmail && activeEmail === ownerEmail) ||
      (adminEmail && activeEmail === adminEmail);
  }

  return {
    authorized: Boolean(authorized),
    activeEmail: activeEmail,
    ownerEmail: ownerEmail,
    adminEmail: adminEmail,
  };
}

/**
 * Enforces administrator authorization before executing sensitive operations.
 * @param {Object<string, *>=} config
 * @return {{ authorized: boolean, activeEmail: string }}
 */
function assertAuthorizedAdmin(config) {
  var auth = checkAdminAuthorization(config);
  if (!auth.authorized) {
    throw new Error(
      'Unauthorized: Administrator access is required (current user: "' +
        (auth.activeEmail || 'unknown') +
        '").'
    );
  }
  return auth;
}

function toIsoOrString(val) {
  if (Object.prototype.toString.call(val) === '[object Date]' && typeof val.toISOString === 'function') {
    return val.toISOString();
  }
  return String(val === null || val === undefined ? '' : val);
}

/**
 * Aggregates queue counts, recent queue outcomes, config toggles, and quota
 * for the Sidebar monitoring panel (backed directly by Email_Queue).
 * @return {Object}
 */
function getAdminDashboardState() {
  var config = getConfig();
  var auth = checkAdminAuthorization(config);
  var queueRows = readRowsAsObjects(SHEET_NAMES.EMAIL_QUEUE);

  var counts = {
    QUEUED: 0,
    PROCESSING: 0,
    RETRY: 0,
    SENT: 0,
    DEAD_LETTER: 0,
  };

  for (var i = 0; i < queueRows.length; i++) {
    var st = String(queueRows[i].data.status || '');
    if (Object.prototype.hasOwnProperty.call(counts, st)) {
      counts[st]++;
    }
  }

  var remainingQuota = 0;
  try {
    remainingQuota = MailApp.getRemainingDailyQuota();
  } catch (e) {
    remainingQuota = -1;
  }

  return {
    authorized: auth.authorized,
    activeEmail: auth.activeEmail,
    config: {
      INSTANT_ENABLED: config.INSTANT_ENABLED,
      MONTHLY_ENABLED: config.MONTHLY_ENABLED,
      MONTHLY_DAY: config.MONTHLY_DAY,
    },
    counts: counts,
    remainingQuota: remainingQuota,
    ingestionAvailable: typeof ingestOcsfJson === 'function',
  };
}

/**
 * Toggles an allowed admin setting (INSTANT_ENABLED) from the sidebar.
 * MONTHLY_ENABLED is intentionally not toggleable from the sidebar.
 * @param {string} key
 * @param {boolean} value
 * @return {{ ok: boolean, key: string, value: boolean, state: Object }}
 */
function sidebarSetConfigToggle(key, value) {
  var config = getConfig();
  assertAuthorizedAdmin(config);

  if (!SIDEBAR_ALLOWED_TOGGLES[key]) {
    throw new Error('Setting "' + key + '" cannot be modified from the Control Panel.');
  }

  var updated = setConfigValue(key, Boolean(value));
  return {
    ok: true,
    key: key,
    value: updated[key],
    state: getAdminDashboardState(),
  };
}

/**
 * Manually sends all currently PENDING findings immediately (ignores INSTANT_ENABLED).
 * @return {{ ok: boolean, result: Object, state: Object }}
 */
function sidebarRunManual() {
  assertAuthorizedAdmin();
  var result = runManualPipeline();
  return {
    ok: true,
    result: result,
    state: getAdminDashboardState(),
  };
}

/**
 * Manually triggers the Instant notification pipeline from the sidebar.
 * @return {{ ok: boolean, result: Object, state: Object }}
 */
function sidebarRunInstant() {
  assertAuthorizedAdmin();
  var result = runInstantPipeline();
  return {
    ok: true,
    result: result,
    state: getAdminDashboardState(),
  };
}

/**
 * Manually triggers the Monthly digest pipeline from the sidebar.
 * @return {{ ok: boolean, result: Object, state: Object }}
 */
function sidebarRunMonthly() {
  assertAuthorizedAdmin();
  var result = runMonthlyPipeline();
  return {
    ok: true,
    result: result,
    state: getAdminDashboardState(),
  };
}

/**
 * Manually triggers stale PROCESSING recovery + retry queue sweeping from the sidebar.
 * @return {{ ok: boolean, result: Object, state: Object }}
 */
function sidebarRunRetrySweeper() {
  assertAuthorizedAdmin();
  var result = runRetrySweeper();
  return {
    ok: true,
    result: result,
    state: getAdminDashboardState(),
  };
}

/**
 * Manually triggers Email_Queue processing from the sidebar.
 * @return {{ ok: boolean, result: Object, state: Object }}
 */
function sidebarProcessQueue() {
  assertAuthorizedAdmin();
  var result = processEmailQueue();
  return {
    ok: true,
    result: result,
    state: getAdminDashboardState(),
  };
}

/**
 * Accepts OCSF JSON text from the sidebar (file upload or pasted JSON).
 * Calls Phase 2 ingestOcsfJson().
 * @param {string} jsonText
 * @return {{ ok: boolean, notImplemented?: boolean, message?: string, result?: Object, state: Object }}
 */
function sidebarIngestOcsfJson(jsonText) {
  assertAuthorizedAdmin();
  if (!jsonText || !String(jsonText).trim()) {
    throw new Error('Please paste or upload non-empty OCSF JSON.');
  }

  if (typeof ingestOcsfJson !== 'function') {
    return {
      ok: false,
      notImplemented: true,
      message: 'OCSF JSON ingestion (Ingest.gs) is not installed.',
      state: getAdminDashboardState(),
    };
  }

  var result = ingestOcsfJson(jsonText);
  return {
    ok: true,
    result: result,
    state: getAdminDashboardState(),
  };
}
