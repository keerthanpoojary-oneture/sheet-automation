/**
 * Retry.gs
 * Phase 5: Shared Retry Infrastructure, Error Classification, Exponential Backoff,
 * Dead-Letter Alerts, and Stale PROCESSING Recovery.
 * Compatible with Google Apps Script V8 runtime.
 */

var ERROR_CLASS = Object.freeze({
  TRANSIENT: 'TRANSIENT',
  PERMANENT: 'PERMANENT',
});

var MAX_BACKOFF_MINUTES = 1440; // Cap exponential backoff at 24 hours

var PERMANENT_ERROR_PATTERNS = [
  /invalid recipient_email/i,
  /invalid email/i,
  /address unavailable/i,
  /no recipient addresses/i,
  /no linked findings found/i,
  /message body too large/i,
  /exceeds maximum/i,
  /invalid argument/i,
  /permission denied/i,
  /authorization is required/i,
];

var TRANSIENT_ERROR_PATTERNS = [
  /rate limit/i,
  /too many requests/i,
  /service invoked too many times/i,
  /temporary/i,
  /timed?\s*out/i,
  /internal error/i,
  /service error/i,
  /unavailable/i,
  /\b(429|500|502|503|504)\b/,
];

/**
 * Classifies a MailApp or digest error as PERMANENT or TRANSIENT.
 * Unknown errors default to TRANSIENT so they are safely retried up to MAX_RETRIES.
 * @param {Error|string} err
 * @return {string} ERROR_CLASS.PERMANENT | ERROR_CLASS.TRANSIENT
 */
function classifySendError(err) {
  var msg = err && err.message ? err.message : String(err || '');

  for (var i = 0; i < PERMANENT_ERROR_PATTERNS.length; i++) {
    if (PERMANENT_ERROR_PATTERNS[i].test(msg)) {
      return ERROR_CLASS.PERMANENT;
    }
  }

  for (var j = 0; j < TRANSIENT_ERROR_PATTERNS.length; j++) {
    if (TRANSIENT_ERROR_PATTERNS[j].test(msg)) {
      return ERROR_CLASS.TRANSIENT;
    }
  }

  return ERROR_CLASS.TRANSIENT;
}

/**
 * Calculates exponential backoff timestamp:
 * Attempt 1 -> baseMinutes (15m), Attempt 2 -> base*4 (1h), Attempt 3 -> base*16 (4h).
 * @param {number} retryCount - 1-based attempt number
 * @param {number} baseMinutes
 * @param {number=} nowMs
 * @return {string} ISO timestamp
 */
function calculateNextRetryAt(retryCount, baseMinutes, nowMs) {
  var base = Math.max(1, parseInt(baseMinutes, 10) || 15);
  var attempt = Math.max(1, parseInt(retryCount, 10) || 1);
  var delayMinutes = Math.min(MAX_BACKOFF_MINUTES, base * Math.pow(4, attempt - 1));
  var refMs = nowMs !== undefined ? nowMs : Date.now();
  return new Date(refMs + delayMinutes * 60 * 1000).toISOString();
}

/**
 * Sends an administrator alert email when a queue entry enters DEAD_LETTER.
 * Never throws if alerting itself fails.
 * @param {Object<string, *>} queueData
 * @param {string} errorMessage
 * @param {string} classification
 * @param {Object<string, *>} config
 * @return {{ alerted: boolean, reason?: string }}
 */
function sendAdminDeadLetterAlert(queueData, errorMessage, classification, config) {
  var adminEmail = String(config.ADMIN_ALERT_EMAIL || '').trim();
  if (!adminEmail || !EMAIL_REGEX.test(adminEmail)) {
    return { alerted: false, reason: 'ADMIN_ALERT_EMAIL not configured' };
  }

  var subject =
    '[Security Ops DEAD_LETTER] Failed ' +
    (queueData.notification_type || '') +
    ' Digest (' +
    (queueData.queue_id || '') +
    ')';

  var sheetUrl = '';
  try {
    sheetUrl = getActiveSpreadsheetOrThrow().getUrl();
  } catch (e) {
    sheetUrl = '';
  }

  var body = [
    'A security digest email was moved to DEAD_LETTER and requires administrator attention.',
    '',
    'Queue ID: ' + (queueData.queue_id || ''),
    'Batch ID: ' + (queueData.batch_id || ''),
    'Notification Type: ' + (queueData.notification_type || ''),
    'Recipient (To): ' + (queueData.recipient_email || ''),
    'Finding Count: ' + (queueData.finding_count || 0),
    'SL Nos: ' + (queueData.sl_nos || ''),
    'Retry Count: ' + (queueData.retry_count || 0),
    'Error Classification: ' + classification,
    'Last Error: ' + errorMessage,
    sheetUrl ? 'Spreadsheet: ' + sheetUrl : '',
  ]
    .filter(Boolean)
    .join('\n');

  try {
    if (MailApp.getRemainingDailyQuota() < 1) {
      return { alerted: false, reason: 'QUOTA_EXHAUSTED' };
    }
    MailApp.sendEmail({
      to: adminEmail,
      subject: subject,
      body: body,
    });
    return { alerted: true };
  } catch (alertErr) {
    console.error('Failed to send admin dead-letter alert: ' + alertErr.message);
    return { alerted: false, reason: alertErr.message };
  }
}

/**
 * Shared failure handler invoked by Queue.gs when a digest send fails.
 * Classifies errors, schedules exponential backoff retries, or dead-letters & alerts admin.
 * @param {{ rowNumber: number, data: Object<string, *> }} entry
 * @param {Array<{ rowNumber: number, data: Object<string, *> }>} linkedRows
 * @param {Error|string} err
 * @param {Object<string, *>} config
 * @return {string} QUEUE_STATUS.RETRY | QUEUE_STATUS.DEAD_LETTER
 */
function handleQueueSendFailure(entry, linkedRows, err, config) {
  var message = err && err.message ? err.message : String(err || 'Unknown send error');
  var classification = classifySendError(err);
  var nextRetryCount = (parseInt(entry.data.retry_count, 10) || 0) + 1;
  var isDeadLetter =
    classification === ERROR_CLASS.PERMANENT || nextRetryCount > config.MAX_RETRIES;

  var nextQueueStatus = isDeadLetter ? QUEUE_STATUS.DEAD_LETTER : QUEUE_STATUS.RETRY;
  var nextRetryAt = isDeadLetter
    ? ''
    : calculateNextRetryAt(nextRetryCount, config.BACKOFF_BASE_MINUTES);

  updateRowFields(SHEET_NAMES.EMAIL_QUEUE, entry.rowNumber, {
    status: nextQueueStatus,
    retry_count: nextRetryCount,
    next_retry_at: nextRetryAt,
    last_error: message,
    processing_started_at: '',
  });

  var findingStatus = isDeadLetter ? DISPATCH_STATUS.FAILED : DISPATCH_STATUS.RETRY;
  updateLinkedFindingsStatus(linkedRows, findingStatus);

  if (isDeadLetter) {
    var alertPayload = Object.assign({}, entry.data, { retry_count: nextRetryCount });
    sendAdminDeadLetterAlert(alertPayload, message, classification, config);
  }

  return nextQueueStatus;
}

/**
 * Recovers stale Email_Queue entries stuck in PROCESSING beyond STALE_PROCESSING_MINUTES.
 * Treats stale PROCESSING entries as counted failures (RETRY with backoff or DEAD_LETTER + alert).
 * @param {Object=} options - { nowMs?: number }
 * @return {{ scanned: number, retried: number, deadLettered: number }}
 */
function recoverStaleProcessingEntries(options) {
  var opts = options || {};
  return withScriptLock(function () {
    var config = getConfig();
    var nowMs = opts.nowMs !== undefined ? opts.nowMs : Date.now();
    var staleThresholdMs = config.STALE_PROCESSING_MINUTES * 60 * 1000;

    var queueRows = readRowsAsObjects(SHEET_NAMES.EMAIL_QUEUE);
    var staleEntries = [];

    for (var i = 0; i < queueRows.length; i++) {
      var d = queueRows[i].data;
      if (d.status !== QUEUE_STATUS.PROCESSING) {
        continue;
      }
      var startedMs = new Date(d.processing_started_at).getTime();
      if (isNaN(startedMs) || nowMs - startedMs >= staleThresholdMs) {
        staleEntries.push({ entry: queueRows[i], startedMs: startedMs });
      }
    }

    var summary = {
      scanned: staleEntries.length,
      retried: 0,
      deadLettered: 0,
    };

    if (staleEntries.length === 0) {
      return summary;
    }

    var findingRows = readRowsAsObjects(SHEET_NAMES.FINDINGS);

    for (var s = 0; s < staleEntries.length; s++) {
      var entry = staleEntries[s].entry;
      var qData = entry.data;
      var linkedRows = findLinkedFindings(findingRows, qData.queue_id);

      var staleErr = new Error(
        'Stale PROCESSING recovery after ' +
          config.STALE_PROCESSING_MINUTES +
          'm (ambiguous send outcome; verify before manual resend if dead-lettered).'
      );
      var outcome = handleQueueSendFailure(entry, linkedRows, staleErr, config);
      if (outcome === QUEUE_STATUS.DEAD_LETTER) {
        summary.deadLettered++;
      } else {
        summary.retried++;
      }
    }

    return summary;
  });
}

/**
 * Periodic retry sweeper entry point:
 * 1. Recovers any stale PROCESSING entries.
 * 2. Processes eligible QUEUED and due RETRY entries via the shared Queue Worker.
 * @param {Object=} options - { nowMs?: number, chunkSize?: number }
 * @return {{ recovery: Object, queueResult: Object }}
 */
function runRetrySweeper(options) {
  var recovery = recoverStaleProcessingEntries(options);
  var queueResult = processEmailQueue(options);
  return {
    recovery: recovery,
    queueResult: queueResult,
  };
}
