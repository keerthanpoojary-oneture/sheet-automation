/**
 * Queue.gs
 * Shared Persistent Queue Worker for INSTANT and MONTHLY digests.
 * Uses LockService, quota guards, execution-time deadline, continuation triggers,
 * and Dispatch_Log auditing.
 * Compatible with Google Apps Script V8 runtime.
 */

var MAX_WORKER_EXECUTION_MS = 270000; // 4.5 minutes (safe margin under 6-min Apps Script limit)
var CONTINUATION_DELAY_MS = 60000;    // 1 minute

/**
 * Returns queue rows eligible for processing right now (QUEUED, or RETRY whose next_retry_at <= nowMs).
 * Does not pick up PROCESSING, SENT, or DEAD_LETTER rows.
 * @param {Array<{ rowNumber: number, data: Object<string, *> }>} queueRows
 * @param {number} nowMs
 * @return {Array<{ rowNumber: number, data: Object<string, *> }>}
 */
function findEligibleQueueEntries(queueRows, nowMs) {
  var eligible = [];
  for (var i = 0; i < queueRows.length; i++) {
    var d = queueRows[i].data;
    if (d.status === QUEUE_STATUS.QUEUED) {
      eligible.push(queueRows[i]);
      continue;
    }
    if (d.status === QUEUE_STATUS.RETRY) {
      if (!d.next_retry_at) {
        eligible.push(queueRows[i]);
        continue;
      }
      var dueMs = new Date(d.next_retry_at).getTime();
      if (!isNaN(dueMs) && dueMs <= nowMs) {
        eligible.push(queueRows[i]);
      }
    }
  }
  return eligible;
}

/**
 * Finds all Findings rows linked to a given queue_id.
 * @param {Array<{ rowNumber: number, data: Object<string, *> }>} findingRows
 * @param {string} queueId
 * @return {Array<{ rowNumber: number, data: Object<string, *> }>}
 */
function findLinkedFindings(findingRows, queueId) {
  var matched = [];
  for (var i = 0; i < findingRows.length; i++) {
    if (String(findingRows[i].data.queue_id || '') === String(queueId)) {
      matched.push(findingRows[i]);
    }
  }
  return matched;
}

/**
 * Updates dispatch_status (and sent_at when SENT) on all Findings rows linked to a queue_id.
 * @param {Array<{ rowNumber: number, data: Object<string, *> }>} linkedRows
 * @param {string} newStatus
 * @param {string=} sentAtIso
 */
function updateLinkedFindingsStatus(linkedRows, newStatus, sentAtIso) {
  if (!linkedRows || linkedRows.length === 0) {
    return;
  }
  var patches = [];
  for (var i = 0; i < linkedRows.length; i++) {
    var patch = { dispatch_status: newStatus };
    if (newStatus === DISPATCH_STATUS.SENT && sentAtIso) {
      patch.sent_at = sentAtIso;
    }
    patches.push({
      rowNumber: linkedRows[i].rowNumber,
      patch: patch,
    });
  }
  batchUpdateRows(SHEET_NAMES.FINDINGS, patches);
}

/**
 * Removes existing project triggers targeting a specific handler function.
 * Prevents duplicate continuation or scheduled triggers from accumulating.
 * @param {string} handlerName
 * @return {number} Number of deleted triggers
 */
function clearTriggersByHandler(handlerName) {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }
  return removed;
}

/**
 * Schedules a single one-off continuation trigger for queue resumption.
 * @param {number=} delayMs
 * @return {boolean}
 */
function scheduleQueueContinuationTrigger(delayMs) {
  var handlerName = 'runQueuedContinuation';
  clearTriggersByHandler(handlerName);
  ScriptApp.newTrigger(handlerName)
    .timeBased()
    .after(delayMs || CONTINUATION_DELAY_MS)
    .create();
  return true;
}

/**
 * Entry point invoked by a one-off continuation trigger.
 * Cleans up the one-off trigger and resumes queue processing.
 * @return {Object}
 */
function runQueuedContinuation() {
  clearTriggersByHandler('runQueuedContinuation');
  return processEmailQueue();
}

/**
 * Basic Phase 4 failure handler used when Phase 5 Retry.gs is not yet installed.
 * @param {{ rowNumber: number, data: Object<string, *> }} entry
 * @param {Array<{ rowNumber: number, data: Object<string, *> }>} linkedRows
 * @param {Error} err
 * @param {Object<string, *>} config
 * @return {string} Final status assigned (RETRY | DEAD_LETTER)
 */
function defaultHandleQueueSendFailure(entry, linkedRows, err, config) {
  var nextRetryCount = (parseInt(entry.data.retry_count, 10) || 0) + 1;
  var exhausted = nextRetryCount > config.MAX_RETRIES;
  var nextQueueStatus = exhausted ? QUEUE_STATUS.DEAD_LETTER : QUEUE_STATUS.RETRY;
  var nextFindingStatus = exhausted ? DISPATCH_STATUS.FAILED : DISPATCH_STATUS.RETRY;
  var message = err && err.message ? err.message : String(err);

  updateRowFields(SHEET_NAMES.EMAIL_QUEUE, entry.rowNumber, {
    status: nextQueueStatus,
    retry_count: nextRetryCount,
    last_error: message,
    processing_started_at: '',
  });
  updateLinkedFindingsStatus(linkedRows, nextFindingStatus);
  return nextQueueStatus;
}

/**
 * Processes all eligible QUEUED / due RETRY entries in Email_Queue under LockService.
 * @param {Object=} options - { maxExecutionMs?: number, chunkSize?: number, nowMs?: number }
 * @return {{ processed: number, sent: number, retried: number, deadLettered: number, stoppedReason: string, continuationScheduled: boolean, remainingEligible: number }}
 */
function processEmailQueue(options) {
  var opts = options || {};
  var startMs = Date.now();
  var maxExecMs = opts.maxExecutionMs || MAX_WORKER_EXECUTION_MS;

  return withScriptLock(function () {
    var config = getConfig();
    var chunkLimit = opts.chunkSize || config.CHUNK_SIZE;
    var nowMs = opts.nowMs || Date.now();

    var queueRows = readRowsAsObjects(SHEET_NAMES.EMAIL_QUEUE);
    var eligible = findEligibleQueueEntries(queueRows, nowMs);

    var summary = {
      processed: 0,
      sent: 0,
      retried: 0,
      deadLettered: 0,
      stoppedReason: 'COMPLETED',
      continuationScheduled: false,
      remainingEligible: eligible.length,
    };

    if (eligible.length === 0) {
      return summary;
    }

    var findingRows = readRowsAsObjects(SHEET_NAMES.FINDINGS);

    for (var i = 0; i < eligible.length; i++) {
      var elapsed = Date.now() - startMs;
      if (elapsed >= maxExecMs) {
        summary.stoppedReason = 'TIME_LIMIT';
        break;
      }
      if (summary.processed >= chunkLimit) {
        summary.stoppedReason = 'CHUNK_LIMIT';
        break;
      }

      var entry = eligible[i];
      var d = entry.data;
      var toEmail = String(d.recipient_email || '').trim();

      // Check daily quota BEFORE claiming or sending so unsent items stay intact on exhaustion.
      var remainingQuota = MailApp.getRemainingDailyQuota();
      if (remainingQuota < 1) {
        summary.stoppedReason = 'QUOTA_EXHAUSTED';
        break;
      }

      // Claim entry atomically in Email_Queue before generating/sending email.
      var claimIso = new Date().toISOString();
      updateRowFields(SHEET_NAMES.EMAIL_QUEUE, entry.rowNumber, {
        status: QUEUE_STATUS.PROCESSING,
        processing_started_at: claimIso,
      });

      var linkedRows = findLinkedFindings(findingRows, d.queue_id);
      var linkedData = [];
      for (var lf = 0; lf < linkedRows.length; lf++) {
        linkedData.push(linkedRows[lf].data);
      }

      try {
        if (!toEmail || !EMAIL_REGEX.test(toEmail)) {
          throw new Error('Permanent error: Invalid recipient_email "' + toEmail + '".');
        }
        if (linkedData.length === 0) {
          throw new Error('Permanent error: No linked findings found for queue_id "' + d.queue_id + '".');
        }

        var personalSheetUrl = syncOwnerPersonalSpreadsheet(toEmail, linkedData);
        var emailPayload = buildDigestEmail(d, linkedData, personalSheetUrl);

        MailApp.sendEmail({
          to: toEmail,
          subject: emailPayload.subject,
          body: emailPayload.textBody,
          htmlBody: emailPayload.htmlBody,
        });

        // Only mark SENT after MailApp.sendEmail returns without throwing.
        var sentIso = new Date().toISOString();
        updateRowFields(SHEET_NAMES.EMAIL_QUEUE, entry.rowNumber, {
          status: QUEUE_STATUS.SENT,
          sent_at: sentIso,
          last_error: '',
          processing_started_at: '',
        });

        updateLinkedFindingsStatus(linkedRows, DISPATCH_STATUS.SENT, sentIso);

        summary.sent++;
      } catch (err) {
        var finalStatus = typeof handleQueueSendFailure === 'function'
          ? handleQueueSendFailure(entry, linkedRows, err, config)
          : defaultHandleQueueSendFailure(entry, linkedRows, err, config);

        if (finalStatus === QUEUE_STATUS.DEAD_LETTER) {
          summary.deadLettered++;
        } else {
          summary.retried++;
        }
      }

      summary.processed++;
      summary.remainingEligible = eligible.length - (i + 1);
    }

    if (
      (summary.stoppedReason === 'TIME_LIMIT' || summary.stoppedReason === 'CHUNK_LIMIT') &&
      summary.remainingEligible > 0
    ) {
      summary.continuationScheduled = scheduleQueueContinuationTrigger();
    }

    return summary;
  });
}
