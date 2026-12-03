/**
 * Triggers.gs
 * Phase 6: Direct Instant Pipeline, Monthly Scheduled Pipeline,
 * and Idempotent Time-Driven Trigger Management.
 * Compatible with Google Apps Script V8 runtime.
 */

var TRIGGER_HANDLERS = Object.freeze({
  MONTHLY: 'runMonthlyPipeline',
  RETRY_SWEEPER: 'runRetrySweeper',
  CONTINUATION: 'runQueuedContinuation',
});

var DEFAULT_MONTHLY_HOUR = 9;         // 9 AM in script timezone
var DEFAULT_SWEEPER_MINUTES = 15;     // Runs every 15 minutes

/**
 * Shared pipeline runner for INSTANT, MONTHLY, and MANUAL dispatch modes.
 * @param {string} notificationType
 * @param {Object=} options - { findingUids?: string[] }
 * @return {{ enqueueResult: Object, queueResult: Object|null }}
 */
function runDispatchPipeline(notificationType, options) {
  var enqueueResult = enqueuePendingDigest(notificationType, options);
  if (enqueueResult.skipped || enqueueResult.queuedCount === 0) {
    return {
      enqueueResult: enqueueResult,
      queueResult: null,
    };
  }
  var queueResult = processEmailQueue();
  return {
    enqueueResult: enqueueResult,
    queueResult: queueResult,
  };
}

/**
 * Direct post-ingestion Instant pipeline:
 * Enqueues INSTANT findings (when INSTANT_ENABLED is TRUE) and immediately runs the queue worker.
 * @param {Object=} options - { findingUids?: string[] }
 * @return {{ enqueueResult: Object, queueResult: Object|null }}
 */
function runInstantPipeline(options) {
  return runDispatchPipeline(NOTIFICATION_TYPE.INSTANT, options);
}

/**
 * Monthly scheduled pipeline:
 * Enqueues all remaining PENDING findings and runs the shared queue worker.
 * @return {{ enqueueResult: Object, queueResult: Object|null }}
 */
function runMonthlyPipeline() {
  return runDispatchPipeline(NOTIFICATION_TYPE.MONTHLY);
}

/**
 * Manual dispatch pipeline:
 * Enqueues and sends all currently PENDING findings regardless of INSTANT_ENABLED.
 * @return {{ enqueueResult: Object, queueResult: Object|null }}
 */
function runManualPipeline() {
  return runDispatchPipeline(NOTIFICATION_TYPE.MANUAL);
}

/**
 * Installs or refreshes the Monthly and Retry Sweeper time-driven triggers idempotently.
 * Always deletes existing managed triggers for those handlers first so duplicates never accumulate.
 * @return {{ monthlyDay: number, monthlyHour: number, sweeperEveryMinutes: number, removedDuplicates: number, activeTriggers: Array<Object> }}
 */
function installTriggers() {
  var config = getConfig();
  var removed = 0;

  removed += clearTriggersByHandler(TRIGGER_HANDLERS.MONTHLY);
  removed += clearTriggersByHandler(TRIGGER_HANDLERS.RETRY_SWEEPER);

  ScriptApp.newTrigger(TRIGGER_HANDLERS.MONTHLY)
    .timeBased()
    .onMonthDay(config.MONTHLY_DAY)
    .atHour(DEFAULT_MONTHLY_HOUR)
    .create();

  ScriptApp.newTrigger(TRIGGER_HANDLERS.RETRY_SWEEPER)
    .timeBased()
    .everyMinutes(DEFAULT_SWEEPER_MINUTES)
    .create();

  return {
    monthlyDay: config.MONTHLY_DAY,
    monthlyHour: DEFAULT_MONTHLY_HOUR,
    sweeperEveryMinutes: DEFAULT_SWEEPER_MINUTES,
    removedDuplicates: removed,
    activeTriggers: getInstalledTriggersSummary(),
  };
}

/**
 * Removes all triggers managed by this automation (monthly, retry sweeper, continuation).
 * @return {{ removedCount: number }}
 */
function removeAllManagedTriggers() {
  var removed = 0;
  var keys = Object.keys(TRIGGER_HANDLERS);
  for (var i = 0; i < keys.length; i++) {
    removed += clearTriggersByHandler(TRIGGER_HANDLERS[keys[i]]);
  }
  return { removedCount: removed };
}

/**
 * Returns a summary of currently installed project triggers.
 * @return {Array<{ handler: string, eventType: string, source: string }>}
 */
function getInstalledTriggersSummary() {
  var triggers = ScriptApp.getProjectTriggers();
  var list = [];
  for (var i = 0; i < triggers.length; i++) {
    var t = triggers[i];
    list.push({
      handler: t.getHandlerFunction(),
      eventType: typeof t.getEventType === 'function' ? String(t.getEventType()) : 'CLOCK',
      source: typeof t.getTriggerSource === 'function' ? String(t.getTriggerSource()) : 'CLOCK',
    });
  }
  return list;
}
