/**
 * Digest.gs
 * Phase 3: Digest Generation, Exact (To, CC) Grouping, Enqueue Engine,
 * and Shared HTML Digest Email Builder.
 * Compatible with Google Apps Script V8 runtime.
 */

var BATCH_PREFIX_BY_MODE = Object.freeze({
  INSTANT: 'BATCH-INST',
  MONTHLY: 'BATCH-MON',
  MANUAL: 'BATCH-MAN',
});

/**
 * Generates a unique batch ID for an instant, monthly, or manual digest run.
 * @param {string} notificationType - INSTANT | MONTHLY | MANUAL
 * @return {string}
 */
function generateBatchId(notificationType) {
  var prefix = BATCH_PREFIX_BY_MODE[notificationType] || 'BATCH-GEN';
  var stamp = formatCompactTimestamp(new Date());
  var rand = Math.random().toString(36).substring(2, 6).toUpperCase();
  return prefix + '-' + stamp + '-' + rand;
}

/**
 * Generates a unique queue ID within a batch.
 * @param {string} batchId
 * @param {number} seq
 * @return {string}
 */
function generateQueueId(batchId, seq) {
  var padded = String(seq);
  while (padded.length < 3) {
    padded = '0' + padded;
  }
  return 'Q-' + batchId + '-' + padded;
}

/**
 * Formats a Date as YYYYMMDD-HHMMSS in UTC.
 * @param {Date} d
 * @return {string}
 */
function formatCompactTimestamp(d) {
  function pad2(n) {
    return n < 10 ? '0' + n : String(n);
  }
  return (
    d.getUTCFullYear() +
    pad2(d.getUTCMonth() + 1) +
    pad2(d.getUTCDate()) +
    '-' +
    pad2(d.getUTCHours()) +
    pad2(d.getUTCMinutes()) +
    pad2(d.getUTCSeconds())
  );
}

/**
 * Parses an owner_emails string and returns the primary To recipient (1st valid email).
 * @param {string} rawOwnerEmails
 * @return {{ valid: boolean, to: string }}
 */
function resolvePrimaryRecipient(rawOwnerEmails) {
  var raw = String(rawOwnerEmails === null || rawOwnerEmails === undefined ? '' : rawOwnerEmails);
  var parts = raw.split(/[;,]+/);

  for (var i = 0; i < parts.length; i++) {
    var candidate = parts[i].trim().toLowerCase();
    if (candidate && EMAIL_REGEX.test(candidate)) {
      return { valid: true, to: candidate };
    }
  }

  return { valid: false, to: '' };
}

/**
 * Groups eligible finding rows by recipient_email (To only) and writes
 * one Email_Queue entry per recipient, updating Findings to QUEUED.
 * @param {string} notificationType
 * @param {Array<{ rowNumber: number, data: Object<string, *> }>} eligibleRows
 * @return {{ batchId: string, queuedCount: number, findingCount: number, skippedNoOwner: Array<*>, queueIds: string[] }}
 */
function enqueueGroupedDigest(notificationType, eligibleRows) {
  if (!eligibleRows || eligibleRows.length === 0) {
    return {
      batchId: '',
      queuedCount: 0,
      findingCount: 0,
      skippedNoOwner: [],
      queueIds: [],
    };
  }

  var nowIso = new Date().toISOString();
  var batchId = generateBatchId(notificationType);
  var groupsByTo = {};
  var groupOrder = [];
  var skippedNoOwner = [];

  for (var i = 0; i < eligibleRows.length; i++) {
    var rowObj = eligibleRows[i];
    var resolved = resolvePrimaryRecipient(rowObj.data.owner_emails);
    if (!resolved.valid) {
      skippedNoOwner.push({
        rowNumber: rowObj.rowNumber,
        sl_no: rowObj.data.sl_no,
        finding_uid: rowObj.data.finding_uid,
      });
      continue;
    }

    if (!groupsByTo[resolved.to]) {
      groupsByTo[resolved.to] = {
        to: resolved.to,
        rows: [],
      };
      groupOrder.push(resolved.to);
    }
    groupsByTo[resolved.to].rows.push(rowObj);
  }

  if (groupOrder.length === 0) {
    return {
      batchId: batchId,
      queuedCount: 0,
      findingCount: 0,
      skippedNoOwner: skippedNoOwner,
      queueIds: [],
    };
  }

  var queueEntries = [];
  var findingPatches = [];
  var queueIds = [];
  var totalFindingsQueued = 0;

  for (var g = 0; g < groupOrder.length; g++) {
    var group = groupsByTo[groupOrder[g]];
    var queueId = generateQueueId(batchId, g + 1);
    queueIds.push(queueId);

    var slRefs = [];
    for (var r = 0; r < group.rows.length; r++) {
      var item = group.rows[r];
      var ref = item.data.sl_no !== '' && item.data.sl_no !== undefined && item.data.sl_no !== null
        ? String(item.data.sl_no)
        : String(item.data.finding_uid || item.rowNumber);
      slRefs.push(ref);

      findingPatches.push({
        rowNumber: item.rowNumber,
        patch: {
          dispatch_status: DISPATCH_STATUS.QUEUED,
          queue_id: queueId,
        },
      });
      totalFindingsQueued++;
    }

    queueEntries.push({
      queue_id: queueId,
      batch_id: batchId,
      notification_type: notificationType,
      recipient_email: group.to,
      trigger_mode: notificationType,
      sl_nos: slRefs.join(', '),
      finding_count: group.rows.length,
      status: QUEUE_STATUS.QUEUED,
      retry_count: 0,
      next_retry_at: '',
      last_error: '',
      created_at: nowIso,
      sent_at: '',
      processing_started_at: '',
    });
  }

  // Write queue entries first, then update Findings states so queue_id references exist.
  appendObjects(SHEET_NAMES.EMAIL_QUEUE, queueEntries);
  batchUpdateRows(SHEET_NAMES.FINDINGS, findingPatches);

  return {
    batchId: batchId,
    queuedCount: queueEntries.length,
    findingCount: totalFindingsQueued,
    skippedNoOwner: skippedNoOwner,
    queueIds: queueIds,
  };
}

/**
 * Filters Findings rows eligible for dispatch (dispatch_status === PENDING and no queue_id).
 * Optional options.findingUids restricts selection to a specific ingestion batch.
 * @param {Array<{ rowNumber: number, data: Object<string, *> }>} rows
 * @param {Object=} options - { findingUids?: string[] }
 * @return {Array<{ rowNumber: number, data: Object<string, *> }>}
 */
function filterEligibleFindings(rows, options) {
  var uidFilter = null;
  if (options && Array.isArray(options.findingUids) && options.findingUids.length > 0) {
    uidFilter = {};
    for (var u = 0; u < options.findingUids.length; u++) {
      uidFilter[String(options.findingUids[u])] = true;
    }
  }

  var eligible = [];
  for (var i = 0; i < rows.length; i++) {
    var d = rows[i].data;
    if (d.dispatch_status !== DISPATCH_STATUS.PENDING) {
      continue;
    }
    if (d.queue_id) {
      continue;
    }
    if (uidFilter && !uidFilter[String(d.finding_uid)]) {
      continue;
    }
    eligible.push(rows[i]);
  }
  return eligible;
}

/**
 * Executes a callback while holding the script lock to prevent duplicate queue creation.
 * @param {function(): *} fn
 * @return {*}
 */
function withScriptLock(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    throw new Error('Could not acquire script lock within 30 seconds. Another digest job is running.');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Enqueues all eligible PENDING findings for the given notification mode.
 * INSTANT respects Config.INSTANT_ENABLED; MONTHLY respects Config.MONTHLY_ENABLED;
 * MANUAL always runs on all currently PENDING findings regardless of INSTANT_ENABLED.
 * @param {string} notificationType - INSTANT | MONTHLY | MANUAL
 * @param {Object=} options - { findingUids?: string[] }
 * @return {Object}
 */
function enqueuePendingDigest(notificationType, options) {
  return withScriptLock(function () {
    var config = getConfig();
    if (notificationType === NOTIFICATION_TYPE.INSTANT && !config.INSTANT_ENABLED) {
      return {
        skipped: true,
        reason: 'INSTANT_ENABLED is FALSE',
        batchId: '',
        queuedCount: 0,
        findingCount: 0,
        skippedNoOwner: [],
        queueIds: [],
      };
    }
    if (notificationType === NOTIFICATION_TYPE.MONTHLY && !config.MONTHLY_ENABLED) {
      return {
        skipped: true,
        reason: 'MONTHLY_ENABLED is FALSE',
        batchId: '',
        queuedCount: 0,
        findingCount: 0,
        skippedNoOwner: [],
        queueIds: [],
      };
    }

    var allFindings = readRowsAsObjects(SHEET_NAMES.FINDINGS);
    var eligible = filterEligibleFindings(allFindings, options);
    var result = enqueueGroupedDigest(notificationType, eligible);
    result.skipped = false;
    return result;
  });
}

/**
 * Enqueues instant digests for eligible PENDING findings when INSTANT_ENABLED is TRUE.
 * @param {Object=} options - { findingUids?: string[] }
 * @return {Object}
 */
function enqueueInstantDigest(options) {
  return enqueuePendingDigest(NOTIFICATION_TYPE.INSTANT, options);
}

/**
 * Enqueues monthly digests for all remaining PENDING findings.
 * @return {Object}
 */
function enqueueMonthlyDigest() {
  return enqueuePendingDigest(NOTIFICATION_TYPE.MONTHLY);
}

/**
 * Enqueues manual digests for all currently PENDING findings (ignores INSTANT_ENABLED).
 * @return {Object}
 */
function enqueueManualDigest() {
  return enqueuePendingDigest(NOTIFICATION_TYPE.MANUAL);
}

/**
 * Escapes HTML special characters so finding titles/solutions render safely.
 * @param {*} str
 * @return {string}
 */
function escapeHtml(str) {
  return String(str === null || str === undefined ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * Converts newlines in plain text remediation instructions to <br> after escaping.
 * @param {*} text
 * @return {string}
 */
function formatMultilineHtml(text) {
  return escapeHtml(text).replace(/\r?\n/g, '<br>');
}

/**
 * Computes summary counts and groups findings by Project -> Service.
 * @param {Array<Object<string, *>>} findings
 * @return {{ total: number, severityCounts: Object<string, number>, projectTree: Object<string, Object<string, Array<Object>>>, projectCount: number, serviceCount: number }}
 */
function summarizeFindingsForDigest(findings) {
  var severityCounts = {};
  var projectTree = {};
  var serviceSet = {};

  for (var i = 0; i < findings.length; i++) {
    var f = findings[i];
    var sev = String(f.severity || 'Unknown').trim();
    severityCounts[sev] = (severityCounts[sev] || 0) + 1;

    var project = String(f.project || 'Unassigned Project').trim();
    var service = String(f.service || 'Unknown Service').trim();
    serviceSet[project + '::' + service] = true;

    if (!projectTree[project]) {
      projectTree[project] = {};
    }
    if (!projectTree[project][service]) {
      projectTree[project][service] = [];
    }
    projectTree[project][service].push(f);
  }

  return {
    total: findings.length,
    severityCounts: severityCounts,
    projectTree: projectTree,
    projectCount: Object.keys(projectTree).length,
    serviceCount: Object.keys(serviceSet).length,
  };
}

/**
 * Builds the subject, plain-text fallback, and HTML body for a digest email.
 * Shared template for both INSTANT and MONTHLY notifications.
 * @param {Object<string, *>} queueEntry - Row data from Email_Queue
 * @param {Array<Object<string, *>>} findings - Finding data objects belonging to this queue entry
 * @param {string=} sheetUrl - Direct URL to the Google Spreadsheet
 * @return {{ subject: string, textBody: string, htmlBody: string }}
 */
function buildDigestEmail(queueEntry, findings, sheetUrl) {
  var mode = queueEntry.notification_type || NOTIFICATION_TYPE.MANUAL;
  var summary = summarizeFindingsForDigest(findings);
  var countLabel = summary.total + ' ' + (summary.total === 1 ? 'finding' : 'findings');

  var modeMeta = {
    INSTANT: {
      title: 'New Security Findings Notification',
      prefix: '[Security Alert] ',
      context: 'Real-time Security Alert',
      intro: 'The following newly ingested security findings require your attention.',
    },
    MONTHLY: {
      title: 'Monthly Security Findings Report',
      prefix: '[Monthly Security Report] ',
      context: 'Reporting Period: ' + formatReportingMonth(queueEntry.created_at),
      intro: 'Here is your consolidated monthly digest of pending security findings assigned to you.',
    },
    MANUAL: {
      title: 'Security Findings Report',
      prefix: '[Security Update] ',
      context: 'Security Findings Update',
      intro: 'Here is a consolidated digest of pending security findings assigned to you.',
    },
  };
  var meta = modeMeta[mode] || modeMeta.MANUAL;

  var title = meta.title;
  var subject = meta.prefix + title + ' (' + countLabel + ')';
  var contextLabel = meta.context;
  var introText = meta.intro;

  var resolvedUrl = sheetUrl || '';
  if (!resolvedUrl) {
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      if (ss) resolvedUrl = ss.getUrl();
    } catch (e) {
      resolvedUrl = '';
    }
  }

  var sevBadges = [];
  var sevKeys = Object.keys(summary.severityCounts).sort();
  for (var s = 0; s < sevKeys.length; s++) {
    sevBadges.push(
      '<span style="display:inline-block;margin-right:8px;padding:4px 10px;border-radius:12px;background:#f1f5f9;border:1px solid #cbd5e1;font-size:12px;font-weight:600;color:#0f172a;">' +
        escapeHtml(sevKeys[s]) + ': ' + summary.severityCounts[sevKeys[s]] +
      '</span>'
    );
  }

  var sectionsHtml = [];
  var textLines = [
    title,
    contextLabel,
    introText,
    'Summary: ' + summary.total + ' finding(s) across ' + summary.projectCount + ' project(s) and ' + summary.serviceCount + ' service(s).',
    '',
  ];

  var projects = Object.keys(summary.projectTree).sort();
  for (var p = 0; p < projects.length; p++) {
    var projectName = projects[p];
    var servicesMap = summary.projectTree[projectName];
    var serviceNames = Object.keys(servicesMap).sort();

    sectionsHtml.push(
      '<div style="margin-top:20px;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden;">' +
        '<div style="background:#1e293b;color:#ffffff;padding:10px 14px;font-size:14px;font-weight:600;">' +
          'Project: ' + escapeHtml(projectName) +
        '</div>'
    );
    textLines.push('=== Project: ' + projectName + ' ===');

    for (var sv = 0; sv < serviceNames.length; sv++) {
      var serviceName = serviceNames[sv];
      var items = servicesMap[serviceName];

      sectionsHtml.push(
        '<div style="padding:12px 14px;border-top:1px solid #e2e8f0;">' +
          '<div style="font-size:13px;font-weight:600;color:#334155;margin-bottom:8px;">' +
            'Service: ' + escapeHtml(serviceName) + ' (' + items.length + ')' +
          '</div>' +
          '<div style="overflow-x:auto;-webkit-overflow-scrolling:touch;">' +
          '<table style="width:100%;border-collapse:collapse;font-size:12px;">' +
            '<thead>' +
              '<tr style="background:#f8fafc;text-align:left;color:#475569;">' +
                '<th style="padding:6px 8px;border:1px solid #e2e8f0;">SL</th>' +
                '<th style="padding:6px 8px;border:1px solid #e2e8f0;">Resource</th>' +
                '<th style="padding:6px 8px;border:1px solid #e2e8f0;">Severity / Status</th>' +
                '<th style="padding:6px 8px;border:1px solid #e2e8f0;">Finding &amp; Recommended Solution</th>' +
              '</tr>' +
            '</thead>' +
            '<tbody>'
      );
      textLines.push('  Service: ' + serviceName + ' (' + items.length + ')');

      for (var k = 0; k < items.length; k++) {
        var f = items[k];
        var slDisplay = f.sl_no !== '' && f.sl_no !== undefined ? f.sl_no : '-';
        var statusCombined = [f.severity || '-', f.status_code || '-'].join(' / ');

        sectionsHtml.push(
          '<tr>' +
            '<td style="padding:8px;border:1px solid #e2e8f0;vertical-align:top;white-space:nowrap;">' + escapeHtml(slDisplay) + '</td>' +
            '<td style="padding:8px;border:1px solid #e2e8f0;vertical-align:top;">' +
              '<strong>' + escapeHtml(f.resource_id || '-') + '</strong>' +
              (f.resource_arn ? '<div style="color:#64748b;font-size:11px;word-break:break-all;margin-top:2px;">' + escapeHtml(f.resource_arn) + '</div>' : '') +
            '</td>' +
            '<td style="padding:8px;border:1px solid #e2e8f0;vertical-align:top;white-space:nowrap;">' + escapeHtml(statusCombined) + '</td>' +
            '<td style="padding:8px;border:1px solid #e2e8f0;vertical-align:top;">' +
              '<div style="font-weight:600;color:#0f172a;margin-bottom:4px;">' + escapeHtml(f.title || '-') + '</div>' +
              '<div style="color:#334155;line-height:1.4;">' + formatMultilineHtml(f.recommended_solution || 'No solution provided.') + '</div>' +
            '</td>' +
          '</tr>'
        );

        textLines.push(
          '    - [SL ' + slDisplay + '] ' + (f.resource_id || '-') + ' | ' + statusCombined + ' | ' + (f.title || '-')
        );
      }

      sectionsHtml.push('</tbody></table></div></div>');
    }

    sectionsHtml.push('</div>');
  }

  var sheetLinkHtml = resolvedUrl
    ? '<p style="margin-top:16px;"><a href="' + escapeHtml(resolvedUrl) + '" style="display:inline-block;padding:10px 16px;background:#2563eb;color:#ffffff;text-decoration:none;border-radius:6px;font-size:13px;font-weight:600;">Open Findings Spreadsheet</a></p>'
    : '';

  if (resolvedUrl) {
    textLines.push('', 'Open Spreadsheet: ' + resolvedUrl);
  }

  var htmlBody =
    '<div style="font-family:Arial,Helvetica,sans-serif;color:#0f172a;max-width:900px;margin:0 auto;padding:16px;">' +
      '<div style="border-bottom:2px solid #0f172a;padding-bottom:10px;margin-bottom:14px;">' +
        '<h2 style="margin:0 0 4px 0;font-size:18px;color:#0f172a;">' + escapeHtml(title) + '</h2>' +
        '<div style="font-size:12px;color:#475569;">' + escapeHtml(contextLabel) + '</div>' +
      '</div>' +
      '<p style="font-size:13px;line-height:1.5;color:#334155;">' + escapeHtml(introText) + '</p>' +
      '<div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:12px 14px;margin:12px 0;">' +
        '<div style="font-size:13px;margin-bottom:8px;">' +
          '<strong>Total Findings:</strong> ' + summary.total +
          ' &nbsp;|&nbsp; <strong>Projects:</strong> ' + summary.projectCount +
          ' &nbsp;|&nbsp; <strong>Services:</strong> ' + summary.serviceCount +
        '</div>' +
        '<div>' + sevBadges.join('') + '</div>' +
      '</div>' +
      sheetLinkHtml +
      sectionsHtml.join('') +
    '</div>';

  return {
    subject: subject,
    textBody: textLines.join('\n'),
    htmlBody: htmlBody,
  };
}

/**
 * Formats an ISO timestamp into YYYY-MM for monthly report labeling.
 * @param {string=} isoStr
 * @return {string}
 */
function formatReportingMonth(isoStr) {
  var d = isoStr ? new Date(isoStr) : new Date();
  if (isNaN(d.getTime())) {
    d = new Date();
  }
  var m = d.getUTCMonth() + 1;
  return d.getUTCFullYear() + '-' + (m < 10 ? '0' + m : String(m));
}
