/**
 * Ingest.gs
 * Phase 2: OCSF JSON Parsing, Validation, Deduplication, Owner Resolution,
 * and Post-Ingestion Instant Dispatch Hook.
 * Compatible with Google Apps Script V8 runtime.
 */

var MAX_CELL_CHARS = 45000; // Safe margin below Google Sheets' 50,000-char cell limit

/**
 * Truncates a value safely so it never exceeds Google Sheets cell size limits.
 * @param {*} value
 * @return {string}
 */
function sanitizeCellText(value) {
  var str = String(value === null || value === undefined ? '' : value);
  if (str.length <= MAX_CELL_CHARS) {
    return str;
  }
  return str.substring(0, MAX_CELL_CHARS - 15) + '... [truncated]';
}

/**
 * Parses and normalizes OCSF input (JSON string, array of records, envelope object,
 * or single finding object) into a non-empty array of finding objects.
 * @param {string|Array<Object>|Object} input
 * @return {Array<Object>}
 */
function parseOcsfInput(input) {
  var parsed = input;
  if (typeof input === 'string') {
    var trimmed = input.trim();
    if (!trimmed) {
      throw new Error('OCSF input JSON is empty.');
    }
    try {
      parsed = JSON.parse(trimmed);
    } catch (err) {
      throw new Error('Invalid OCSF JSON: ' + err.message);
    }
  }

  var records;
  if (Array.isArray(parsed)) {
    records = parsed;
  } else if (parsed && typeof parsed === 'object') {
    if (Array.isArray(parsed.findings)) {
      records = parsed.findings;
    } else if (Array.isArray(parsed.records)) {
      records = parsed.records;
    } else if (Array.isArray(parsed.items)) {
      records = parsed.items;
    } else {
      records = [parsed];
    }
  } else {
    throw new Error('OCSF input must be a JSON array or finding object.');
  }

  if (records.length === 0) {
    throw new Error('OCSF JSON contains 0 finding records.');
  }

  for (var i = 0; i < records.length; i++) {
    if (!records[i] || typeof records[i] !== 'object' || Array.isArray(records[i])) {
      throw new Error('Invalid OCSF record at index ' + i + ': expected a JSON object.');
    }
  }

  return records;
}

/**
 * Deduplicates an ordered list of email entries using a caller-supplied extractor.
 * @param {Array<*>} entries
 * @param {function(*): *} getEmail
 * @return {string[]}
 */
function deduplicateValidEmails(entries, getEmail) {
  if (!Array.isArray(entries) || entries.length === 0) {
    return [];
  }
  var seen = {};
  var out = [];
  for (var i = 0; i < entries.length; i++) {
    var raw = getEmail(entries[i]);
    var email = String(raw === null || raw === undefined ? '' : raw).trim().toLowerCase();
    if (!email || !EMAIL_REGEX.test(email) || seen[email]) {
      continue;
    }
    seen[email] = true;
    out.push(email);
  }
  return out;
}

/**
 * Extracts valid emails sorted by latest timestamp descending (so newest actor is To,
 * remaining distinct actors are CC). Ties and missing timestamps preserve original order.
 * @param {Array<Object>} entries
 * @param {string} timestampField
 * @return {string[]}
 */
function extractEmailsLatestFirst(entries, timestampField) {
  if (!Array.isArray(entries) || entries.length === 0) {
    return [];
  }
  var indexed = [];
  for (var i = 0; i < entries.length; i++) {
    var item = entries[i];
    if (!item || typeof item !== 'object') {
      continue;
    }
    var rawTime = item[timestampField];
    var ts = rawTime ? Date.parse(String(rawTime)) : NaN;
    indexed.push({
      item: item,
      ts: isNaN(ts) ? -Infinity : ts,
      index: i,
    });
  }

  indexed.sort(function (a, b) {
    if (a.ts !== b.ts) {
      return b.ts - a.ts;
    }
    return a.index - b.index;
  });

  return deduplicateValidEmails(indexed, function (wrap) {
    return wrap.item.email;
  });
}

/**
 * Resolves the primary owner email (To only) from an OCSF finding in strict precedence:
 * 1. created_by[].email (latest event_time_utc)
 * 2. assignment.suggested_owner_team[].email (first entry)
 * 3. assignment.modified_by[].email (latest timestamp)
 * 4. created_by[].likely_owner.email (first entry)
 * @param {Object} record
 * @return {{ ownerEmails: string, ownerSource: string }}
 */
function resolveOcsfOwners(record) {
  var assignment = (record && record.assignment && typeof record.assignment === 'object')
    ? record.assignment
    : {};
  var createdBy = Array.isArray(record && record.created_by) ? record.created_by : [];

  var createdEmails = extractEmailsLatestFirst(createdBy, 'event_time_utc');
  if (createdEmails.length > 0) {
    return {
      ownerEmails: createdEmails[0],
      ownerSource: 'created_by',
    };
  }

  var teamEmails = deduplicateValidEmails(assignment.suggested_owner_team, function (m) {
    return m && m.email;
  });
  if (teamEmails.length > 0) {
    return {
      ownerEmails: teamEmails[0],
      ownerSource: 'suggested_owner_team',
    };
  }

  var modifiedEmails = extractEmailsLatestFirst(assignment.modified_by, 'last');
  if (modifiedEmails.length > 0) {
    return {
      ownerEmails: modifiedEmails[0],
      ownerSource: 'modified_by',
    };
  }

  var likelyEmails = deduplicateValidEmails(createdBy, function (c) {
    return c && c.likely_owner && c.likely_owner.email;
  });
  if (likelyEmails.length > 0) {
    return {
      ownerEmails: likelyEmails[0],
      ownerSource: 'likely_owner',
    };
  }

  return {
    ownerEmails: '',
    ownerSource: 'unresolved',
  };
}

/**
 * Extracts the unique finding identifier from an OCSF finding.
 * @param {Object} record
 * @return {string}
 */
function extractFindingUid(record) {
  var uid = record && record.finding_info && record.finding_info.uid
    ? record.finding_info.uid
    : (record && record.uid ? record.uid : '');
  return String(uid === null || uid === undefined ? '' : uid).trim();
}

/**
 * Flattens one normalized OCSF finding into the Findings tab row schema.
 * Always assigns sl_no sequentially from nextSlNo (maxSlNo + 1 in Findings).
 * @param {Object} record
 * @param {number} nextSlNo
 * @return {Object<string, *>}
 */
function flattenOcsfFinding(record, nextSlNo) {
  var findingUid = extractFindingUid(record);
  var assignment = (record.assignment && typeof record.assignment === 'object') ? record.assignment : {};
  var findingInfo = (record.finding_info && typeof record.finding_info === 'object') ? record.finding_info : {};
  var firstResource = Array.isArray(record.resources) && record.resources.length > 0 && record.resources[0]
    ? record.resources[0]
    : {};
  var resourceGroup = (firstResource.group && typeof firstResource.group === 'object') ? firstResource.group : {};
  var cloudAccount = (record.cloud && record.cloud.account && typeof record.cloud.account === 'object')
    ? record.cloud.account
    : {};
  var remediation = (record.remediation && typeof record.remediation === 'object') ? record.remediation : {};

  var owners = resolveOcsfOwners(record);

  return {
    sl_no: nextSlNo,
    finding_uid: findingUid,
    project: sanitizeCellText(assignment.project || cloudAccount.name || 'Unassigned'),
    service: sanitizeCellText(assignment.service || resourceGroup.name || firstResource.type || 'Unknown'),
    resource_id: sanitizeCellText(assignment.resource_id || firstResource.name || firstResource.uid || ''),
    resource_arn: sanitizeCellText(assignment.resource_arn || firstResource.uid || ''),
    severity: sanitizeCellText(record.severity || ''),
    status_code: sanitizeCellText(record.status_code || ''),
    title: sanitizeCellText(findingInfo.title || record.message || ''),
    recommended_solution: sanitizeCellText(record.recommended_solution || remediation.desc || ''),
    owner_emails: owners.ownerEmails,
    owner_source: owners.ownerSource,
    dispatch_status: DISPATCH_STATUS.PENDING,
    queue_id: '',
    sent_at: '',
  };
}

/**
 * Builds a canonical content signature for a flattened finding row (excluding sl_no and dispatch metadata)
 * so only completely identical rows are skipped as duplicates.
 * @param {Object<string, *>} row
 * @return {string}
 */
function buildFindingContentSignature(row) {
  var fields = [
    row.finding_uid,
    row.project,
    row.service,
    row.resource_id,
    row.resource_arn,
    row.severity,
    row.status_code,
    row.title,
    row.recommended_solution,
    row.owner_emails,
    row.owner_source,
  ];
  return JSON.stringify(fields.map(function (v) {
    return String(v === null || v === undefined ? '' : v).trim();
  }));
}

/**
 * Ingests OCSF JSON idempotently into Findings (deduplicating on full normalized row content)
 * and directly runs instant dispatch for the newly inserted batch when INSTANT_ENABLED is TRUE.
 * @param {string|Array<Object>|Object} jsonInput
 * @return {Object}
 */
function ingestOcsfJson(jsonInput) {
  var records = parseOcsfInput(jsonInput);

  var ingestOutcome = withScriptLock(function () {
    var config = getConfig();
    var existingRows = readRowsAsObjects(SHEET_NAMES.FINDINGS);
    var seenSignatures = {};
    var maxSlNo = 0;

    for (var i = 0; i < existingRows.length; i++) {
      var d = existingRows[i].data;
      seenSignatures[buildFindingContentSignature(d)] = true;
      var num = parseInt(d.sl_no, 10);
      if (!isNaN(num) && num > maxSlNo) {
        maxSlNo = num;
      }
    }

    var newRows = [];
    var insertedUids = [];
    var skippedDuplicates = 0;
    var invalidCount = 0;
    var unresolvedOwners = 0;

    for (var r = 0; r < records.length; r++) {
      var rec = records[r];
      var uidVal = extractFindingUid(rec);
      if (!uidVal) {
        invalidCount++;
        continue;
      }

      var flattened = flattenOcsfFinding(rec, maxSlNo + 1);
      var signature = buildFindingContentSignature(flattened);
      if (seenSignatures[signature]) {
        skippedDuplicates++;
        continue;
      }

      seenSignatures[signature] = true;
      maxSlNo++;
      if (!flattened.owner_emails) {
        unresolvedOwners++;
      }
      newRows.push(flattened);
      insertedUids.push(uidVal);
    }

    if (newRows.length > 0) {
      appendObjects(SHEET_NAMES.FINDINGS, newRows);
    }

    return {
      instantEnabled: config.INSTANT_ENABLED,
      totalInput: records.length,
      inserted: newRows.length,
      skippedDuplicates: skippedDuplicates,
      invalidCount: invalidCount,
      unresolvedOwners: unresolvedOwners,
      insertedUids: insertedUids,
    };
  });

  var instantDispatch = null;
  if (ingestOutcome.instantEnabled && ingestOutcome.insertedUids.length > 0) {
    instantDispatch = runInstantPipeline({ findingUids: ingestOutcome.insertedUids });
  }

  return {
    totalInput: ingestOutcome.totalInput,
    inserted: ingestOutcome.inserted,
    skippedDuplicates: ingestOutcome.skippedDuplicates,
    invalidCount: ingestOutcome.invalidCount,
    unresolvedOwners: ingestOutcome.unresolvedOwners,
    instantTriggered: Boolean(instantDispatch),
    instantDispatch: instantDispatch,
  };
}
