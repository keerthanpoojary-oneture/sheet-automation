/**
 * Constants.gs
 * Central definitions for sheet tabs, headers, status enums, and default config.
 * Compatible with Google Apps Script V8 runtime.
 */

var SHEET_NAMES = Object.freeze({
  FINDINGS: 'Findings',
  EMAIL_QUEUE: 'Email_Queue',
  CONFIG: 'Config',
  OWNER_SHEETS: 'Owner_Sheets',
});

var SHEET_HEADERS = Object.freeze({
  Findings: [
    'sl_no',
    'finding_uid',
    'project',
    'service',
    'resource_id',
    'resource_arn',
    'severity',
    'status_code',
    'title',
    'recommended_solution',
    'owner_emails',
    'owner_source',
    'dispatch_status',
    'queue_id',
    'sent_at',
  ],
  Email_Queue: [
    'queue_id',
    'batch_id',
    'notification_type',
    'recipient_email',
    'trigger_mode',
    'sl_nos',
    'finding_count',
    'status',
    'retry_count',
    'next_retry_at',
    'last_error',
    'created_at',
    'sent_at',
    'processing_started_at',
  ],
  Config: [
    'key',
    'value',
    'description',
  ],
  Owner_Sheets: [
    'owner_email',
    'spreadsheet_id',
    'spreadsheet_url',
    'shared_with',
    'created_at',
    'last_updated_at',
  ],
});

var OWNER_SHEET_TAB = 'My_Findings';

var OWNER_SHEET_HEADERS = Object.freeze([
  'sl_no',
  'project',
  'service',
  'resource_id',
  'resource_arn',
  'severity',
  'status_code',
  'title',
  'recommended_solution',
  'notified_at',
  'finding_uid',
]);

var DISPATCH_STATUS = Object.freeze({
  PENDING: 'PENDING',
  QUEUED: 'QUEUED',
  SENT: 'SENT',
  RETRY: 'RETRY',
  FAILED: 'FAILED',
});

var QUEUE_STATUS = Object.freeze({
  QUEUED: 'QUEUED',
  PROCESSING: 'PROCESSING',
  RETRY: 'RETRY',
  SENT: 'SENT',
  DEAD_LETTER: 'DEAD_LETTER',
});

var NOTIFICATION_TYPE = Object.freeze({
  INSTANT: 'INSTANT',
  MONTHLY: 'MONTHLY',
  MANUAL: 'MANUAL',
});

var CONFIG_DEFAULTS = Object.freeze([
  {
    key: 'INSTANT_ENABLED',
    value: 'TRUE',
    type: 'boolean',
    description: 'Enable or disable instant notifications',
  },
  {
    key: 'MONTHLY_ENABLED',
    value: 'TRUE',
    type: 'boolean',
    description: 'Monthly reporting enabled (always enabled by default)',
  },
  {
    key: 'MAX_RETRIES',
    value: '3',
    type: 'int',
    min: 0,
    max: 20,
    description: 'Maximum retry attempts',
  },
  {
    key: 'BACKOFF_BASE_MINUTES',
    value: '15',
    type: 'int',
    min: 1,
    max: 1440,
    description: 'Initial retry delay in minutes',
  },
  {
    key: 'MONTHLY_DAY',
    value: '1',
    type: 'int',
    min: 1,
    max: 28,
    description: 'Monthly reporting day of month (1-28)',
  },
  {
    key: 'CHUNK_SIZE',
    value: '10',
    type: 'int',
    min: 1,
    max: 500,
    description: 'Queue processing batch size',
  },
  {
    key: 'STALE_PROCESSING_MINUTES',
    value: '15',
    type: 'int',
    min: 5,
    max: 1440,
    description: 'Minutes before a PROCESSING queue item is considered stale',
  },
  {
    key: 'ADMIN_ALERT_EMAIL',
    value: '',
    type: 'email_optional',
    description: 'Administrator notification recipient for dead-letter alerts',
  },
]);
