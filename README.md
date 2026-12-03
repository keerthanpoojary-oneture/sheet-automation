# OCSF Security Findings — Google Sheets Automation

## Current Status: Production Ready (Phases 1–7)

### Files (Apps Script V8)
Copy or push (`clasp push`) these files into your Google Sheet's Apps Script editor (`Extensions → Apps Script`):

1. [src/Constants.gs](src/Constants.gs) — Sheet names, exact headers, status enums, and production `Config` defaults (`INSTANT_ENABLED = TRUE`).
2. [src/SheetRepo.gs](src/SheetRepo.gs) — Header-aware batch read, append, and update helpers.
3. [src/Config.gs](src/Config.gs) — `Config` initialization, type parsing, and validation.
4. [src/Schema.gs](src/Schema.gs) — Clean tab/header reset & initialization, non-destructive repair, schema validator, and `Security Ops` menu.
5. [src/Ingest.gs](src/Ingest.gs) — OCSF JSON parsing, deduplication (`finding_uid`), 4-tier owner resolution (`created_by` latest-first → `suggested_owner_team` → `modified_by` → `likely_owner`), and instant batch hook.
6. [src/Digest.gs](src/Digest.gs) — Single-status (`dispatch_status`) digest grouping by `To` recipient for Instant, Monthly, and Manual modes, `Email_Queue` creation, and HTML email builder.
7. [src/OwnerSheets.gs](src/OwnerSheets.gs) — Per-owner personal spreadsheet provisioning, Viewer sharing (`To`), and deduplicated event/remediation row appending.
8. [src/Queue.gs](src/Queue.gs) — Shared queue worker with `LockService`, `PROCESSING` claim, quota guard, `MailApp.sendEmail`, and execution-time continuation triggers.
9. [src/Retry.gs](src/Retry.gs) — Error classification, exponential backoff (`15m → 1h → 4h`), `DEAD_LETTER` + admin alerts, stale `PROCESSING` recovery, and retry sweeper.
10. [src/Triggers.gs](src/Triggers.gs) — Shared pipeline runner for Instant, Monthly, and Manual modes, plus idempotent time-driven trigger installer.
11. [src/AdminApi.gs](src/AdminApi.gs) — Admin authorization checks, dashboard metrics, and sidebar RPC endpoints.
12. [src/Sidebar.html](src/Sidebar.html) *(create as HTML file named `Sidebar` in Apps Script)* — Right-hand Control Panel UI.

### How to Set Up in Google Sheets
1. Push `src/` with `clasp push --force` (or copy-paste into `Extensions → Apps Script`).
2. Run **`initializeSpreadsheet`** once from Apps Script (clears any old test data and builds clean `Findings`, `Email_Queue`, `Config`, and `Owner_Sheets` tabs with `INSTANT_ENABLED = TRUE` and strict column formats).
3. Refresh your Google Sheet, set `ADMIN_ALERT_EMAIL` in `Config`, and install triggers via **`Security Ops` → `Install / Refresh Automated Triggers`**.
4. Open **`Security Ops` → `Open Control Panel`** to upload OCSF JSON (such as [dummy_ocsf_findings.json](dummy_ocsf_findings.json)) and monitor delivery.
