# Night Report Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement task-by-task. Steps use checkbox syntax.

**Goal:** Add manually opened, date-controlled Night Reports with configurable ordered tasks, history, reminders and Resend delivery.

**Architecture:** PostgreSQL stores configuration, immutable item snapshots and a single open report, with uniqueness enforced by database constraints. Authenticated server APIs validate all transitions and perform Resend delivery; the existing vanilla JavaScript app displays settings, editor, history and the date-based menu alert.

**Tech Stack:** Vanilla JavaScript/HTML/CSS, Node.js API handlers and tests, Supabase/PostgreSQL, Resend.

**Spec:** `docs/superpowers/specs/2026-11-27-night-report-design.md`.

## Global Constraints

- Staff create a report with New Report; no automatic creation or cron.
- Default report date and alert use Europe/Lisbon; exactly one report per date and at most one open draft globally.
- Each item is checked before submission; configured observation requirements are enforced on the server.
- Retain item labels, types, order, requirements, answers and submission metadata in historical reports.
- Send on submission and resubmission; surface email failure and allow retry without creating a report.
- Keep app and settings permissions separate; Administrator has both. Apply the migration before deploying. Do not send production emails during tests.

## Review Focus

- Two users creating, changing date or reopening simultaneously: database constraints reject conflicts without losing saved data (Tasks 1–2).
- A draft across midnight or a report dated yesterday: today's red dot stays accurate (Tasks 2 and 4).
- An item removed/reordered after submission: history retains its original snapshot (Tasks 1–2 and 4).
- Invalid recipients, missing observations or unchecked items: submission never succeeds silently (Tasks 2–3).
- Resend timeout, retry or repeat click: delivery outcome is visible and duplicate messages are avoided where provider idempotency allows (Task 3).

### Task 1: Database and initial configuration

**Files:** Create `supabase-migrations/2026-11-27-night-report.sql`, `api/_night-report.js`, `tests/night-report.test.js`; update `api/_supabase.js` feature lists.

**Interfaces:** Settings contain `recipients` and ordered items `{id,type,text,observationsRequired}`. Reports store `id`, `report_date`, `status` (`open` or `submitted`), ordered item snapshots `{id,type,text,observationsRequired,checked,observations}`, actor and timestamps. Database uniquely constrains report date and the single `open` status.

- [ ] Write tests for the 17 exact initial items and order, configuration validation, escaping and unique constraints; run `node --test tests/night-report.test.js` and verify missing implementation fails.
- [ ] Implement migration and pure normalization/validation helpers; use stable IDs and seed only when configuration does not exist. Restrict direct browser writes and expose only server-side service-role access.
- [ ] Run focused tests and `node --check api/_night-report.js`; confirm success.

### Task 2: Report and settings APIs

**Files:** Create `api/night-report.js`, `api/night-report-settings.js`; extend `tests/night-report.test.js`.

**Interfaces:** `GET /api/night-report` returns open draft, submitted history and settings; `POST` creates a dated draft from settings; `PUT ?id=` saves, submits or reopens one report. `GET/PUT /api/night-report-settings` reads/saves the ordered configuration. Use existing bearer authentication and distinct `app:night-report` / `settings:night-report` permissions.

- [ ] Test unauthorized access, persistence, invalid dates, duplicate dates, concurrent drafts/reopens, preserved snapshots, required checks/observations and optimistic conflict handling; confirm tests fail first.
- [ ] Implement authorized endpoints using Task 1 contracts; make report transitions atomic and database constraints authoritative. Return useful conflict and validation errors.
- [ ] Run focused tests and syntax checks; confirm success.

### Task 3: Email delivery and retry

**Files:** Create `api/_night-report-email.js`; update `api/night-report.js`; extend `tests/night-report.test.js`.

**Interfaces:** `sendNightReportEmail(report, recipients)` uses Resend and returns safe delivery status; each submission revision has a stable idempotency key, reused by retry. Store recipient snapshot, revision and outcome separately from report state.

- [ ] Test escaped content, all item groups and observations, recipients, send/resend/retry, provider failure and timeout/idempotency; verify tests fail first.
- [ ] Implement delivery and retry for the exact submitted revision. Preserve the report if delivery fails and prevent simultaneous duplicate retry attempts.
- [ ] Run focused tests and syntax checks; confirm success.

### Task 4: Screens, settings and notification

**Files:** Modify `index.html`, `app-main.js`, `styles.css`; create `tests/night-report-ui.test.js`; update Admin Users permissions.

**Interfaces:** Main menu appears between Groups and Reviews. Settings edits recipient addresses and ordered items with per-item observation-required flags. Current report allows create, edit date, complete, save, submit, reopen and retry delivery; history opens a detail popup. A red dot reflects the absence of a submitted report for the current Lisbon date.

- [ ] Test menu/permission visibility, task reordering, all grouped fields, validation feedback, current-day alert including midnight and reopen, history popup, state refresh, and delivery failure/retry; verify tests fail first.
- [ ] Implement responsive UI with accessible controls and clear error/status messages; periodically re-evaluate the Lisbon-date alert while the app remains open. Preserve filters and draft inputs on errors.
- [ ] Run `node --test tests/night-report*.test.js`, `node --check app-main.js`, the full test suite and `git diff --check`. Report the known unrelated Reconciliation baseline failure if still present.
- [ ] Obtain an independent whole-change review, address critical/important findings and document the migration and deployment steps. Do not publish without user direction.
