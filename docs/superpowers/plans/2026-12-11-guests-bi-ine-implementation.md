# Guests BI INE Workbook Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Generate one property-specific INE workbook from existing guest and revenue data, configurable establishment details and imported monthly payroll aggregates.

**Architecture:** Keep existing guest aggregation and issuer-country classification unchanged. Add separate INE settings and aggregate payroll persistence, an authorized report API that reuses the established Results (Book&Sales) income calculations, and client-side preview/import and real XLSX export using the existing SheetJS integration. Use atomic replacement for all months in an import and return missing sources distinctly from numeric zero.

**Tech stack:** Vanilla JS, Node serverless handlers, Supabase PostgreSQL, existing SheetJS 0.20.3, Node test runner.

**Spec:** `docs/superpowers/specs/2026-12-11-guests-bi-ine-report-design.md`.

## Global Constraints

- Export a genuine XLSX with `Paises` and `reditos e remun` for H or A, never combined All.
- Config and source data are current at generation time, including for past months; 1.7 defaults to actual month length and accepts an explicit zero.
- Amounts include VAT: accommodation / 1.06, Hostel drinks / 1.23; Cruz drinks are zero.
- Payroll workbook rows 631+632, 635+636 and 633+634+637+638 are separate nullable values; split defaults 50% / 50% and must sum to 100%.
- Import all months with at least one populated input; preview and atomically replace included months, including blanks, without changing others.
- Guests BI permission allows aggregated payroll viewing/export; editing configuration and imports require BI Settings permission. Do not expose individual salaries.
- Preserve existing INE guest calculation and classification; no change to guest records, financial documents or external submissions.

## Review Focus

1. Blank payroll versus zero: import, storage, calculation and workbook must preserve the difference and never emit a false complete total (Tasks 1–4).
2. Re-import: a partially blank replacement clears that value only for included months, and failed validation/writes never partially update months (Task 2).
3. Authorization: Guests BI can read aggregates but cannot edit configuration or import payroll; unauthenticated access fails closed (Tasks 1–3).
4. Time and property selection: different month lengths, leap years, explicit zero opening days, changed current settings and H/A selection remain correct (Tasks 1, 3–4).
5. Missing KPI/sales data: distinguish missing inputs from a genuine zero; warn and preserve blanks in outputs, and do not include other revenue categories (Tasks 3–4).

## Task 1: Settings, calculation and validation contracts

**Files:** Create `api/_guests-bi-ine.js`; modify `api/_bi-settings.js`, `api/bi-settings.js`, `index.html`, `app-main.js`; create `tests/guests-bi-ine-settings.test.js`.

**Interfaces:** Define `sanitizeIneSettings(source)`, `validateIneSettings(settings)`, and `buildIneReportValues({settings, month, property, openingDays, accommodationGross, drinksGross, payroll})`. Values must distinguish null from 0, retain half-cent allocations and identify incomplete totals. Integrate `ine` under existing BI settings without erasing sale and account category settings.

- [ ] Write tests for separate H/A settings, valid 50/50 and rejected non-100 allocations, February 2024 = 29 days, explicit opening-day 0, current settings applied to prior month, H/A payroll split, 6% and 23% VAT, Cruz zero drinks, missing sources and guarded totals.
- [ ] Run `node --test tests/guests-bi-ine-settings.test.js` and verify the tests fail for missing behavior.
- [ ] Implement the pure sanitizers and calculations, wire the settings editor into BI Settings with existing permission checks and maintain existing defaults.
- [ ] Run the settings tests and existing BI-settings tests. Verify unauthorized configuration updates fail.

## Task 2: Payroll import and atomic persistence

**Files:** Create `api/guests-bi-ine-payroll.js`, `api/_guests-bi-ine-payroll.js`, a migration created with `supabase migration new` and placed in the repository's normal `supabase-migrations` delivery workflow, and `tests/guests-bi-ine-payroll.test.js`; modify `index.html` and `app-main.js`.

**Interfaces:** The browser parser `parseInePayrollWorkbook(workbook)` returns `{months:[{month, remuneration, charges, other}]}` with nullable numbers. `GET /api/guests-bi-ine-payroll` returns existing aggregate months for BI Settings users; `PUT` accepts the previewed month array and atomically replaces exactly those months through a validated database RPC. Report reading of one aggregate month is provided through the report API in Task 3, not the settings endpoint.

- [ ] Write tests using an anonymized grid matching the supplied workbook: date headers, all three account rows, two populated months, zero, partially blank month, all-blank future month, duplicate month/header rejection and duplicate account-label rejection. Assert preview marks existing replacements.
- [ ] Write tests proving that a two-month replacement is atomic, preserves unaffected months, replaces existing populated values with null where previewed, and rejects malformed months, negative/invalid values and unauthorized writes.
- [ ] Run payroll tests to verify they fail before implementation.
- [ ] Implement parser, preview and explicit confirmation using existing `window.XLSX`; do not persist individual employee data or original workbook. Implement restrictive tables and an atomic replacement RPC with grants scoped to server-side access; supply the migration file without executing production SQL.
- [ ] Run payroll tests and inspect migration for least privilege, concurrent updates and complete rollback on invalid input.

## Task 3: INE report API and BI integration

**Files:** Create `api/guests-bi-ine-report.js`, modify `api/guests-bi.js`, `index.html`, `app-main.js`; create `tests/guests-bi-ine-report.test.js`.

**Interfaces:** `GET /api/guests-bi-ine-report?month=YYYY-MM&ha=H|A` requires Guests BI access and returns `{month, ha, settings, accommodationGross, drinksGross, payroll, sourceAvailability}` using current configuration and data. Reuse the production Results (Book&Sales) property/category semantics for KPI and sales; return no individual payroll data. Opening-day overrides remain client-side report inputs.

- [ ] Write tests that H/A selects correct data; no property/invalid month is rejected; KPI and Hostel drinks use source-presence checks; A drinks is zero; current settings are loaded for old months; payroll is readable only with Guests BI authorization; guest figures are unchanged.
- [ ] Run report tests to verify failures, then implement the endpoint and INE screen's grouped fields, missing-input warnings, month/property selection and opening-day override.
- [ ] Run report, payroll, settings and existing Guests BI tests; ensure failed or stale requests do not show another property's values.

## Task 4: Workbook export and verification

**Files:** Modify `app-main.js`, `index.html`; create `tests/guests-bi-ine-export.test.js`.

**Interfaces:** `buildIneWorkbookData(report, guestRows)` supplies two sheet matrices for `XLSX.utils.aoa_to_sheet`; `exportGuestsBiIneToExcel()` downloads `YYYYMM-property.xlsx`. Output subtotal formulas explicitly test missing cells before `SUM`, preserving explicit zero and numeric precision.

- [ ] Write tests for both sheet names and labels, numeric data, missing payroll inputs, guarded formulas, H/A selection and October sample payroll allocation; test 29-day leap February and zero opening-day override.
- [ ] Run export tests to see them fail; implement workbook construction and real XLSX generation with existing SheetJS.
- [ ] Execute all new INE tests and `node --test tests/*.test.js`; report any pre-existing failures. Generate a representative workbook in a temporary location and reopen it to inspect sheet names, values, missing vs zero and formulas.
- [ ] Review changes and migration; report deployment and required SQL separately. Do not publish or apply the migration without a user request.
