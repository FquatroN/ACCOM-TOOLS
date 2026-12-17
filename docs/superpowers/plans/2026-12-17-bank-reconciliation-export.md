# Bank Accounts reconciliation export implementation plan

> **For agentic workers:** Implement natively in this session if confirmed. Use test-driven development and verify the full suite.

**Goal:** Export filtered bank transactions and their reconciliation matches into an Excel workbook, up to 2,000 transactions.

**Architecture:** Add an authorized, bounded export data path using the existing source filters and batched reconciliation/source lookups; build a formatted Excel file from its result. Keep the existing on-screen 500-row behavior unchanged.

**Tech stack:** Existing JavaScript application and Supabase-backed API; Excel workbook writer supporting multiline formatting.

**Spec:** `docs/superpowers/specs/2026-12-17-bank-reconciliation-export-design.md`.

## Global constraints

- Filter and sort before limiting; include at most 2,000 transaction rows and signal when more match.
- Require both Bank Accounts and Financial Reconciliation access for reconciliation details.
- Preserve every match, the order across fields, zero values, signed cent precision, and blanks. Do not expose deleted reconciliations.
- No changes to accounting data; do not broaden existing permissions.

## Review focus

- More than 1,000 transactions or matches: tests must prove paging/batching does not silently omit rows.
- More than 2,000 transactions: test the cap and warning, including exactly 2,000.
- Multiple linked items with missing fields: test alignment and exclusion of the current bank item.
- Unauthorized access, deleted reconciliations and missing source records: test fail-closed behavior and preserve legitimate blanks.
- Browser export while filters change or a request fails: test stale-response handling and no incomplete download.

### Task 1: Filtered reconciliation export data

**Files:** `api/bank-accounts.js` and tests under `tests/`.

- [ ] Write failing tests for both sources, filters, stable ordering, paging, cap, authorization and matched-item data.
- [ ] Implement an opt-in export response with bounded queries and explicit truncation; leave ordinary list behavior unchanged.
- [ ] Run the targeted API tests and verify no incomplete export is reported as successful.

### Task 2: Excel export and user interaction

**Files:** `index.html`, `app-main.js`, `styles.css`, workbook helper and tests as needed.

- [ ] Write failing tests for the button, permission handling, exported columns, typed bank amounts, multiline match alignment and errors.
- [ ] Implement the button and workbook generation, with readable headers, column widths and wrapped multiline rows.
- [ ] Verify a generated `.xlsx` by reopening it and checking its values and formatting, and run the complete test suite.
