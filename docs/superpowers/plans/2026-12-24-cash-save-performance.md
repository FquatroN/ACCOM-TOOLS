# Cash Control Save Performance Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Reduce Add and Close latency by avoiding full-history reloads while retaining existing behavior.

**Architecture:** Table-backed mutations obtain focused validation records and return the saved row. The UI merges it into loaded history. Legacy storage and full-history reads remain supported.

**Tech Stack:** Existing Node serverless API, browser JavaScript and Supabase.

**Spec:** `docs/superpowers/specs/2026-12-24-cash-save-performance-design.md`

## Global Constraints

- Preserve existing validation, current shift ordering, cash differences, alert email delivery and error reporting, authorization and historical views.
- Preserve the legacy storage fallback and compatibility with full-history responses.
- Do not mutate production cash records for measurement; no publish without user request.

## Review Focus

- Multiple shifts on the latest day can have UUIDs in any order: next shift follows configured sequence.
- A preceding shift on the prior day or missing shift affects validation exactly as before.
- Stale clients, duplicate day/shift, an existing open shift, closed records and failed lookups do not bypass validation.
- Insert/update returning no row must fail clearly; failed saves and email failures remain distinguishable.
- History, filtered views and next-shift calculation update correctly; legacy full-row responses still work.

### Task 1: Focused mutation data

**Files:** Modify `api/cash-control.js` and, if needed, `api/_cash-control.js`; add `tests/cash-control-targeted-saves.test.js`.

**Interfaces:** Table-backed POST/PUT return `{ record, settings, alertEmailResult? }`; legacy responses retain `{ rows, settings, alertEmailResult? }`.

- [ ] Write failing API tests for create, close and edit using targeted lookups and a persisted response, including latest-day shifts in nonchronological ID order.
- [ ] Test cross-day predecessor, missing predecessor, other open and duplicate shifts, forbidden reopen, missing records, failed lookups, no returned row and alert-email failure.
- [ ] Verify tests fail against existing full-history mutation path.
- [ ] Implement focused queries and mutation return values without weakening current checks; preserve the legacy fallback.
- [ ] Run focused API and existing Cash Control tests; verify query count and no history reload on table-backed mutations.

### Task 2: Update UI and verify

**Files:** Modify `app-main.js`, `index.html`; add `tests/cash-control-targeted-saves-ui.test.js`.

- [ ] Write failing tests for merging created and updated records without losing history, duplicate records or applying a partial response on error.
- [ ] Test legacy full-history response, close, edit, filter/history continuity and email-error display.
- [ ] Verify tests fail, implement the response handling, then rerun the focused tests.
- [ ] Run the complete test suite and report any pre-existing failures. Compare equivalent operation timings or bounded query counts before and after, without changing production records.
- [ ] Review the final diff, including concurrency implications and preserving all existing data. Leave unrelated work untouched.
