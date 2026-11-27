# Administrator Review Deletion Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans. Steps use checkbox syntax.

**Goal:** Permit only an assigned Administrator to permanently delete one review from its detail popup.

**Architecture:** Enforce a fail-closed Administrator lookup in the existing Reviews API and revoke direct browser-role deletion in a Supabase migration. The popup confirms the operation and refreshes review-derived views after success.

**Tech Stack:** JavaScript, Node.js tests, Supabase/PostgreSQL, existing HTML UI.

**Spec:** `docs/superpowers/specs/2026-11-27-administrator-review-delete-design.md`.

## Global Constraints

- Delete ACCOM Tools records only; never alter source websites.
- Fail closed on absent assignments, missing profile, and lookup errors. Do not rely on full-access fallback or admin-users permission.
- Preserve existing review read, create, and update behavior. Apply the migration before publishing the application.
- No production review deletion during testing.

## Review Focus

- Non-administrator and fallback profiles must receive 403, without a database delete.
- A failed profile lookup must not grant delete access.
- Missing, malformed, or nonexistent IDs must not delete other records or report success.
- Cancellation and failed requests must leave the popup and record intact.
- After success, refresh list, counts, analytics and sidebar; stale concurrent deletion must not be reported as success.

### Task 1: Secure deletion and migration

**Files:** Modify `api/reviews.js`; create `supabase-migrations/2026-11-27-reviews-admin-delete.sql` and `tests/review-delete.test.js`.

**Interfaces:** `DELETE /api/reviews?id=<uuid>` returns success only when the selected record is deleted. Verify authenticated user and explicit assigned Administrator profile through fresh database lookups; reject otherwise.

- [ ] Write tests covering Administrator success, non-admin/fallback/error denial, invalid/missing/nonexistent IDs, and migration revocation of browser-role deletes.
- [ ] Run `node --test tests/review-delete.test.js` and confirm failure before implementation.
- [ ] Implement the endpoint and migration; revoke DELETE from public, anon and authenticated and remove existing DELETE policies without disturbing other policies.
- [ ] Run the focused tests and confirm success.

### Task 2: Detail popup and refresh

**Files:** Modify `index.html`, `app-main.js`; extend `tests/review-delete.test.js`.

**Interfaces:** The detail popup displays its delete control only for the Administrator profile. The delete handler confirms, calls the endpoint for the selected review, and reloads review and sidebar data on success.

- [ ] Write tests for administrator visibility, confirmation/cancellation, errors, and successful state refresh; run them and confirm failure.
- [ ] Implement button, event handler, error feedback, and refresh. Ensure profile fallback does not expose the button.
- [ ] Run `node --test tests/review-delete.test.js` and syntax checks for edited JavaScript.
- [ ] Run relevant existing tests and `git diff --check`; review the changes and document the migration requirement and results.
