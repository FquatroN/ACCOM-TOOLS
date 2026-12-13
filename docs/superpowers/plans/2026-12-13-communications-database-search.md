# Communications Database Search Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Search all communications in the database whenever search criteria change and show additional matches in batches.

**Architecture:** Extend the authorized Communications GET endpoint with validated filters, stable ordering, and pagination; update the UI to request matching batches with debouncing, stale-response protection, and a Load more action. Maintain existing filtering semantics and protect unsaved edits.

**Tech stack:** Vanilla browser JavaScript, Node serverless handlers, Supabase PostgREST, Node test runner.

**Spec:** `docs/superpowers/specs/2026-12-13-communications-database-search-design.md`.

## Global Constraints

- Preserve existing permission checks and delete-audit behavior.
- Active includes non-closed and records closed within 24 hours, using the existing timestamp fallback and legacy closed-status aliases.
- Search is case-insensitive over person and message; all other current filters keep their current behavior.
- Stable database sorting and paging must cover the complete matching set; grouping is display-only.
- Indicate partial counts and do not silently export only a subset as if complete.
- Never deploy or change the production database without a separate request.

## Review Focus

1. Closed status aliases and null timestamps: test active and status semantics against source data.
2. User text with commas, percent signs, quotes and Unicode: test encoding and literal matching without query injection.
3. Filter changes during requests or edits: test stale-response suppression and prevent unsaved edits being overwritten.
4. More than one batch and duplicate date/time values: test stable sorting, no missing/duplicate records and load-more behavior.
5. Requests failing and exports: test visible errors and clear incomplete-result handling.

## Task 1: Database-backed filter and pagination

**Files:** Modify `api/communications.js`; create `api/_communications-search.js` and `tests/communications-search-api.test.js` as needed.

**Interfaces:** GET `/api/communications` accepts search, active, status, category, from, to, sorting and pagination; returns `{rows, hasMore}` while preserving authorization. Match the current UI normalization and active timestamp behavior exactly. Validate and safely encode query inputs. Use deterministic tie-break ordering and avoid Supabase's default result cap. Preserve callers that need individual records or complete sets; adjust those consumers in Task 2.

- [ ] Write failing tests for each filter and combinations, legacy statuses, active boundary/fallbacks, special search characters, stable sorting, pagination, unauthorized requests and existing mutation routes.
- [ ] Run tests and verify intended failures.
- [ ] Implement database-side filtering and bounded, stable page retrieval. If existing storage does not permit exact semantics in PostgREST, document and implement a safe in-scope equivalent; do not silently approximate.
- [ ] Run API tests and existing communications audit tests.

## Task 2: Interactive search and load more

**Files:** Modify `app-main.js`, `index.html` and existing styles as necessary; create `tests/communications-search-ui.test.js`.

**Interfaces:** Search-criteria changes reset pagination and initiate a fresh query; text input is debounced. Load more appends the next page. A request identifier prevents stale responses from replacing current results. Provide clear loading, error, partial-count and export behavior. Keep the current active/grouping/status controls and ensure unsaved edits are not discarded.

- [ ] Write failing behavior tests for filter changes, text debounce, load more, stale/out-of-order responses, no matches, error handling, sorting, grouping, editing and export with partial results.
- [ ] Run tests and verify intended failures.
- [ ] Implement the UI and integrate the API. Ensure edit/save/undo and scheduled-email data flows are not restricted to the currently loaded page.
- [ ] Run focused tests and the entire `node --test --test-reporter=dot tests/*.test.js` suite; report existing failures.
- [ ] Review the complete branch against the spec and verify a representative filter/load-more workflow before handing it off.
