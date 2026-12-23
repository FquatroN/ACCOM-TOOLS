# Bakery Order Exceptions Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Allow staff to edit, add and remove dates on an open bakery order and retain the correct lines in saved orders and emails.

**Architecture:** Keep automatic date generation for new orders. Validate and persist user-edited date/quantity pairs on the server, and expose corresponding controls in the existing desktop and mobile draft UI.

**Tech Stack:** Existing JavaScript client, Node serverless API and Supabase.

**Spec:** `docs/superpowers/specs/2026-12-20-bakery-order-exceptions-design.md`

## Global Constraints

- Change only open orders; preserve submitted history, existing quantity calculations and email delivery.
- A draft must contain at least one valid, unique date; missing or duplicate dates cannot be saved or submitted.
- Do not change working-day rules for order creation.

## Review Focus

- Edited, added and removed dates round-trip through save, reload, submission and email preview.
- Duplicate, invalid, missing and zero date lines are rejected without losing the draft.
- Existing days retain their quantities when their date changes; new lines begin blank.
- Desktop and mobile have equivalent controls; remove and add cannot accidentally submit the order.
- Direct API requests cannot bypass date validation or silently lose lines.

### Task 1: Persist and validate draft dates

**Files:** Modify `api/bakery.js`, `api/_bakery.js`; add or modify focused bakery API tests in `tests/`.

- [ ] Write failing tests for save and submit with edited, added and removed dates; assert returned dates, quantities and PATCH target_dates agree.
- [ ] Test invalid, duplicate, missing and empty date lists, including direct API calls; ensure submitted records cannot be modified.
- [ ] Run the tests and verify the new cases fail against current behavior.
- [ ] Validate actual calendar dates and unique nonempty lines on the server; update target_dates and normalized days together on save and submit.
- [ ] Verify ordinary order creation, existing history and email content remain unchanged; run the focused tests.

### Task 2: Draft controls and regression checks

**Files:** Modify `index.html`, `app-main.js`, and styles only if necessary; add focused UI tests in `tests/`.

- [ ] Write failing tests for editing dates, adding blank lines, removing lines and preserving quantities on desktop and mobile.
- [ ] Test validation and preview behavior for duplicates, missing dates and removal of the final line.
- [ ] Implement accessible date, Add line and Remove line controls; maintain targetDates and days together in the draft.
- [ ] Run focused tests, existing bakery tests and the complete test suite; report any existing failures.
- [ ] Verify the final diff and leave publishing to the user's separate request.
