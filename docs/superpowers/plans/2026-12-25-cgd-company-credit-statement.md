# CGD Company Credit-Card Statement Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Accept company credit-card statements containing account and Visa movements, retaining existing imports.

**Architecture:** Extend the existing PDF extraction request and preview/server normalization. Use transaction date as the value date only when the value date is missing; retain the existing duplicate and preview workflow.

**Tech Stack:** Existing Node serverless API, OpenAI-based PDF extraction, browser JavaScript and Supabase.

**Spec:** `docs/superpowers/specs/2026-12-25-cgd-company-credit-statement-design.md`

## Global Constraints

- Do not commit the supplied statement or private financial details, insert transactions or change production data as part of testing.
- Import transactions from both requested sections and continuation pages; exclude summaries, totals and currency-conversion annotations.
- Existing PDF, image, pasted-text and tabular workflows must remain compatible.
- Preserve explicit value dates; when absent use the transaction date. Retain the existing debit/credit convention and duplicate handling.

## Review Focus

- Account movements have three date columns; map transaction and value dates independently.
- Visa movements have only a transaction date and may continue across pages; derive only the missing value date.
- Fees, taxes and credits are real transactions; conversion annotations and totals are not.
- Portuguese-formatted decimal and thousands separators, zero debit/credit and refunds must map correctly.
- A repeated import retains existing duplicate behavior; parsing failure must not silently import an incomplete or invented batch.

### Task 1: PDF extraction

**Files:** Modify `api/import-data-parse.js`; create `tests/import-data-cgd-company-pdf.test.js`.

- [ ] Write failing tests with an anonymized account movement and multipage Visa response, including fees, refunds and currency annotations; verify the extraction request covers the two sections and missing value dates.
- [ ] Run `node --test tests/import-data-cgd-company-pdf.test.js` and verify the failure.
- [ ] Update PDF extraction instructions and response handling to support both layouts without excluding rows lacking an explicit value date.
- [ ] Re-run the focused tests; verify existing-format extraction remains supported and errors are reported.

### Task 2: Preview and import normalization

**Files:** Modify `app-main.js`, `api/_import-data.js` and `index.html` as needed; create `tests/import-data-cgd-company-normalization.test.js`.

- [ ] Write failing tests for missing value date fallback, explicit differing value dates, zero amounts, decimal conversion and duplicate keys in preview and server normalization.
- [ ] Run `node --test tests/import-data-cgd-company-normalization.test.js` and verify the failure.
- [ ] Implement the fallback consistently in preview and server validation without changing the existing row-key convention.
- [ ] Run focused tests and the complete suite; document any pre-existing failures. Verify against the supplied layout without inserting real transactions or committing the PDF.
