# Faster Cash Control saves

## Goal
Make Add and Close faster without changing the visible workflow, shift ordering, cash calculations, history or alert-email behavior.

## Approach
The current table-backed save reads every shift before and after each mutation. Instead, read the specific records needed for the current validation and return the saved record. The client merges that authoritative record into its existing history. Keep the existing full-history GET and legacy storage fallback.

An alternative is to keep reloading all history and only optimize its queries; that transfers all records twice and does not address the main cost.

## Safeguards
Preserve the next-expected-shift rule, duplicate and other-open checks, closed-shift restriction, previous-shift-based differences, item validation, email error reporting, existing authorization and database constraints. Fetch all shifts on the latest day before determining the next shift; UUID ordering is not shift ordering. Do not silently use missing predecessor data after a failed query. No premature success before the server confirms the save.

## Verification
Test the table and legacy paths, day boundaries and different shift sequences, concurrent/stale data handling, close and edit, errors and emails, and both response shapes. Measure representative operation timings without altering live cash data. Publishing remains separate.
