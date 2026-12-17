# Bank Accounts reconciliation export

## Intent

Export the selected Bank Accounts view and linked reconciliation details as a readable Excel workbook for review.

## Scope and constraints

- Add an Extract Reconc button for both Bank Accounts sources.
- Use the current source, date range, description, debit/credit filter, and sort order; retrieve matching transactions beyond the on-screen 500-row limit, up to 2,000.
- Warn clearly if additional transactions match; never silently describe a truncated export as complete.
- Include every visible bank column and reconciliation indication, plus Rec. Source, Rec. Date, Rec. Description, and Rec. Amount.
- For each transaction, display other linked items in matching line order within each of the four cells. Preserve blank fields and leave all four cells blank when no matching item exists.
- Preserve individual amounts to cents. Multiple values in one cell are necessarily text; bank amount cells remain numeric.
- Respect existing Bank Accounts and Financial Reconciliation authorization before returning reconciliation detail, and exclude deleted reconciliations.
- Format headers, widths, row heights and multiline cells for readability; no change to records or reconciliation state.

## Approaches

1. Export only the currently loaded rows: simple, but misses records beyond the screen's 500-row limit.
2. Query the matching records for export, with a 2,000-row cap and explicit truncation notice: chosen because it meets the requested coverage without changing screen pagination.

The export uses bounded, batched lookups for matching items, and a workbook writer that preserves multiline display. Existing app conventions and access controls remain in place.
