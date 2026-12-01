# Cash Control Record Loading Plan

**Goal:** Keep the current shift and older history visible beyond the database API's 1,000-row cap.

**Approach:** Retrieve the complete history in deterministic newest-first keyset batches, then retain existing configured-shift ordering for calculations. Before inserting, query the database for a matching day/shift and any open shift. Preserve the unique constraint and display a clear conflict on concurrent duplicates.

**Constraints:** Do not change existing records, shift configuration, authorization, or database schema. Preserve historical filters and previous-shift calculations.

**Verification:** Test multiple pages, equal-day boundaries, open and duplicate conflicts, race conflict handling, and error propagation; run the existing test suite.
