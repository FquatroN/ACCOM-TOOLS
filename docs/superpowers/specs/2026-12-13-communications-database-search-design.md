# Communications database-backed search

## Goal and scope

Changing Search text, Show Active, Status, Category, From date or To date searches the communications database again, including records outside the initial batch. Grouping and sorting remain available; changing Group alone does not require a query.

## Approach

Use the existing authorized Communications API to apply filter criteria before pagination. Display results in manageable batches with Load more when there are additional matches. Fetch again when filters change; debounce text input and discard stale responses. Preserve the existing active definition, including recently closed records, status aliases, category normalization, dates, and person/message search semantics. Do not lose an unsaved edit as a side effect of a search.

Keep the current display conventions and permissions. Sorting must apply consistently to all matching results, not just a single batch; the counter and export must not suggest a partial batch is the complete result set. A failed search must clearly indicate an error and not misrepresent stale results as current.

## Verification

Test combinations of filters, older matches, multi-page results, stale overlapping requests, active records around the 24-hour boundary, status aliases, category normalization, search special characters, sorting, and existing editing behavior. Verify permissions and preserve the existing delete audit behavior. No production deployment or database migration without a separate user request.
