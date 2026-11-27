# Administrator review deletion

## Intent and scope

Allow an Administrator to permanently delete an individual review from its detail popup. Other users must not be able to delete reviews. Deletion is permanent, applies to ACCOM Tools data rather than the source website, and changes review counts and averages. Archiving and restoration are out of scope.

## Approaches

- Permanent deletion with confirmation (chosen): removes the record and keeps the workflow simple, but is not recoverable through the app.
- Archiving: recoverable, but needs an archive workflow and was not chosen.

## Design

- Show a clearly labelled Delete review button only for the assigned Administrator profile. Require an explicit confirmation that deletion is permanent.
- Enforce the Administrator profile on the server using verified identity and a fail-closed profile lookup; do not equate general admin-users permission or fallback access with Administrator membership.
- Revoke direct browser-role DELETE access to reviews in a Supabase migration, so the server check cannot be bypassed. Preserve other review operations. The migration must be applied before deployment.
- Delete only the selected review. Handle missing records and errors without falsely reporting success. Refresh the review list, aggregates, and snapshot after successful deletion.
- Verify administrator access, denial for non-administrators and fallback/error cases, confirmation, and refreshed state, without deleting production data during tests.
