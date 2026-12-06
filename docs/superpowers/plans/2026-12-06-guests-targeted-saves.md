# Guests Targeted Saves Implementation Plan

**Goal:** Reduce guest save latency by avoiding full-list database reads and response reloads on ordinary mutations.

**Architecture:** Probe table availability using an ID-only bounded query; preserve legacy fallback and duplicate checks. Create/update return the persisted guest, delete returns its identifier, and the browser applies these changes to its existing filtered, sorted list. Keep copy-down's existing full-list refresh.

**Tech stack:** Vanilla JavaScript, Node API handlers, Supabase REST, Node tests.

**Spec:** Approved in chat on 6 December 2026; no pagination, existing validation, filtering, alerts, copy behaviour and fallback retained.

## Tasks

- [ ] Test table-mode create, edit and delete return targeted results without full-list queries; retain fallback and duplicate validation.
- [ ] Implement bounded table probing, database-returned records and targeted responses.
- [ ] Test browser reconciliation for creates, edits, deletes, filter changes and legacy responses.
- [ ] Update create, copy, quick-edit and delete callers to reconcile state; keep copy-down unchanged.
- [ ] Run focused tests, existing guest tests and complete Node test suite; report any existing failures.
