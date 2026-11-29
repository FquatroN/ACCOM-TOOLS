# Settings Menu Groups Implementation Plan

**Goal:** Organize Settings into four always-visible, permission-aware groups.

**Architecture:** Group existing navigation buttons in the HTML, retain their identifiers and permission logic, and hide empty groups after permissions are applied. Adapt the existing navigation grid for small screens.

**Tech Stack:** HTML, CSS, vanilla JavaScript, Node.js tests.

**Spec:** Approved in chat on 29 November 2026: App, Backoffice, Business Intelligence, and Settings (General and Admin Users); no changes to existing permissions or actions.

## Task

- [ ] Add tests covering group membership and hiding empty groups.
- [ ] Run the tests and confirm they fail before implementation.
- [ ] Group and style the existing buttons; update group visibility after individual permissions are rendered.
- [ ] Run focused tests and the full available Node test suite; inspect the final diff.
