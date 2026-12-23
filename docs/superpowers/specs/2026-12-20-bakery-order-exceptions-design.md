# Bakery order date exceptions

## Intent
Allow staff to adjust the dates in an open bakery order for exceptional closures, without changing ordinary automatic date generation.

## Design
- Start new orders with their existing automatically generated dates.
- Let staff edit a line's date, add a line, and remove a line in the current draft on desktop and mobile.
- Keep the existing quantity calculations and required quantity fields. Require at least one valid, unique date before saving or submitting.
- Persist the resulting dates and quantities together. The preview, supplier email and history must show the saved dates.
- Submitted orders and creation rules remain unchanged.

## Approaches
Changing only the screen would not work because the server rebuilds days from the original dates. Updating the draft UI and server together is the chosen approach: it preserves calculations and ensures the email and history use the same saved lines.
