# Guests BI — INE workbook design

## Objective

Extend Guests BI > INE to prepare and export one property-specific monthly Excel workbook in the two-sheet format of the supplied October Hostel example. Retain the existing guest statistics and add establishment, revenue and personnel information.

## Sources and configuration

- The selected property must be Hostel (H) or Cruz (A); export one workbook for that property, not an aggregated All report.
- In Settings, configure section 1 values separately for each property, including establishment identification, CAE, activity, category, no-guest-movement and seasonal operation. Configure section 2.1 values (rooms available, individual beds and rooms used) and section 2.2 (total personnel) by property.
- Opening days (1.7) defaults to the number of calendar days in the selected month, including leap years, and is editable when preparing a report. Preserve a deliberate zero.
- Existing INE guest-arrival, guest-slept and overnight calculations supply the Paises sheet; preserve existing rules, including issuer-country-based residency classification, as explicitly requested.
- Accommodation revenue comes from the same property/month occupancy KPI charges used by Results (Book&Sales). The source includes VAT: accommodation excluding VAT is the source amount divided by 1.06.
- Restaurant revenue comes from Results (Book&Sales) Drinks for the Hostel, divided by 1.23. Cruz has zero drinks revenue. Revenue total is accommodation plus restaurant revenue only, excluding unrelated categories.
- Missing expected source data is distinguished from a genuine zero and is shown as missing with a warning; do not silently produce a complete-looking number.

## Personnel import

- Use the supplied accounting workbook, not Financial Documents, as the initial source. The October figures did not reconcile, so automatic derivation is not reliable without further investigation.
- Read all months with data from the workbook's month columns and three account rows: remuneration 631+632; social charges and insurance 635+636; other personnel costs 633+634+637+638. A month is included only when at least one of its three inputs is populated, including an explicit numeric zero; a column with all three blank is not imported.
- Show an import preview before confirmation, including the month, each value, and which already-imported months will be replaced. On confirmation, replace the existing values for each month included in the import, including blank values, while leaving all other months unchanged.
- A blank payroll input means not yet available, not zero. Preserve explicit zero separately. A personnel total remains incomplete if a required component is blank; display and export the missing component as blank and flag the incomplete total.
- Allocate each imported value by configurable property percentages, initially 50% Hostel and 50% Cruz, with allocation totaling 100%. Keep sufficient precision to reproduce the sample's half-cent values; do not round individual inputs prematurely.
- Restrict editing configuration and importing payroll to authorized settings users. Users with existing Guests BI access may view and export the aggregated payroll figures, as explicitly approved; no individual salary details are included.

## Workbook and user workflow

- For a month and one property, display the existing guest breakdown and the additional INE fields, calculated totals, source status and warnings.
- Generate reports from the current configuration and current data at the time of generation, even for past months; configuration changes apply retroactively. A downloaded workbook is a snapshot, not an automatically updated report.
- Export a genuine .xlsx workbook with sheets matching the example: `Paises` and `reditos e remun`. Preserve useful labels and formulas for totals, showing incomplete values honestly: formulas must explicitly test for missing components because Excel SUM ignores blanks. Preserve the downloaded-file workflow and do not modify the supplied examples.
- Where a required input is missing, clearly warn before export and preserve blank values rather than inventing data.
- Keep the chosen property, reporting month and report-specific opening-day override isolated to avoid altering another property's report.

## Scope and approaches

Selected: import the payroll accounting workbook and store monthly aggregates, using the existing app's BI and Settings conventions. Alternative considered: derive payroll from Financial Documents; not selected because the example period does not reconcile and the relevant accounting components cannot be established reliably. No changes to guest records, financial documents, or external submissions are in scope.

## Verification

Test each property and month, leap-year opening days and override, current settings affecting past-month generation, allocation and rounding, VAT conversions, populated/zero/blank payroll cells, month replacement and unaffected months, import validation and atomicity, missing-source warnings, access control, and export structure. Compare representative October results to both supplied workbooks and document differences rather than forcing a match. Existing residency classification remains unchanged at the user's request.
