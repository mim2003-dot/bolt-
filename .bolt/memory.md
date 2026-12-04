# Project memory

## Product intent & audience

- Booking/calendar management app with a tabular calendar grid ("шахматка") and an analytics/reporting view.
- Users create bookings manually; bookings also sync via iCal; bookings appear as colored diamonds in the calendar grid.
- UI language is Russian.

## Brand personality & voice

- Direct, technical, fix-oriented communication in Russian.

## Visual design & UX direction

- Calendar grid uses diamond-shaped markers ("ромбы") for bookings; new manually-added bookings are green.
- Report view is a modal containing charts, tables, and filters; fully isolated from the calendar layer.
- Layering rule: report modal z-index always above calendar; diamonds constrained to calendar grid, never overflow into other views/modals (explicit stacking-context isolation).
- Apartment labels in report table and bars in "Nights by apartments" chart use the apartment's original color set by the user; thin borders added to light shades for visibility.
- Month chart uses the app's standard blue color.

## Decisions, constraints & rationale

- Nights are counted per month by actual stay dates, not attributed entirely to the check-in month (a booking spanning Jan 28–Feb 3 contributes 4 nights to January, 2 to February). Applies to both manual and iCal bookings.
- Report filters include a source filter ("Все источники", "Ручные", "iCal") affecting stats, charts, table, and export.
- Report export switched from CSV to Excel (.xlsx), button labeled «Скачать Excel»: per-column autofilter dropdowns in the header row (CSV cannot store filters), preset readable column widths (квартира, гость, заезд, выезд, ночей, источник, примечание). Export includes only rows visible on screen per active month/apartment/source filters.
- Earlier fix: diamond overflow over the report modal was resolved via layer isolation; build verified.

## Open questions & assumptions

- Assumption: report colors must match apartment colors as originally created — confirm behavior if user later edits an apartment's color.
- Open: whether manually-entered bookings should be visually distinct (green) only briefly or permanently.