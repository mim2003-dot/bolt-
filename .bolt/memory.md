# Project memory

## Product intent & audience

- Booking/calendar management app with a tabular calendar grid ("шахматка") and an analytics/reporting view.
- Bookings are created manually and also sync via iCal; bookings appear as colored diamonds in the calendar grid.
- Excel report export includes: «Сводка», «Детализация» sheets, a native Excel stacked bar chart, and autofilter headers.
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

- Nights are counted per month by actual stay dates, not attributed entirely to check-in month (Jan 28–Feb 3 booking → 4 nights January, 2 February). Applies to manual and iCal bookings; implemented both in UI stats and Excel export.
- Report filters: month, apartment, and source («Все источники», «Ручные», «iCal») affecting stats, charts, table, and export.
- Excel export (.xlsx, button «Скачать Excel») instead of CSV: per-column autofilter dropdowns, preset readable column widths (квартира, гость, заезд, выезд, ночей, источник, примечание). Export includes only rows visible per active filters.
- «Сводка» sheet: no single aggregate column — month-by-month breakdown table with «Итого» row and header autofilters; live formulas referencing «Детализация», month-split night counting preserved; «Итого» recalculates over visible (filtered) months only.
- Export embeds a native Excel stacked bar chart (months on X axis, one series per apartment, height = nights) built on a hidden calculation matrix with live formulas so it updates on recalc. Limitation: the xlsx library can't create charts, so the chart is appended via direct Excel-standard means — user should verify it renders in their Excel.
- Known past bug patterns: async chart insertion not awaited; matrix formula referencing wrong header row — both fixed and verified on a test file.

## Open questions & assumptions

- Assumption: report colors match apartment colors as originally created — confirm behavior if user edits an apartment's color later.
- Open: whether manually-entered bookings stay visually distinct (green) permanently or only briefly.
- Open: confirm the appended native Excel chart renders correctly in the user's Excel version.