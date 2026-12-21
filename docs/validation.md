# Validation — version 1.0

The following totals were independently recomputed from the input records in the latest demonstration workbook and compared against its saved weekly results.

| Week starting | Miles | Minutes | RPE load (AU) | Quality min | Avg sleep (h) | Segments |
|---|---:|---:|---:|---:|---:|---:|
| 2026-09-21 | 35.01 | 276.25 | 1036.00 | 32.00 | 8.07 | 8 |
| 2026-09-28 | 44.63 | 328.25 | 1232.25 | 34.25 | 7.96 | 8 |
| 2026-10-05 | 41.52 | 332.25 | 1248.00 | 38.25 | 7.79 | 8 |
| 2026-10-12 | 32.31 | 265.25 | 918.00 | 16.25 | 8.18 | 8 |
| 2026-10-19 | 45.82 | 366.75 | 1380.75 | 42.75 | 7.93 | 8 |
| 2026-10-26 | 37.01 | 288.50 | 948.25 | 42.50 | 7.86 | 9 |
| 2026-11-02 | 49.91 | 398.50 | 1493.50 | 45.75 | 7.86 | 8 |
| 2026-11-09 | 38.29 | 306.50 | 1067.00 | 19.75 | 7.79 | 8 |
| 2026-11-16 | 53.81 | 429.00 | 1580.50 | 49.25 | 7.89 | 9 |
| 2026-11-23 | 63.86 | 491.50 | 1752.50 | 50.75 | 7.54 | 9 |
| 2026-11-30 | 66.90 | 452.00 | 1585.25 | 40.50 | 7.75 | 8 |
| 2026-12-07 | 57.57 | 412.32 | 1678.45 | 96.33 | 8.07 | 10 |
| 2026-12-14 | 4.00 | 30.00 | 30.00 | 0.00 | — | 1 |

## Checks performed

- 102 unique date/order combinations and 84 unique journal dates.
- All 102 saved Minutes Check results are OK.
- Weekly mileage, duration, training load, quality minutes, recorded segment counts and sleep averages match independent calculations for all weeks with data.
- Mileage and time goal ratios agree with the corresponding weekly inputs in columns D and E; weeks without positive targets remain blank.
- No broken `#REF!` formula references remain. Three intentional `#N/A` chart-data results precede sufficient four-week history.
- Seven worksheets, two tables and four chart definitions are present in the exported file.

## Desktop Excel acceptance tests

1. Select December 7, 2026 in Dashboard B4. Expected mileage: 57.57; actual time: 412.32 minutes; planned mileage: 33; planned time: 265 minutes; goal attainment: 174.5% and 155.6%, respectively.
2. Select September 21, 2026; goal attainment should show 97.2% mileage and 95.3% time (one decimal place; display rounding may vary).
3. Select December 14, 2026. Goals and goal percentages should be blank because no targets were entered.
4. In a temporary copy, change a target in D or E and confirm the summary and dashboard respond. Restore the original sample values afterward.
5. Inspect all charts, dropdowns, and new-row formula propagation in desktop Excel. This export has not been opened in desktop Excel by the assistant.
6. Before publication, verify that all records are safe to share and use Excel's Document Inspector to review hidden content and metadata.
