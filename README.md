# EnduranceIQ

An Excel-based endurance training and wellness analytics workbook designed to turn daily running records into interpretable weekly training summaries and interactive performance dashboards.

## Overview

EnduranceIQ combines a session-level running log with a daily wellness journal and week-specific training goals. It was developed as an independent Excel analytics project, with emphasis on data quality, conditional aggregation, time-series analysis and usable visualizations.

<img width="959" height="395" alt="dashboard" src="screenshots/dashboard.png" />
<img width="916" height="395" alt="run_log" src="screenshots/run_log.png" />
<img width="959" height="397" alt="weekly_summary" src="screenshots/weekly_summary.png" />

## Demo

Open `EnduranceIQ_Demo.xlsx` in Microsoft Excel for Windows (Microsoft 365 recommended). This demonstration is intended to contain sample data only. The private training workbook is not part of this release.

The demonstration contains 102 logged running segments across 13 training weeks (September 21–December 20, 2026) and 84 daily wellness records. The final week contains a single run and no recorded sleep.

## Features

- Run Log: distance, duration, pace, RPE, heart rate, intensity, and same-day session order.
- Weekly Summary: mileage, time on feet, session-RPE workload, longest run, rolling trends, goal attainment and wellness measures.
- Daily Journal: sleep duration, optional subjective observations, soreness, pain and written notes.
- Dashboard: select a Monday to view the corresponding week's KPIs and a 12-week chart window.
- Settings: consistent categories for workout type, session and intensity.
- Chart Data: formula-driven plotting ranges; missing observations are represented by intentional `#N/A` values.
- User Guide: basic instructions and metric definitions.

## Getting started

1. Download the demo workbook and open in desktop Excel.
2. On Dashboard, enter a week-starting Monday in B4 (Week of).
3. Explore Run Log and Daily Journal, then review Weekly Summary. Enter the weekly planned mileage in column D and planned time in minutes in column E (green cells). Goal attainment is calculated in columns U and V.
4. For personal use, save a separate copy, clear demonstration input records without deleting calculated columns, reset weekly dates and goals as needed, and verify table expansion and formulas when entering new records. This demo's aggregation formulas cover Run Log rows 2–1001 and Daily Journal rows 2–1000; extend those ranges if you exceed that capacity.

## Methodology

| Metric | Calculation |
|---|---|
| Pace | Running minutes / miles; displayed as minutes:seconds per mile |
| Session-RPE load | Duration in minutes × RPE |
| Weekly mileage | Sum of mileage for the selected Monday–Sunday period |
| Rolling mileage | Sum of distances across the seven calendar days ending on each run date |
| Quality share | Quality minutes / classified running minutes |
| Mileage goal attainment | Actual weekly mileage / planned weekly mileage |
| Time goal attainment | Actual weekly minutes / planned weekly minutes |
| Four-week average | Arithmetic mean of four consecutive completed weeks with recorded mileage |
| Average sleep | Mean of recorded positive sleep durations for the selected week |

Logged segments may include warmups and cooldowns, so segment count does not necessarily equal the number of complete workouts. Segment-level workload is not equivalent to a single whole-session RPE rating. The workbook is a descriptive analytics tool, not a validated injury-risk or medical decision model.

## Documentation

- [Technical formula notebook](EnduranceIQ_Formula_Notebook.md) — detailed explanations of the workbook formulas, design decisions, and development process.
- [Formula reference](docs/formula_reference.md) — concise reference for the calculation logic.
- [Validation report](docs/validation.md) — expected totals and independent calculation checks.

## Project status

Version 1.0. Formula references and cached totals have been checked against the current workbook inputs. Desktop Excel visual and interaction checks are recommended before publication.
