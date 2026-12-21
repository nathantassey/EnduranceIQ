# EnduranceIQ — Technical Formula Notebook

**Model 1 | Version 1.0 | Nathan Tassey**

## Purpose and scope

I developed EnduranceIQ to turn daily running and wellness observations into useful training summaries. The workbook combines segment-level running records, a daily journal, weekly aggregation, historical goals, and a selected-week dashboard. This notebook documents the mathematical reasoning behind the formulas, explains why I used each Excel function, and records the design decisions that emerged during development.

This reference follows the final release workbook (`EnduranceIQ_Demo.xlsx`), rather than earlier versions of my personal workbook. Formula examples are shown using their first applicable row; fill-down formulas adjust relative references. Excel's internal compatibility prefix `_xlfn.` is omitted for readability. The workbook has fixed source ranges: Run Log rows 2–1001, Daily Journal rows 2–1000, Weekly Summary rows 2–59, and a twelve-week Chart Data window in rows 2–13. No formulas in the workbook were modified while preparing this reference.

## 1. Workbook architecture and notation

The Run Log uses one row per running segment. Date and Order in Day identify a segment; the Daily Journal uses one row per calendar date. Both input sheets calculate a Monday week-starting date, which is the common grouping key. The Weekly Summary has one row per Monday and is the main calculation layer. The Dashboard retrieves metrics for the selected week in B4, and Chart Data retrieves a twelve-week history. Settings and User Guide provide configuration and instructions.

**Relative and absolute references:** `A2` moves when a formula is copied. `$A2` fixes the column but allows the row to move; `$A$2` fixes both. Absolute source ranges prevent the first observations from falling out of the calculation when formulas are filled down.

**Missing data:** `""` is an empty text result, not necessarily a physically empty cell. A measured zero differs from an unavailable observation. `IFERROR` hides calculation errors; it should not be interpreted as a validation test. `NA()` intentionally produces `#N/A` in chart helper cells so absent observations are not represented as zero. Actual plotted gaps depend on Excel's chart settings.

**Units:** miles, decimal minutes, decimal hours, beats per minute, and arbitrary units (AU) of perceived workload. Ratios are stored as decimals and displayed as percentages. A pace such as 7:30 is a time duration, not the decimal number 7.30.

## 2. Run Log formulas

| Column | Field | Role |
|---|---|---|
| A–D | Date, Session, Order in Day, Workout Type | Inputs |
| E–F | Distance (mi), Duration (min) | Inputs |
| G | Pace (/mi) | Calculated |
| H | RPE | Input |
| I | Training Load | Calculated |
| J–K | Avg HR, Intensity | Inputs |
| L–M | Week Starting, 7-Day Mileage | Calculated |
| N–O | Easy Minutes, Quality Minutes | Inputs |
| P | Minutes Check | Calculated |

### G2 — Average pace

```excel
=IFERROR(F2/E2/1440,"")
```

`F2/E2` divides the duration in minutes by distance in miles, yielding minutes per mile. Excel stores times as fractions of a day, so dividing by 1,440 (24 × 60 minutes) converts the number of minutes **to a fraction of a day**. Format the result as minutes and seconds. For a 60-minute, 8-mile run, the pace is 7.5 minutes per mile, displayed as 7:30. `IFERROR` returns empty text if the division fails (for example, a zero or blank distance). It does not guarantee that all inputs are valid.

### I2 — Training load

```excel
=IF(OR(F2="",H2=""),"",F2*H2)
```

The syntax of `IF` is `IF(logical_test,value_if_true,value_if_false)`. `OR(F2="",H2="")` evaluates to TRUE if either duration or RPE (rating of perceived exertion) is missing. In that case, the result is blank. Only when **both** inputs are present does the formula multiply duration by RPE. For example, 60 minutes × RPE 3 = 180 AU. A numeric zero is not the same as an absent observation. The score is a descriptive perceived-workload measure, not a calibrated injury probability. Because warmups, main workouts and cooldowns may occupy separate rows, the weekly sum is segment-based rather than necessarily equivalent to whole-session RPE × duration.

### L2 — Monday week-starting date

```excel
=IF(A2="","",A2-WEEKDAY(A2,2)+1)
```

`WEEKDAY(A2,2)` converts a date to a day-of-week number using return type 2: Monday = 1, Tuesday = 2, ..., Sunday = 7. The second argument selects the numbering convention; it does not indicate that a date is Wednesday. Excel dates are serial numbers measured in days. Subtracting the weekday index and adding one shifts any date back to its Monday. For Wednesday October 28, 2026, the index is 3, so the formula subtracts 2 days and returns October 26. Every observation from Monday to Sunday receives the same key, making weekly grouping independent of row order.

### M2 — Seven-day rolling mileage

```excel
=IF(A2="","",SUMIFS($E$2:$E$1001,$A$2:$A$1001,">="&A2-6,$A$2:$A$1001,"<="&A2))
```

This introduces conditional aggregation: performing an operation on observations meeting specified criteria. `SUMIFS(sum_range,criteria_range1,criteria1,criteria_range2,criteria2,...)` adds a value only when all criteria are satisfied. The sum range is distance in E; the two criteria use the dates in A. The ampersand `&` joins the comparison operator with the calculated date serial. `">="&A2-6` sets the inclusive lower boundary; `"<="&A2` sets the inclusive upper boundary. For October 28, the interval is October 22–28, seven calendar days. All segments on any qualifying date count, even if the log is sorted by pace rather than date. The metric is an end-of-date total, not an intraday running total: segments on the same date receive the same value. A rest day without a Run Log row has no separate rolling-mileage observation.

### P2 — Minutes reconciliation check

```excel
=IF(COUNT(F2,N2,O2)<3,"",IF(ABS(F2-N2-O2)<0.01,"OK","CHECK"))
```

`COUNT(F2,N2,O2)` counts numeric inputs in the three duration cells. If fewer than three are numeric, the check is blank. Otherwise `ABS(F2-N2-O2)` measures the absolute discrepancy between total duration and the sum of easy and quality minutes. A discrepancy strictly below 0.01 minute returns `OK`; otherwise `CHECK`. For example, 60 total minutes, 45 easy and 15 quality yields zero discrepancy. The tolerance helps avoid floating-point rounding artifacts. It does not establish that intensity was classified correctly or that individual values are nonnegative.

### Run Log — data-quality controls

**Duplicate Date + Order in Day (C2:C103 in the release file):**

```excel
=AND($A2<>"",$C2<>"",COUNTIFS($A$2:$A$1001,$A2,$C$2:$C$1001,$C2)>1)
```

`AND` requires every condition to be true. The first two conditions exclude rows missing a date or order. `COUNTIFS` counts rows with the same date and order; a count greater than one identifies a duplicate composite key. A warmup may be order 1 and the race order 2, with a cooldown order 3. Reusing order 1 on a different day is valid. The rule highlights duplicates; it does not block them. Sort by date descending and order ascending to restore chronological display within each date.

**Minutes-check warning (P2:P103):** `=$P2="CHECK"` highlights mismatched duration totals. The weekly Intensity Issues metric also detects missing checks for positive-distance records.

The release file stores list validation for Session (Single/AM/PM), Workout Type (including Warmup and Cooldown), and Intensity (Easy/Quality/Mixed). The earlier notebook's RPE warning rule checked missing RPE, not out-of-range RPE, and is not present in this release. RPE should be entered on the intended 1–10 scale; numeric enforcement would require a separate validation rule. The saved conditional-formatting applied ranges are narrower than the source ranges; verify their extension when adding table rows.

## 3. Daily Journal formulas

| Column | Field |
|---|---|
| A | Date |
| B | Sleep Hours (decimal hours) |
| C | Sleep Quality (optional) |
| D | Soreness |
| E | Pain Areas |
| F | Pain Severity |
| G | Stress (0–10) |
| H | Journal Notes |
| I | Week Starting |

### I2 — Monday week-starting date

```excel
=IF(A2="","",A2-WEEKDAY(A2,2)+1)
```

The same Monday-key logic as the Run Log ensures wellness data can be aggregated by the same training weeks. Journal entries are independent of running records, allowing sleep and wellness to be recorded on rest days. For example, 8 hours 15 minutes is 8.25 decimal hours.

### Duplicate journal date (A2:A85 in the release file)

```excel
=AND($A2<>"",COUNTIF($A$2:$A$1000,$A2)>1)
```

`COUNTIF` counts occurrences of a date. More than one occurrence flags a duplicate. It does not prevent entry. The one-record-per-day assumption matters because repeated dates inflate sleep counts and weight averages toward duplicated observations. Sleep Quality is optional; its list contains Poor, Fair, Good and Great. A remembered subjective rating is not required for recording sleep duration.

## 4. Weekly Summary formulas

Column A contains Monday dates. D (Planned Mileage) and E (Planned Time in minutes) are the editable weekly targets, placed beside the actual totals in B and C. They are not calculated formulas. G (Logged Segments) serves as the control for many training metrics. This design preserves historical targets and distinguishes weeks with no recorded running from weeks with data. A deliberately logged zero-mile week is not distinguishable from an unlogged week under this convention.

### B2 — Total weekly mileage

```excel
=IF($G2="","",SUMIFS('Run Log'!$E$2:$E$1001,'Run Log'!$L$2:$L$1001,$A2))
```

`SUMIFS` adds Run Log distances (E) whose Monday key (L) matches A2. The outer IF displays blank when G2 has no logged positive-distance segments. This is the weekly sum of distances, regardless of sorting or the number of runs per day.

### C2 — Total time on feet (minutes)

```excel
=IF($G2="","",SUMIFS('Run Log'!$F$2:$F$1001,'Run Log'!$L$2:$L$1001,$A2))
```

The same conditional aggregation sums Run Log durations (F) for the matching week. Using minutes as the calculation unit keeps time-goal comparisons consistent.

### F2 — Time on feet (hours)

```excel
=IF($G2="","",C2/60)
```

Divide the weekly minutes in C2 by 60. The G2 check keeps a week with no running data blank. 450 minutes equals 7.5 hours.

### G2 — Logged segments

```excel
=IF(OR($A2>TODAY(),COUNTIFS('Run Log'!$L$2:$L$1001,$A2,'Run Log'!$E$2:$E$1001,">0")=0),"",COUNTIFS('Run Log'!$L$2:$L$1001,$A2,'Run Log'!$E$2:$E$1001,">0"))
```

`COUNTIFS` counts rows whose week key equals A2 **and** whose distance is greater than zero. `TODAY()` returns the current date. A2 > TODAY() identifies future weeks, not the current week. The outer IF suppresses future weeks and weeks with zero qualifying records. This is a count of logged segments, not unique run days or whole training sessions.

### H2 — Longest run

```excel
=IF($G2="","",MAXIFS('Run Log'!$E$2:$E$1001,'Run Log'!$L$2:$L$1001,$A2))
```

`MAXIFS(max_range,criteria_range1,criteria1,...)` returns the maximum distance among segments matching the selected week. It is the longest single logged segment, not necessarily the total distance of a multi-segment workout.

### I2 — Weekly training load

```excel
=IF($G2="","",SUMIFS('Run Log'!$I$2:$I$1001,'Run Log'!$L$2:$L$1001,$A2))
```

Sum the segment workload scores in Run Log I for the week. Missing RPE produces a missing segment workload, which contributes nothing to the sum; consult Missing RPE before interpreting total workload.

### J2 — Easy minutes

```excel
=IF($G2="","",SUMIFS('Run Log'!$N$2:$N$1001,'Run Log'!$L$2:$L$1001,$A2))
```

Sum Run Log N for the week. All qualifying durations classified as easy contribute to the total.

### K2 — Quality minutes

```excel
=IF($G2="","",SUMIFS('Run Log'!$O$2:$O$1001,'Run Log'!$L$2:$L$1001,$A2))
```

Sum Run Log O for the week. The fixed ranges start at row 2, so sorting the Run Log cannot cause the first activity to be excluded.

### L2 — Easy running percentage

```excel
=IFERROR(J2/(J2+K2),"")
```

Divide weekly easy minutes by all classified minutes, J2 + K2. For 400 easy and 50 quality minutes, the result is 400/450 = 88.89%. A zero denominator or missing inputs causing an error returns blank; a zero numerator with a positive denominator is valid. This is a time share, not a share of mileage or number of sessions.

### M2 — Quality running percentage

```excel
=IFERROR(K2/(J2+K2),"")
```

Divide quality minutes by the same total. In the example above, 50/450 = 11.11%. The two percentages add to 100% when there are classified minutes. The minutes check is needed to establish agreement with total duration.

### N2 — Average segment RPE

```excel
=IFERROR(SUMIFS('Run Log'!$H$2:$H$1001,'Run Log'!$L$2:$L$1001,$A2,'Run Log'!$F$2:$F$1001,">0")/COUNTIFS('Run Log'!$L$2:$L$1001,$A2,'Run Log'!$F$2:$F$1001,">0",'Run Log'!$H$2:$H$1001,">0"),"")
```

The numerator uses SUMIFS to sum RPE values for the matching week with positive duration. The denominator counts matching records with positive duration and positive RPE. Their quotient is the unweighted arithmetic mean for valid positive RPE entries; a 20-minute segment and a 90-minute segment have equal weight. This is not a duration-weighted RPE. The numerator does not independently filter negative RPE, so invalid negative inputs could distort the result; use valid positive RPE scores. The historical workbook used AVERAGEIFS instead.

### O2 — Intensity issues

```excel
=IF($G2="","",COUNTIFS('Run Log'!$L$2:$L$1001,$A2,'Run Log'!$E$2:$E$1001,">0",'Run Log'!$P$2:$P$1001,"<>OK"))
```

Count positive-distance segments in the week whose Minutes Check is not `OK`. This includes reconciliation failures and incomplete checks. It is a data-quality warning, not a training-intensity or injury-risk measure.

### P2 — Missing RPE

```excel
=IF($G2="","",COUNTIFS('Run Log'!$L$2:$L$1001,$A2,'Run Log'!$E$2:$E$1001,">0",'Run Log'!$H$2:$H$1001,""))
```

Count positive-distance segments in the week whose RPE cell is blank or matches empty text. It does not count all invalid numeric scores.

### Q2 — Data status

```excel
=IF($G2="","",IF(AND(O2=0,P2=0),"Complete","Review"))
```

`AND(O2=0,P2=0)` tests whether both warning counts are zero. Complete means these two checks passed; Review means at least one warning exists. It does not prove every activity was recorded or that the entire dataset is accurate.

### R2 — Longest run share

```excel
=IF(OR($G2="",B2=0),"",H2/B2)
```

Divide the largest logged segment (H2) by the weekly mileage (B2). A 15-mile long run in a 60-mile week represents 25% of mileage. This describes how concentrated training volume is; it is not sufficient to establish injury risk.

### S3 — Week-over-week mileage change

```excel
=IF(OR($G3="",$G2="",B2=0,$A3+6>=TODAY()),"",B3/B2-1)
```

The mathematical expression (current − previous)/previous simplifies to current/previous − 1. Both weeks must have running data, previous mileage must be nonzero, and the current week being compared must have ended. A3+6 is Sunday; the >=TODAY() test suppresses the calculation through Sunday, allowing it on Monday. Example: 60 to 66 miles produces +10%. This is a descriptive change, not a recommendation to increase training.

### T5 — Four-week moving average

```excel
=IF(OR(COUNT(B2:B5)<4,$A5+6>=TODAY()),"",AVERAGE(B2:B5))
```

COUNT(B2:B5) must find four numeric weekly totals, and the fourth week must be over. AVERAGE computes (M1+M2+M3+M4)/4. For 40, 45, 50 and 55 miles the result is 47.5 miles/week. Filling down shifts the four-row window. Missing weeks are not silently treated as zero; the first three rows have no four-week average.

### U2 — Mileage goal achievement

```excel
=IF(OR($G2="",NOT(ISNUMBER($D2)),$D2<=0),"",B2/$D2)
```

Divide B2, actual miles, by D2, planned miles for that week. ISNUMBER and the positive-goal check require a valid numeric target. If no running data or no valid goal exists, return blank. 60/65 = 92.31%. A value above 100% is possible and is not inherently desirable.

### V2 — Time goal achievement

```excel
=IF(OR($G2="",NOT(ISNUMBER($E2)),$E2<=0),"",C2/$E2)
```

Divide actual minutes C2 by planned minutes E2 using the same validity checks. 425/450 = 94.44%. The planned target is week-specific, so future target changes do not alter historical results.

### W2 — Days with journal notes

```excel
=IF(COUNTIF('Daily Journal'!$I$2:$I$1000,$A2)=0,"",COUNTIFS('Daily Journal'!$I$2:$I$1000,$A2,'Daily Journal'!$H$2:$H$1000,"<>"))
```

The first COUNTIF checks whether journal records exist for the Monday key. If none exist, return blank. Otherwise COUNTIFS counts matching rows with a nonempty Notes field (H). Thus a week with journal records but no written notes returns zero. This is a row count and represents distinct days only if the one-record-per-date convention is followed.

### X2 — Average sleep

```excel
=IFERROR(SUMIFS('Daily Journal'!$B$2:$B$1000,'Daily Journal'!$I$2:$I$1000,$A2,'Daily Journal'!$B$2:$B$1000,">0")/COUNTIFS('Daily Journal'!$I$2:$I$1000,$A2,'Daily Journal'!$B$2:$B$1000,">0"),"")
```

Sum positive recorded sleep hours for the week using SUMIFS, then divide by the number of positive observations using COUNTIFS. This is equivalent to averaging the qualifying values. Three recorded nights with 7, 8 and 9 hours produce 8 hours; the four unrecorded nights are excluded rather than assigned zero. IFERROR hides division by zero when no qualifying values exist. Zero sleep is excluded by design; the number of observations (Y) indicates coverage, not whether sleep was sufficient.

### Y2 — Sleep days logged

```excel
=IF(COUNTIF('Daily Journal'!$I$2:$I$1000,$A2)=0,"",COUNTIFS('Daily Journal'!$I$2:$I$1000,$A2,'Daily Journal'!$B$2:$B$1000,">0"))
```

If no journal records exist for the week, return blank. Otherwise count matching journal rows whose sleep duration is positive. A week with journal records but no sleep values returns zero. This count is the denominator supporting the average in X and is independent of running data.

### Z2 — Pain days

```excel
=IF(COUNTIFS('Daily Journal'!$I$2:$I$1000,$A2,'Daily Journal'!$F$2:$F$1000,"<>",'Daily Journal'!$F$2:$F$1000,">=0",'Daily Journal'!$F$2:$F$1000,"<=10")=0,"",COUNTIFS('Daily Journal'!$I$2:$I$1000,$A2,'Daily Journal'!$F$2:$F$1000,">0"))
```

The initial COUNTIFS requires the correct week and a nonempty severity between 0 and 10 inclusive. If no qualifying assessments exist, return blank. Otherwise count matching rows with severity greater than zero. A recorded zero indicates no pain, unlike an absent assessment. The second count does not impose the upper bound again, so the measure assumes scores are valid 0–10 inputs; the release does not contain numeric severity validation. It is descriptive and does not diagnose injury.

### Weekly Summary — conditional formatting

- Alternating row fill: `=MOD(ROW(),2)=0` checks whether the current row number is even. It is applied to selected summary ranges, with planned-target columns visually distinguished.
- Data-status warning: `=$Q2="Review"` highlights failed weekly checks.
- Mileage change rules: `=AND(ISNUMBER($S3),$S3>0)` and `=AND(ISNUMBER($S3),$S3<0)` distinguish positive and negative changes without treating blank text as a number. These are directional indicators rather than judgments about safe training increases.

## 5. Dashboard formulas

B4 is the user-selected Monday (an input in the saved release). B5 identifies the latest week containing running data; the two dates need not be identical. The Dashboard displays selected-week metrics, while the Chart Data sheet builds the historical window. The final release uses INDEX/MATCH for KPI retrieval, not the older XLOOKUP or TEXT-based display formulas.

### B5 — Most recent recorded week

```excel
=IF(COUNT('Weekly Summary'!$G$2:$G$59)=0,"",MAXIFS('Weekly Summary'!$A$2:$A$59,'Weekly Summary'!$G$2:$G$59,">0"))
```

COUNT determines whether any numeric logged-segment counts exist. If none exist, return blank. MAXIFS then retrieves the largest Monday date in Weekly Summary A among rows whose segment count G is greater than zero. Because Excel dates are serial numbers, the maximum is the most recent date.

### E4 — Selected-week status

```excel
=IF($B$4="","No data",IF(COUNTIFS('Weekly Summary'!$A$2:$A$59,$B$4,'Weekly Summary'!$G$2:$G$59,">0")=0,"No runs logged",IF($B$4+6>=TODAY(),"In progress","Completed")))
```

A blank B4 produces `No data`. COUNTIFS checks for the selected Monday and a positive logged-segment count. No matching record produces `No runs logged`. Otherwise, if the Sunday ending that week is today or later, it is `In progress`; after Sunday it is `Completed`. This distinguishes calendar completion from the Weekly Summary's data-quality status.

### H4 — Planned mileage display

```excel
=IF(OR($B$4="",SUMIF('Weekly Summary'!$A$2:$A$59,$B$4,'Weekly Summary'!$D$2:$D$59)<=0),"",SUMIF('Weekly Summary'!$A$2:$A$59,$B$4,'Weekly Summary'!$D$2:$D$59))
```

SUMIF(condition_range,criterion,sum_range) retrieves the planned mileage in Weekly Summary D for the selected date. Because every Monday has one row, conditional summation is equivalent to retrieving one matching value. The IF guard suppresses missing or nonpositive goals.

### J4 — Planned time display (hours)

```excel
=IF(OR($B$4="",SUMIF('Weekly Summary'!$A$2:$A$59,$B$4,'Weekly Summary'!$E$2:$E$59)<=0),"",SUMIF('Weekly Summary'!$A$2:$A$59,$B$4,'Weekly Summary'!$E$2:$E$59)/60)
```

The same lookup retrieves planned minutes from Weekly Summary E and divides by 60 to present hours. The historical goal remains stored in minutes.

### KPI lookup pattern — INDEX and MATCH

`MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)` finds the exact Monday and returns its position within the lookup range, not the worksheet row number. If the selected date is in row 13, MATCH returns 12 because the range starts at row 2. `INDEX(metric_range,position)` retrieves the metric at that position. `ISNUMBER` checks the returned value and preserves legitimate numeric zeros while suppressing nonnumeric results; `IFERROR` catches a missing exact match or other errors. Because INDEX can interpret a physically empty cell as zero, this relies on the summary formulas returning empty text for unavailable values. The KPI values remain numeric when valid; custom number formats can add units without turning numbers into text.

The following are the complete stored KPI formulas. They share the pattern described above; the source column changes with each metric.

### A8 — Weekly mileage

```excel
=IFERROR(IF($B$4="","",IF(ISNUMBER(INDEX('Weekly Summary'!$B$2:$B$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0))),INDEX('Weekly Summary'!$B$2:$B$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)),"")),"")
```

Source: Weekly Summary B, miles.

### E8 — Time on feet

```excel
=IFERROR(IF($B$4="","",IF(ISNUMBER(INDEX('Weekly Summary'!$F$2:$F$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0))),INDEX('Weekly Summary'!$F$2:$F$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)),"")),"")
```

Source: F, decimal hours.

### I8 — Training load

```excel
=IFERROR(IF($B$4="","",IF(ISNUMBER(INDEX('Weekly Summary'!$I$2:$I$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0))),INDEX('Weekly Summary'!$I$2:$I$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)),"")),"")
```

Source: I, arbitrary units.

### M8 — Longest run

```excel
=IFERROR(IF($B$4="","",IF(ISNUMBER(INDEX('Weekly Summary'!$H$2:$H$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0))),INDEX('Weekly Summary'!$H$2:$H$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)),"")),"")
```

Source: H, miles.

### A30 — Easy percentage

```excel
=IFERROR(IF($B$4="","",IF(ISNUMBER(INDEX('Weekly Summary'!$L$2:$L$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0))),INDEX('Weekly Summary'!$L$2:$L$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)),"")),"")
```

Source: L, share of classified minutes.

### E30 — Quality percentage

```excel
=IFERROR(IF($B$4="","",IF(ISNUMBER(INDEX('Weekly Summary'!$M$2:$M$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0))),INDEX('Weekly Summary'!$M$2:$M$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)),"")),"")
```

Source: M, share of classified minutes.

### I30 — Logged segments

```excel
=IFERROR(IF($B$4="","",IF(ISNUMBER(INDEX('Weekly Summary'!$G$2:$G$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0))),INDEX('Weekly Summary'!$G$2:$G$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)),"")),"")
```

Source: G, count of positive-distance segments.

### M30 — Longest run share

```excel
=IFERROR(IF($B$4="","",IF(ISNUMBER(INDEX('Weekly Summary'!$R$2:$R$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0))),INDEX('Weekly Summary'!$R$2:$R$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)),"")),"")
```

Source: R, longest segment divided by weekly mileage.

### A52 — Average sleep

```excel
=IFERROR(IF($B$4="","",IF(ISNUMBER(INDEX('Weekly Summary'!$X$2:$X$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0))),INDEX('Weekly Summary'!$X$2:$X$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)),"")),"")
```

Source: X, average of positive sleep hours.

### I52 — Mileage goal percentage

```excel
=IFERROR(IF($B$4="","",IF(ISNUMBER(INDEX('Weekly Summary'!$U$2:$U$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0))),INDEX('Weekly Summary'!$U$2:$U$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)),"")),"")
```

Source: U, actual miles divided by planned miles.

### M52 — Time goal percentage

```excel
=IFERROR(IF($B$4="","",IF(ISNUMBER(INDEX('Weekly Summary'!$V$2:$V$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0))),INDEX('Weekly Summary'!$V$2:$V$59,MATCH($B$4,'Weekly Summary'!$A$2:$A$59,0)),"")),"")
```

Source: V, actual minutes divided by planned minutes.

### E52 — Sleep logging completion

```excel
=IF($B$4="","",COUNTIFS('Daily Journal'!$I$2:$I$1000,$B$4,'Daily Journal'!$B$2:$B$1000,">0")&" / "&MIN(7,MAX(0,TODAY()-$B$4+1)))
```

COUNTIFS counts journal rows for the selected Monday with positive sleep hours. The ampersand joins the count with ` / ` and a denominator equal to MIN(7,MAX(0,TODAY()−B4+1)). On Wednesday of the selected week, the denominator is three. MAX prevents negative elapsed days and MIN caps the count at seven. A completed week with five logged nights displays 5 / 7. The denominator is elapsed calendar days, not hours slept. Future weeks can display 0 / 0; duplicate dates or future-dated entries may make the numerator misleading. This is a text display, not a numeric ratio.

## 6. Chart Data formulas

Chart Data is an intermediate calculation sheet. Its rows contain the selected week and eleven preceding Monday dates. It supplies the four charts in the release: mileage with four-week moving average; easy versus quality minutes; longest-run share; and average sleep. A training-load helper series is also calculated but not plotted in the four saved charts.

### A2 — Start of twelve-week window

```excel
=IF(Dashboard!$B$4="","",Dashboard!$B$4-77)
```

Subtract 77 days (11 × 7) from the selected Monday in Dashboard B4. Including both endpoints creates twelve weekly observations. If there is no selected date, return blank.

### A3 — Next weekly date

```excel
=IF(A2="","",A2+7)
```

Add seven days to the preceding Monday, preserving a blank when no preceding date exists. Fill down through A13; the final date equals the selected week.

### B2 — Weekly mileage series

```excel
=IF(OR($A2="",COUNTIFS('Weekly Summary'!$A$2:$A$59,$A2,'Weekly Summary'!$G$2:$G$59,">0")=0),NA(),SUMIFS('Weekly Summary'!$B$2:$B$59,'Weekly Summary'!$A$2:$A$59,$A2))
```

COUNTIFS verifies that the requested week exists and has positive logged segments. If the date is blank or there is no training record, return NA(). Otherwise SUMIFS retrieves mileage from Weekly Summary B. With a unique weekly date, summing the one matching value retrieves the metric. This avoids plotting unlogged weeks as zero miles.

### C2 — Training-load helper series

```excel
=IF(ISNA(B2),NA(),SUMIFS('Weekly Summary'!$I$2:$I$59,'Weekly Summary'!$A$2:$A$59,$A2))
```

ISNA(B2) propagates the missing-training-week marker. Otherwise SUMIFS retrieves training load from Weekly Summary I.

### D2 — Easy minutes series

```excel
=IF(ISNA(B2),NA(),SUMIFS('Weekly Summary'!$J$2:$J$59,'Weekly Summary'!$A$2:$A$59,$A2))
```

Same missing-data guard; retrieve Weekly Summary J.

### E2 — Quality minutes series

```excel
=IF(ISNA(B2),NA(),SUMIFS('Weekly Summary'!$K$2:$K$59,'Weekly Summary'!$A$2:$A$59,$A2))
```

Same guard; retrieve Weekly Summary K. Together these two series supply the stacked intensity chart.

### F2 — Four-week mileage average series

```excel
=IF(COUNTIFS('Weekly Summary'!$A$2:$A$59,$A2,'Weekly Summary'!$T$2:$T$59,">0")=0,NA(),SUMIFS('Weekly Summary'!$T$2:$T$59,'Weekly Summary'!$A$2:$A$59,$A2))
```

COUNTIFS requires the matching date and a positive moving average in Weekly Summary T. NA() is returned until an average is available. SUMIFS retrieves that precomputed moving average; no additional rolling calculation is performed here.

### G2 — Longest-run share series

```excel
=IF(ISNA(B2),NA(),SUMIFS('Weekly Summary'!$R$2:$R$59,'Weekly Summary'!$A$2:$A$59,$A2))
```

If B2 is NA, propagate NA. Otherwise retrieve the already-calculated ratio from Weekly Summary R. The division is performed in Weekly Summary, not again in Chart Data.

### H2 — Average sleep series

```excel
=IF(COUNTIFS('Weekly Summary'!$A$2:$A$59,$A2,'Weekly Summary'!$Y$2:$Y$59,">0")=0,NA(),SUMIFS('Weekly Summary'!$X$2:$X$59,'Weekly Summary'!$A$2:$A$59,$A2))
```

COUNTIFS requires the selected date and positive Sleep Days Logged in Weekly Summary Y. If no qualifying sleep observation exists, return NA(). Otherwise retrieve the average from X. This series is independent of running data, so a rest week can still contain a valid sleep observation.

## 7. Development history and interpretation

I began with individual run calculations, then added the Monday grouping key and conditional weekly aggregation. I introduced absolute ranges to prevent reference drift during fill-down and blank-return guards to keep missing weeks visually distinct. As the log evolved, I added Order in Day and separate warmup/cooldown workout types, which required distinguishing a logged segment from a whole training session. I replaced a single Settings goal with weekly planned targets so historical goal attainment remains meaningful. I also simplified wellness entry and added sleep coverage, journal counts, and pain-day calculations independently of training.

In the final release, planned goals moved to Weekly Summary D:E, the run-data control moved to G, and the derived columns were reorganized through Z. Dashboard KPI cells moved to rows 8, 30 and 52. Some earlier AVERAGEIFS and XLOOKUP formulas were replaced by conditional sum/count and INDEX/MATCH equivalents. This reference documents the formulas actually saved in the final version; the original dated notebook is useful as a private development history.

## 8. Validation and limitations

| Test | Expected result |
|---|---|
| 8 miles in 60 minutes, RPE 3 | 7:30 pace; 180 AU |
| Wednesday Oct 28, 2026 | Monday key Oct 26, 2026 |
| Two segments on the same date with order 1 | Both flagged as duplicate composite keys |
| 60 total, 45 easy, 15 quality | Minutes Check = OK |
| 60 total, 45 easy, 14 quality | Minutes Check = CHECK |
| 60 actual miles, 65 planned | 92.31% mileage attainment |
| 425 actual minutes, 450 planned | 94.44% time attainment |
| 7, 8, 9 hours recorded; four missing nights | Average = 8 hours; 3 observations |
| No pain assessment vs recorded severity zero | Blank vs 0 pain days |
| 40, 45, 50, 55 completed weekly miles | Four-week average = 47.5 |

These are illustrative acceptance-test cases. The release's independent weekly validation is documented separately in `validation.md`. Recheck behavior in desktop Excel, especially after adding records or changing the selected week.

**Known limitations:** fixed source ranges and finite weekly calendar; formula and conditional-formatting propagation should be verified as tables grow; a missing week cannot be distinguished from a fully logged zero-mile week; duplicate checks warn rather than prevent; numeric RPE and pain bounds are intended input conventions, not enforced by stored validation in the release; training load is subjective and segment-based; sleep averages reflect recorded positive durations only. The Settings B3 note still mentions the old X:Y goal location; use D:E as indicated in the current User Guide and actual formulas. The Settings description says twelve weeks, while the release has an additional week with a running record. These are documentation/label discrepancies, not changes to the calculations. The demo should be reviewed for privacy before public publication.

The project is designed for descriptive analytics and self-monitoring, not medical diagnosis, prediction of injury, or automated training prescriptions.
