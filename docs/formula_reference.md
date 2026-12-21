# Formula reference — weekly goals

The Weekly Summary groups data by Monday-starting weeks. The two green input columns are D (Planned Mileage) and E (Planned Time in minutes). B and C contain actual mileage and minutes; G contains logged segments.

## Mileage attainment (U2)

```excel
=IF(OR($G2="",NOT(ISNUMBER($D2)),$D2<=0),"",B2/$D2)
```

`OR` checks whether the week lacks records, the goal is nonnumeric, or the goal is nonpositive. `IF` returns a blank if any check is true; otherwise it divides actual mileage by the week's planned mileage. `$D2` keeps the goal column fixed while the row changes. Percentage formatting expresses the ratio as percent.

## Time attainment (V2)

```excel
=IF(OR($G2="",NOT(ISNUMBER($E2)),$E2<=0),"",C2/$E2)
```

The same logic applies, using minutes for both actual and planned time. Ratios can exceed 100%; that is an observation, not a recommendation to exceed training targets.

## Dashboard selection

The Dashboard uses the date in B4 to select the matching Weekly Summary row. `MATCH(...,0)` finds the exact Monday's relative position. `INDEX` retrieves the corresponding value. Target displays use `SUMIF` on the unique weekly date, and the time target is divided by 60 for display in hours. Unavailable goal results are blank.

## Other metrics

- `WEEKDAY(date,2)` maps Monday to 1 and Sunday to 7. Subtracting this result minus one returns the Monday.
- `SUMIFS` aggregates rows only when each criterion is satisfied; `COUNTIFS` counts such rows.
- Seven-day rolling mileage uses an inclusive date window from the run date minus six days through that run date, independent of sorting.
- Pace is duration divided by distance and by 1440 to convert minutes per mile into an Excel day fraction.
- Segment workload is duration multiplied by recorded RPE; weekly load sums these values.
- Four-week moving averages require four numeric weekly totals and a completed week.
- Missing chart values use `NA()` rather than implying zero training or sleep.
