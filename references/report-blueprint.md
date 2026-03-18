# Report Blueprint

Read this file before writing the final report, especially if the user wants a Chinese business-style analysis similar to a Huawei/Xiaomi comparison.

## Mandatory report sections

Always include these sections in the final `.txt` report:

1. `Scope`
2. `Analysis Process`
3. `Core Conclusions`
4. `Trend Interpretation`
5. `Action Suggestions`

If a dimension is unavailable, state that explicitly instead of pretending it exists.

## Clarifying question pattern

When the request is ambiguous, ask one short question at a time and provide 2-3 options. Put the recommended option first.

Example:

```text
I need one confirmation before I continue:
Question: Which sheet should be treated as the main analysis table?
1. KPI_Detail (Recommended): has the complete brand/date/device fields and supports drill-down.
2. Daily_Summary: faster if you only need the aggregated KPIs.
3. Raw_Log: only use this if you want event-level troubleshooting.
```

Good topics for clarification:

- Which sheet is authoritative.
- Which date range should be analyzed.
- Which dimension should be compared: brand, model, region, cell, or version.
- How a KPI should be defined if numerator/denominator columns are unclear.

## Report skeleton

```text
Scope:
[Data scope, date range, business scope, filters, sample size, and any exclusions]

Analysis Process:
[What sheet was used, what filters were applied, which formulas were used, which fields were missing]

Core Conclusions:
[A short summary plus a small comparison table when appropriate]

Trend Interpretation:
[Explain what is improving, worsening, flat, or structurally different]

Action Suggestions:
1. [Action]
2. [Action]
3. [Action]
```

## Huawei/Xiaomi style example

```text
Scope: Based on the full device-level dataset for 2025-08-26, focus on VoLTE voice service and compare HUAWEI and XIAOMI end-to-end experience.

Analysis Process: Lock the data scope to the single day 2025-08-26, filter the workbook to HUAWEI and XIAOMI only, and keep 17,064 valid samples. Video-related fields have no valid samples on that day, so video experience is excluded from this report.

Metric definitions:
Voice connection rate = Answer count / Request count
Voice drop rate = Drop count / Connected count
Uplink MOS degradation share = Poor uplink MOS samples / Total uplink MOS samples
Downlink MOS degradation share = Poor downlink MOS samples / Total downlink MOS samples

Core Conclusions:
HUAWEI vs XIAOMI KPI comparison
Metric                    HUAWEI   XIAOMI   Delta (X - H)
Voice connection rate     73.59%   75.00%   +1.41 pp
Voice drop rate           6.02%    5.80%    -0.22 pp
Uplink MOS degradation    4.97%    4.95%    -0.02 pp
Downlink MOS degradation  5.20%    5.19%    -0.01 pp

Trend Interpretation:
Connection setup: XIAOMI leads on connection rate, and the gap is user-perceptible.
Call retention: both brands keep drop rate below 6.1%, while XIAOMI still has a slight edge.
Voice quality: uplink and downlink MOS degradation are nearly identical, which suggests similar RF performance.

Action Suggestions:
1. Drill down to the cell level for HUAWEI samples and confirm whether weak coverage or interference drives the lower connection rate.
2. Review terminal logs and chipset/software versions to check whether Invite timeout is concentrated on specific builds.
3. Keep monitoring later dates for usable video fields and add the video comparison once the data becomes available.
```
