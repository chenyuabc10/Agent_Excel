---
name: analyze-excel-to-txt
description: Analyze Excel workbook data and save the final findings as a `.txt` report. Use when the user asks to inspect or compare Excel/spreadsheet/workbook data, summarize KPIs, compare brands/products/regions/time periods, explain trends, or produce a structured text report from `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls`, `.xlsb`, or `.ods` files. This skill is especially useful when the agent should first inspect sheets and headers, ask concise multiple-choice clarifying questions if scope or metric definitions are ambiguous, then generate a reliable analysis package and write the final report to `.txt`.
---

# Analyze Excel to TXT

## Overview

Use this skill to turn an Excel workbook into a reliable, source-backed analysis report. The workflow is intentionally explicit so a weaker model can inspect the workbook first, resolve ambiguity with a short multiple-choice question, compute the needed aggregates, and then save the final report as a `.txt` file.

## Core Workflow

Follow this sequence every time. Do not skip directly to interpretation.

1. Confirm the workbook path and the analysis objective.
2. Run `scripts/excel_analysis_helper.py inspect` on the workbook.
3. Read the generated workbook profile before deciding anything about sheets, headers, dates, brands, or KPIs.
4. If anything important is ambiguous, ask one concise question with 2-3 options. Put the recommended option first.
5. Run `scripts/excel_analysis_helper.py summarize` with explicit sheet, filters, grouping, and metric formulas.
6. Read the generated `summary.txt` and `grouped_metrics.csv`.
7. Write the final report using the required section structure.
8. Save the final report with `scripts/save_txt_report.py`.

Never invent missing formulas, business definitions, or date scopes. Ask, or state the assumption explicitly.

## Quick Start

Inspect the workbook first:

```bash
python3 scripts/excel_analysis_helper.py inspect "/path/to/data.xlsx" --output-dir "/tmp/excel_inspect"
```

Then summarize one sheet:

```bash
python3 scripts/excel_analysis_helper.py summarize "/path/to/data.xlsx" \
  --sheet "KPI_Detail" \
  --header-row 2 \
  --filter "Date == 2025-08-26" \
  --filter "Brand in HUAWEI|XIAOMI" \
  --group-by "Brand" \
  --metric "count:sample_count" \
  --metric "ratio:Voice connection rate=Answer Count/Request Count" \
  --metric "ratio:Voice drop rate=Drop Count/Connected Count" \
  --output-dir "/tmp/excel_summary"
```

Save the final report:

```bash
python3 scripts/save_txt_report.py "/path/to/final_report.txt" --input "/path/to/draft_report.txt"
```

## Clarification Rules

Ask a clarification question when any of these are unclear:

- Which sheet is the source of truth.
- Which row is the real header row.
- Which date range or snapshot date should be used.
- Which dimension should be compared.
- How a KPI should be defined from numerator and denominator columns.

Ask only the highest-impact unresolved question first.

Use this structure:

```text
I need one confirmation before I continue:
Question: Which sheet should be treated as the main analysis table?
1. KPI_Detail (Recommended): has complete date, brand, and KPI fields.
2. Daily_Summary: faster if you only want already-aggregated KPIs.
3. Raw_Log: only use this for event-level drill-down.
```

Good option design rules:

- Use 2-3 options, not more.
- Make the recommended option explicit.
- Explain the tradeoff of each option in one short phrase.
- If the user already implied the answer, do not ask again.

## How to Use `excel_analysis_helper.py`

### `inspect`

Purpose:

- Detect sheet names.
- Guess likely header rows.
- Identify candidate dimensions, metrics, and date columns.
- Produce a readable workbook profile for the next step.

Outputs in `--output-dir`:

- `workbook_profile.json`
- `workbook_profile.txt`

Key facts to read from the output:

- `sheet_names`
- `recommended_questions`
- Per-sheet `header_row_guess_1_based`
- Per-sheet `candidate_dimensions`
- Per-sheet `candidate_metrics`
- Per-sheet `date_columns`

If parsing fails, read [references/excel-compatibility.md](references/excel-compatibility.md).

### `summarize`

Purpose:

- Load one sheet.
- Apply deterministic filters.
- Group by one or more dimensions.
- Compute count, sum, mean, min, max, distinct count, or ratio metrics.
- Emit a compact analysis pack for interpretation.

Outputs in `--output-dir`:

- `grouped_metrics.csv`
- `summary.json`
- `summary.txt`
- `filtered_preview.csv`
- `filtered_data.csv` when the filtered result is not too large

Supported filter syntax:

- `Brand in HUAWEI|XIAOMI`
- `Date == 2025-08-26`
- `Region contains east`
- `MOS >= 3.5`
- `Date between 2025-08-01|2025-08-31`

Supported metric syntax:

- `count`
- `count:sample_count`
- `sum:Request Count`
- `mean:MOS`
- `min:RSRP`
- `max:RSRQ`
- `nunique:Cell Name`
- `ratio:Voice connection rate=Answer Count/Request Count`

Ratio metrics are aggregated as `sum(numerator) / sum(denominator)`. This is the correct default for KPI rates. Do not replace it with a mean of row-level percentages unless the user explicitly asks for that.

## Interpretation Rules

Base the narrative only on inspected or aggregated outputs.

Always cover these items in the final report:

- Analysis process
- Core conclusions
- Trend interpretation
- Action suggestions

When the workbook lacks a requested dimension:

- Say it is unavailable.
- Say whether you excluded it or used a fallback.
- Do not imply that the data existed.

When comparing entities such as brands, models, cells, or regions:

- Report the data scope first.
- Show the KPI formula definitions if they are derived from numerator/denominator fields.
- Quantify the delta, ideally in percentage points for rate metrics.
- Distinguish clearly between meaningful gaps and near-parity.

Before writing the final report, read [references/report-blueprint.md](references/report-blueprint.md).

## Huawei and Xiaomi Example

For a request such as "Please comprehensively analyze the performance of HUAWEI and XIAOMI":

1. Inspect the workbook.
2. Confirm the main sheet if multiple non-empty sheets exist.
3. Confirm the snapshot date if the workbook spans multiple days.
4. Run `summarize` with brand and date filters.
5. Define the KPI formulas explicitly, for example:
   - `ratio:Voice connection rate=Answer Count/Request Count`
   - `ratio:Voice drop rate=Drop Count/Connected Count`
   - `ratio:Uplink MOS degradation share=Poor UL MOS Samples/Total UL MOS Samples`
   - `ratio:Downlink MOS degradation share=Poor DL MOS Samples/Total DL MOS Samples`
6. Write a report with:
   - `Scope`
   - `Analysis Process`
   - `Core Conclusions`
   - `Trend Interpretation`
   - `Action Suggestions`
7. Save the final narrative as `.txt`.

## Reliability Rules

- Prefer `.xlsx` inputs when possible.
- Treat formula cells cautiously; Python readers depend on cached values saved in the workbook.
- If the helper says multiple sheets or header rows are plausible, do not guess silently.
- If filters remove all rows, stop and correct the scope instead of fabricating a report.
- If the user asks for something unsupported by the workbook, say so directly.

## Resources

- `scripts/excel_analysis_helper.py`: inspect and summarize workbook data.
- `scripts/save_txt_report.py`: save the final narrative as a Windows-friendly `.txt`.
- `references/excel-compatibility.md`: read when file type, formulas, or OS compatibility matters.
- `references/report-blueprint.md`: read before drafting the final report.
