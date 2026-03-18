# Excel Compatibility Notes

Read this file only when workbook parsing fails, the file is not a normal `.xlsx`, or the user explicitly cares about Windows Excel behavior.

## Supported formats

`scripts/excel_analysis_helper.py` supports these workbook types:

- `.xlsx`, `.xlsm`, `.xltx`, `.xltm`: preferred. Read with `openpyxl`.
- `.xls`: requires `xlrd`. If unavailable, ask the user to open the file in Excel and save it as `.xlsx`.
- `.xlsb`: requires `pyxlsb`. If unavailable, ask the user to save or export the sheet as `.xlsx` or `.csv`.
- `.ods`: requires `odfpy`. If unavailable, ask the user to export as `.xlsx`.

## Windows-first guidance

- Prefer asking the user for an `.xlsx` copy created by Microsoft Excel on Windows. This is the most reliable input for the helper script.
- When the workbook includes formulas, remember that Python readers usually rely on cached values saved in the file. If the workbook was not recalculated and saved by Excel, formula cells may appear stale or even blank/`NaN`. Ask the user to open the workbook in Excel, recalculate, save, and retry.
- If the workbook contains merged title rows or decorative headers, do not trust row 1 blindly. Run `inspect` first and confirm the header row before summarizing.
- Hidden sheets still appear in workbook metadata. If several sheets look similar, ask the user which sheet is authoritative.
- If the workbook uses localized display formats, trust the underlying cell values instead of the visual formatting shown in Excel.

## Cross-platform expectations

- macOS and Linux can read the same `.xlsx` files as long as the required Python package is present.
- The helper writes UTF-8 JSON/TXT and CSV files. For the final `.txt`, `save_txt_report.py` defaults to `utf-8-sig` and Windows line endings so the result opens cleanly in Notepad and most editors.
- Paths with spaces are safe if quoted with double quotes.

## When to ask the user for a different file

Ask for a resaved `.xlsx` or exported `.csv` when:

- The workbook is `.xls`, `.xlsb`, or `.ods` and the matching reader package is unavailable.
- The workbook is extremely large and only one sheet or one subset matters.
- Formula results are missing, stale, or inconsistent with what the user sees in Excel.
- The workbook is visually complex and the real header row cannot be confirmed from inspection output.
