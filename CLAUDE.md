# excel_accelerator: monthly GAP Analysis (repair TAT) summary

Goal: turn each month's raw "RepairedAlreadyReport<n>.xls" into the GAP Analysis workbook (data + Summary), as in "GAP Analysis Apr22~May22.xlsb". README.md (and README.docx) explains every calculation for non-technical readers.

## Rules
- Never modify or overwrite input files. Outputs go to `output/`. `gap_build_xlsx.ps1` refuses to overwrite.
- Ask the user before installing software. Current toolchain: Python 3.12 stdlib only (no pandas/openpyxl) plus Excel/Word via COM from PowerShell.
- The .xlsb may be open in Excel (locked). Copy it to a temp folder before reading.
- Mark anything guessed as a guess, both in outputs and in replies.

## Pipeline
1. `python gap_process.py "<report>.xls" output\work`
2. `pwsh gap_build_xlsx.ps1 output\work "output\GAP Analysis <MonYY>.xlsx"`
3. After any README change: `pwsh md_to_docx.ps1 README.md README.docx`

## Business rules (confirmed by the user, 2026-11-27)
- In scope: Sequence = 1, Rep not in 69/70/80/81/90/91/9B, Service Type in {Home Service, Walk in Service}. Installation/Demo/Refurbish/DIY are excluded.
- New Rep codes 22 and 0T ARE counted (definition still unknown).
- Month = month of Repair Completed Date; Age = Total TAT; buckets 1-4D / 5-7D / 8-13D / >13D.
- Percentages are divided by all in-scope jobs of that month. The original "TAT Lose" only counts late jobs that have a reason. The output shows that figure and the true figure.

## Open issue
- The delay reason per job ("Final Section for Delay--2") is hand-assigned in 2022. Per the user (2026-11-27), it is guessed from the date/time columns: gap_reason_rules.py is a 12-level decision tree learned from 2022 (gap_learn_reasons.py). It is ~86% right per job on an unseen month and ~6% net misallocation on Summary rows. Always label it GUESS.

## Gotchas
- Raw report = UTF-16 tab text, "Confidential" first line, a BOM on every line, dates as "YYYY-MM-DD HH:MM:SS".
- COUNTIFS criterion ">13D" is a comparison. Use "=>13D" for an exact match.
- PowerShell variables are case-insensitive ($m overwrites $M).
- Part Invoice and Logistics delays keep negatives above -0.5 days; other delay steps are floored at 0.

- Summary sheet = real pivot styled like the 2022 file (gap_summary_pivot.ps1); 'Check (formulas)' sheet = COUNTIFS cross-check. Both must agree. Slicers: Region, ASC Name (user's choice, since Branch is missing in new reports), Product category.
- Rep codes 22 and 0T: user said leave them as they are (counted, definition unknown).
- If the user has an output .xlsx open, it is locked. Write a new name (e.g. v2) rather than closing their Excel.

- User (2026-11-27): the Excel output must look like a normal team report. No notes, "GUESS" markers, AI-style remarks or comments in the workbook. Caveats go in README only. Unknown Rep codes show "#N/A".
- Columns are matched by heading (case/space-insensitive), never by position. gap_process.REQUIRED lists the needed ones; a missing one stops the run with a "similar:" hint. Verified with a shuffled-column copy.
- README section 3a holds the Excel-style formula for every added column (A-W). Keep it in sync with gap_process.py, and regenerate the Word copy with md_to_docx.ps1.
- run.bat = one-click runner (newest RepairedAlreadyReport*.xls or drag-and-drop; picks a free output name via gap_process.py's 3rd arg). Tested on Windows PowerShell 5.1 in a clean folder. Keep .ps1 files ASCII-only and pass absolute paths to Excel (relative paths resolve against Excel's folder).
