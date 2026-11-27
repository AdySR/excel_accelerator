---
name: gap-monthly
description: Run the monthly GAP Analysis (repair TAT summary) on a new RepairedAlreadyReport file in C:\apps\dev\excel_accelerator. Use when the user drops a new monthly report or asks to regenerate the GAP Analysis / TAT summary.
---

# Monthly GAP Analysis run

Read `CLAUDE.md` and `README.md` in the project folder first. They hold the confirmed business rules.

0. Quickest path: run `run.bat` (it does steps 2 and 4). Use the steps below when checking or debugging.
1. Find the new raw report (`RepairedAlreadyReport*.xls`). Never modify it.
2. Run `python -I gap_process.py "<report>" output\work` and read the printed check:
   - Month(s) found, jobs in scope, delayed, TAT achieve %.
   - "Rep codes not in lookup". If any appear, ask the user whether to count them, then add them to `REP_LOOKUP` (and to `EXCLUDED_REP` if excluded).
3. Compare the report's columns with the previous month (new or missing columns, region coverage, service types). Report any differences.
4. Build: `pwsh gap_build_xlsx.ps1 output\work "output\GAP Analysis <MonYY>.xlsx"`. Pick a new name rather than overwriting (the user often has the last one open). Keep the workbook free of notes and markers.
5. Read the Summary back via Excel COM and check that the bucket counts add up to the total delayed count.
6. Tell the user the headline numbers. Say in chat (not in the workbook) that the reason split is an estimate from the learned rules.
7. If the rules changed, update README.md, regenerate README.docx with `md_to_docx.ps1`, and update CLAUDE.md.


