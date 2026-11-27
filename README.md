# GAP Analysis: how the Summary is calculated

This folder explains how **"GAP Analysis Apr22~May22.xlsb"** produces its Summary sheet, and contains a small tool that rebuilds the same analysis from a new monthly "Repaired Already" report.

Original files are never changed. Everything new goes into the `output` folder.

---

## 1. Quick answers

| Question | Answer |
|---|---|
| Are there macros (VBA)? | **No.** The workbook has no macro code at all (checked inside the file: there is no `vbaProject.bin`, and Excel reports `HasVBProject = False`). |
| Are there formulas on the data sheet? | **No.** Every cell on the `GAP Analysis` sheet is a typed or pasted value. The helper columns A to Z were clearly calculated once with formulas and then pasted as values, so the formulas themselves are gone. I worked them out from the data (see section 3) and checked them against all 117,959 rows. |
| Where do the Summary numbers come from? | Two **pivot tables** on the Summary sheet, plus simple "divide by total" formulas next to them (section 4). |
| Are hidden columns processed? | **Yes.** Everything is read whether it is hidden or not. Hidden on the data sheet: J (RMA Approval Delay), V to X (Standard Reason, Section, Age), AG to AI (Customer Group, Dealer Name, City), AW to AX (Customer Complaint, Booked in Remarks), BA to BB (Symptom Confirmed, Technician). On Summary, columns AA to AM are hidden, and that is where the "total jobs" pivot sits (section 4). No sheets and no rows are hidden. |
| Can the whole thing be recalculated from the raw report? | **Almost.** Everything except the *delay reason* can be recalculated exactly. The delay reason was assigned by a person (or came from another file), so it cannot be derived from the report (section 5). |

---

## 2. What is in the original workbook

| Sheet | What it is |
|---|---|
| **GAP Analysis** | One row per repair job (117,959 rows, Apr and May 2022). Columns A to Z are helper columns that were added to the raw report. Columns AA to DD (82 columns) are the raw "Repaired Already" report exactly as downloaded. |
| **Summary** | Two pivot tables built on the GAP Analysis sheet, plus percentage formulas. Three slicers (Region, Product category, Branch) are attached but nothing is filtered by them. |
| **Remarks** | Reference lists only, with no formulas: (a) every delay reason and the group it belongs to, (b) which two dates each "delay" column subtracts. |

---

## 3. The helper columns (A to Z) on the GAP Analysis sheet

All "dates" below are the raw report's date-and-time columns. A difference between two dates is in **days** (so 0.5 = 12 hours).

| Col | Name | How it is calculated | Confidence |
|---|---|---|---|
| A | **Month** | Month and year of *Repair Completed Date*, shown like `Apr-22`. | Exact (117,959 of 117,959 rows) |
| B | **Age** | Copy of *Total TAT* from the raw report. This equals (*Repair Completed* day − *Booked In* day) + 1, so a job booked and finished on the same day has Age 1. | Exact |
| C | **KPI2** | Age bucket: 1 to 4 → `1-4D`; 5 to 7 → `5-7D`; 8 to 13 → `8-13D`; 14 or more → `>13D`. | Exact |
| D | Allocation Delay | Allocation Date − Booked In Date | Exact |
| E | Begin Repair Delay | Begin Repair date − Allocation Date | Exact |
| F | Estimate Creation Delay | First Estimate creation Date − Begin Repair date | Exact |
| G | Estimate Processing Delay | Last Estimate Processing Date − First Estimate creation Date | Exact |
| H | Part Request Delay | Part Request date − Last Estimate Processing Date | Exact |
| I | Delay by ASC Store PIC | ASC PO Date − Part Request date *(the Remarks sheet says "− Begin Repair Date", but the data shows Part Request date)* | Exact |
| J | RMA Approval Delay | Always empty | — |
| K | Total Order Delay | ASC PO Date − Begin Repair date | Exact |
| L | Newsis to SAP Delay | SAP Order Date − ASC PO Date | Exact |
| M | Part Invoice Delay | Part Invoice Date − SAP Order Date | Exact |
| N | Logistics Delay | GRN Date − Part Invoice Date | Exact |
| O | Repair Delay | Repair Completed Date − GRN Date | Exact except 35 rows (0.03%) where the original shows 0 for no visible reason; these jobs have very old GRN dates. Does not affect the Summary. |
| P | Part Discription | The raw *PART DESC*, or `-` when it is empty. | Exact |
| Q | Rep | Copy of the raw *REP* code (repair action code, e.g. `60`, `9A`). | Exact |
| R | Rep Defination | Name of the Rep code, from a lookup list that is **not inside the workbook**. I rebuilt the list from the data (35 codes). | Exact for known codes |
| S | Job Closer (Status) | Completed / Cancelled / NPU / Exchange, also looked up from the Rep code. | Exact for known codes |
| T, U | Part Type, Job Closer Type | MSL / NMSL / NPU / Cancel. Depends on a parts master list (which parts are "MSL" stock) that is not in the workbook. **Not rebuilt.** Not used by the Summary. | Unknown |
| V, W, X | Standard Reason, Section, Age | A first-pass delay reason per late job. It roughly follows "which step took longest" but not as a fixed rule. **Not rebuilt.** Not used by the Summary. | Hand-assigned |
| Y | **Final Standard Reason-2** | Reason group: `01.Parts Delay`, `02.Operational Delay` or `03.Others`. **Used by the Summary.** | Hand-assigned |
| Z | **Final Section for Delay--2** | The detailed delay reason, e.g. "Part Supply Delay - Due to Courier". Matches column W for about 92% of the jobs the Summary counts; the rest were changed or cleared on review. **Used by the Summary.** | Hand-assigned |

**Rules for empty or negative results in D to O.** If either date is empty, the delay is 0. If the result is negative, it becomes 0. There is one quirk: for *Part Invoice Delay* and *Logistics Delay*, a small negative (less than half a day, which happens when the invoice date has no time of day) is **kept**, and only bigger negatives become 0.

---

## 3a. Formulas for the columns the tool adds to a new month's report

The tool adds columns **A to W** in front of the raw report. Below, each one is written as an Excel-style formula.

**How to read these formulas:** `[Column Name]` means "the value in the column with this heading on the same row". The tool finds every column **by its heading, not by its position**. So if a future report has its columns in a different order, nothing changes. Upper/lower case and extra spaces in headings are ignored too.

| Col | New column | Formula / logic |
|---|---|---|
| A | Month | `=TEXT([Repair Completed Date],"mmm-yy")` → e.g. `Apr-26` |
| B | Age | `=[Total TAT]`. If Total TAT is empty: `=INT([Repair Completed Date])-INT([Booked In Date])+1` |
| C | KPI2 | `=IF(B2<=4,"1-4D",IF(B2<=7,"5-7D",IF(B2<=13,"8-13D",">13D")))` |
| D | Allocation Delay | `=IF(OR([Allocation Date]="",[Booked In Date]=""),0,MAX(0,[Allocation Date]-[Booked In Date]))` |
| E | Begin Repair Delay | same pattern with `[Begin Repair date]-[Allocation Date]` |
| F | Estimate Creation Delay | same pattern with `[First Estimate creation Date]-[Begin Repair date]` |
| G | Estimate Processing Delay | same pattern with `[Last Estimate Processing Date]-[First Estimate creation Date]` |
| H | Part Request Delay | same pattern with `[Part Request date]-[Last Estimate Processing Date]` |
| I | Delay by ASC Store PIC | same pattern with `[ASC PO Date]-[Part Request date]` |
| J | RMA Approval Delay | left empty (empty in the 2022 file too) |
| K | Total Order Delay | same pattern with `[ASC PO Date]-[Begin Repair date]` |
| L | Newsis to SAP Delay | same pattern with `[SAP Order Date]-[ASC PO Date]` |
| M | Part Invoice Delay | `=IF(OR([Part Invoice Date]="",[SAP Order Date]=""),0,IF([Part Invoice Date]-[SAP Order Date]<=-0.5,0,[Part Invoice Date]-[SAP Order Date]))` |
| N | Logistics Delay | like M, with `[GRN Date]-[Part Invoice Date]` |
| O | Repair Delay | same pattern as D, with `[Repair Completed Date]-[GRN Date]` |
| P | Part Discription | `=IF(TRIM([PART DESC])="","-",[PART DESC])` |
| Q | Rep | `=[REP]` |
| R | Rep Defination | `=VLOOKUP(Q2,RepTable,2,FALSE)`, using the Rep table below |
| S | Job Closer (Status) | `=VLOOKUP(Q2,RepTable,3,FALSE)`, using the Rep table below |
| T | Final Standard Reason-2 | `=VLOOKUP(U2,ReasonGroups,2,FALSE)`, using the reason → group list from the Remarks tab (01.Parts Delay / 02.Operational Delay / 03.Others) |
| U | Final Section for Delay--2 | Only for in-scope jobs (W = "Yes") that took more than 4 days, and not repair-transferred. The reason comes from the rules learned from 2022 (section 5). Otherwise empty. |
| V | Longest Delay Step | The name of the column among D–I and L–O with the largest value. `-` if all are 0. Helpful when reviewing a reason. |
| W | In Summary Scope | `=IF(AND([Sequence]=1,ISNA(MATCH(Q2,{"69","70","80","81","90","91","9B"},0)),OR([Service Type]="Home Service",[Service Type]="Walk in Service")),"Yes","No")` |

Dates in the raw report are stored as real Excel dates, so subtracting two of them gives days (with fractions for hours).

**Rep table** (from the 2022 file; Rep → definition → job closer status):

| Rep | Definition | Status | | Rep | Definition | Status |
|---|---|---|---|---|---|---|
| 60 | REPLACEMENT | Completed | | 81 | RETURNED WITHOUT REPAIR | Cancelled |
| 61 | ELECTRICAL ADJUSTMENT | NPU | | 82 | #N/A | Completed |
| 62 | MECHANICAL ADJUSTMENT | Completed | | 83 | PREVENTIVE ACTION W/O PARTS REPLACED | Completed |
| 63 | CLEANING | NPU | | 90 | PROVIDE CONNECTION SETUP | Completed |
| 64 | REPLACEMENT | Completed | | 91 | ASSIST PRODUCT SETTING UP | NPU |
| 65 | RESOLDERING / TOUCH UP SOLDER | NPU | | 9A | SET PRODUCT EXCHANGE (PE) | Exchange |
| 66 | REPAIRED ELECTRICAL / MECHANICAL PART | NPU | | 9B | REFURBISHING / RECONDITIONING | Exchange |
| 67 | REMOVED COMPONENT(S) | NPU | | 9C | PRODUCT EXCHANGE, REPAIR TOO EXPENSIVE | Exchange |
| 68 | ADDED COMPONENT(S) | Completed | | 9D | PRODUCT EXCHANGE, TOO MANY VISITS/REPAIRS | Exchange |
| 69 | EXPLANATION FOR CUSTOMER | NPU | | 9E | PRODUCT EXCHANGE, PARTS NOT AVAILABLE | Exchange |
| 6A | REFITTING, PUT BACK IN POSITION | NPU | | 9F | PRODUCT EXCHANGE, IMPOSSIBLE TO REPAIR | Exchange |
| 6B | SPECIFICATION MEASUREMENT | NPU | | 9G | PRODUCT EXCHANGE, PARTS NOT AVAILABLE | Exchange |
| 6C | MAINTENANCE | Completed | | 9H | PRODUCT EXCHANGE (ON REQUEST OF MANUFACTURER) | Exchange |
| 6D | SOFTWARE CORRECTION | NPU | | 9J | PRODUCT ACCESSORY EXCHANGE | Completed |
| 6E | SOFTWARE UPGRADE | NPU | | 9M | Refund | Exchange |
| 6F | - | NPU | | 22 | #N/A (new code) | #N/A |
| 70 | FUNCTIONAL / SPECFICATIONS CHECK | NPU | | 0T | #N/A (new code) | #N/A |
| 7W | COST ESTIMATION WITH PARTS | Completed | | 7X | COST ESTIMATION WITHOUT PARTS | Completed |
| 80 | COST ESTIMATION REFUSED | Cancelled | | | | |

**Columns the tool needs** (it stops with a clear message, naming any close match it finds, if one is missing): Sequence, REP, Service Type, Total TAT, Booked In Date, Allocation Date, Begin Repair date, First Estimate creation Date, Last Estimate Processing Date, Part Request date, ASC PO Date, SAP Order Date, Part Invoice Date, GRN Date, Repair Completed Date, PART DESC, PARTNO, Appointment Date, Reservation Create Date, Latest Estimate Status, Warranty Type, Job ID, Region, ASC Name, Product category name. All other columns are optional and are carried through as they are.

**Tested:** I shuffled the column order of the Apr-26 report at random and ran the tool again. The new columns, the carried-over data and every Summary number came out identical. Renaming *GRN Date* to *GRN Dt* stops the run with the message "missing column GRN Date (similar: grn dt)".

---

## 4. How the Summary sheet is calculated

### Which jobs are counted ("in scope")
Both pivots count only rows where:
1. **Sequence = 1** (the first visit or record of a job), and
2. **Rep is not** `69, 70, 80, 81, 90, 91, 9B`. These are explanation, functional check, cost estimate refused, returned without repair, connection setup, product setting up, and refurbish.

Every row is counted (it is a count of jobs, not a sum).

### Small table on the right (cells AB10:AE15): total jobs
Number of in-scope jobs per month in each Age bucket. For example, Apr-22 has 19,646 jobs in 1-4D, 4,016 in 5-7D, 3,004 in 8-13D and 1,403 in >13D, which makes **28,069** jobs in total. That total is the **denominator** for every percentage.

### Main table (C10:L29): late jobs by reason
- **Rows** are the delay reason group (column Y), with the detailed reason (column Z) under it.
- **Columns** are Month, then Age bucket **5-7D, 8-13D, >13D** (on-time 1-4D jobs are hidden).
- Each cell is the number of in-scope jobs with that reason, month and bucket.
- Jobs with an empty reason are hidden.
- "FY22 YTM" (row 29) is the grand total of the rows above.

### Percentages (M12:U29)
`count in the cell ÷ total in-scope jobs for that month`. Example: M12 = `D12 / AC15` = 2,370 ÷ 28,069 = **8.4%** of all April jobs were late because of parts delay, finishing in 5-7 days.

### Bottom line (row 30)
- **TAT Lose >4D** = late jobs **that have a reason** ÷ all jobs (Apr-22: 8,155 ÷ 28,069 = 29.05%).
- **TAT Achieve 1-4D** = 100% − TAT Lose (Apr-22: 70.95%).

> **Something to know:** late jobs *without* a reason are left out of "TAT Lose". In Apr-22 there were 8,423 late in-scope jobs, but only 8,155 had a reason. So the true on-time rate was **70.0%**, not 70.95% (May-22: 70.3% vs 71.38%). The new output shows both numbers.

---

## 5. What cannot be calculated: the delay reason

Columns Y and Z (the reason) drive the whole reason breakdown. They were filled in by people, not by a formula. Even very detailed rules never match them perfectly: on a month the rules have not seen, they top out at about 87–89% agreement. That suggests part of the choice was a judgement call.

**How the tool guesses the reason (learned from 2022).** As you suggested, the reason is worked out from the date and time columns. I gave a learning method the 16,902 late jobs from Apr-22 and May-22, together with the reason a person had picked for each. It found the rules that best reproduce those choices, using:
- how long each step took (allocation, begin repair, estimate creation and approval, part request, PO, SAP order, part invoice, courier/GRN, repair completion);
- which of those dates exist at all (for example, no part request date usually means no parts were ordered);
- appointment timing (*Appointment Date* − *Reservation Create Date*, and *Booked In Date* − *Appointment Date*);
- the job's closure type (Completed, Exchange or NPU), its total age, service type, warranty type and estimate status.

The result is a set of yes/no questions, up to 12 deep, stored in `gap_reason_rules.py`. The first questions are:
1. **Was a part requested** (is *Part Request date* filled)?
   - **No, and the job was an exchange** → mostly *Product Exchange Delay*.
   - **No, not an exchange:** did estimate approval (*Estimate Processing Delay*) take more than about 2.3 days? → mostly *Delay due to customer - Estimate approval*. Otherwise the begin-repair, repair-completion and estimate-creation steps are checked.
   - **Yes:** did *Part Invoice Delay* take more than about 2.5 days? If not, the courier step (*Logistics Delay*) and repair step decide between *Part Supply Delay - Due to Courier*, *Part Supply Delay & Repair Delay*, *Part Allocated From MSL Stock…* and so on. If it did, a courier step over 2.5 days points to *Part Supply & Courier Delay*, otherwise *Part Supply Delay*.

Deeper questions refine these answers. Every rule in the file notes how many 2022 jobs it covered and how often it was right.

**How good is the guess?**

| Test | Result |
|---|---|
| Learn from April 2022 only, then guess May 2022 | **85.5%** of jobs get the same reason the person chose |
| Learn from May, guess April | **87.9%** |
| Reason totals on the Summary (May-22) | Each reason row is close; overall about **6%** of jobs land in a different row. Group totals (Parts / Operational / Others) are within about 7%. |
| Same rules over both 2022 months | 89.8% |

Good at: courier delay, part supply delay, product exchange, customer estimate approval, begin repair delay and Newsis delay (90%+). Weaker at: repair completion delay, store PIC order delay, ASC-created estimate delay (roughly 45–65%), and allocation delay (too few examples to learn from).

**The Excel output itself carries no notes or markers.** It looks like a normal team report, so remember this caveat when you share it: the reason split (columns T and U, and the reason rows of the Summary) is an estimate. If someone types a real reason over an estimated one, the Summary updates after Data > Refresh All. **The totals and on-time percentages do not depend on reasons and are exact.**

**What about the Remarks tab?** I checked it fully: there are no hidden cells, comments or shapes. It contains two lists, and the tool already uses both:
- reason name → reason group (for example "Part Supply Delay" → "01.Parts Delay"), used to fill *Final Standard Reason-2*;
- delay step → the two dates it subtracts, used for columns D to O.

It does **not** say which reason a particular job gets, which is why the learned rules above are needed.

---

## 6. The new month: RepairedAlreadyReport1777749498692419.xls

Output: **`output/GAP Analysis Apr26.xlsx`**
- **Summary** sheet: styled like the 2022 Summary. It is a real pivot table with the same filters as the 2022 file (Sequence = 1, Rep exclusions, plus Service Type = Home/Walk-in), the same colours, % block, "FY26 YTM" totals and TAT Lose/Achieve rows. Extra row *TAT Achieve 1-4D (All Jobs)* = 1-4D jobs ÷ all jobs, which also counts late jobs without a reason (section 4). Slicers: Region, ASC Name and Product category. *Branch* is not in the new report, so ASC Name is used instead. The total-jobs pivot is in hidden columns, as in 2022.
- **Summary (Formula)** sheet: the same numbers built independently with `COUNTIFS`, so the pivot can be checked. Both give identical results for Apr-26.
- **GAP Analysis** sheet: the new columns A to W (section 3a) followed by the raw report. Headers are coloured as in the 2022 file.

Result for **Apr-26** (repairs completed in April 2026):

| | Value |
|---|---|
| Jobs in scope | 6,950 |
| Late (more than 4 days) | 2,160 (993 in 5-7D, 749 in 8-13D, 418 in >13D) |
| **TAT Achieve 1-4D (true)** | **68.92%** |
| TAT Lose using the original method (reason must exist) | 29.70% *(depends on guessed reasons)* |
| Late jobs by reason group (estimated) | Parts Delay 1,126 (16.2%) · Operational Delay 515 (7.4%) · Others 423 (6.1%) |

### Differences between this file and the Apr22~May22 file (important)
| Difference | What I did |
|---|---|
| **Format.** The ".xls" is really a Unicode tab-separated text export with a "Confidential" first line. Dates are text such as `2026-04-09 16:54:21`. | The tool reads this format directly. |
| **Only North region** (28,211 rows). The old file covered all regions. | Nothing. Just be aware when comparing. |
| **Includes Installation, Demo, Refurbish and DIY jobs.** The old file only had Home Service and Walk in Service. Installations are almost all on time (Rep 68, about 9,900 jobs). | **Confirmed by you:** only Home Service and Walk in Service are counted. (With the others included, the on-time rate would have been 86%.) |
| **15 new columns** (Repair Transfer…, ASC Level, Warehouse, Job Closure Application…, Membership Type) and **4 missing** (Branch, Customer Require Quick Repair, the two "Can not…" reasons, Lot No.). | Kept as they are. Branch is only used by a slicer, so nothing breaks. |
| **New Rep codes `22` (22 rows) and `0T` (36 rows)** not in the old lookup. | **Confirmed by you: counted.** 23 of these jobs are in scope (most are DIY Accessory or Refurbish, so they drop out). Their definition shows `#N/A`, as an unknown code does in an Excel lookup. |

---

## 7. What changes every month (for automation)

1. **Input file name** (e.g. `RepairedAlreadyReport<number>.xls`): pass it to the tool.
2. **Month(s) covered**: taken automatically from *Repair Completed Date*.
3. **Column order** can change freely: the tool finds columns **by heading**, not position (tested, section 3a). Extra or removed columns are fine, as long as the needed columns listed in section 3a keep their names. If one is renamed, the run stops and says which one.
4. **New Rep codes**: add them to `REP_LOOKUP` in `gap_process.py` and, if needed, to `EXCLUDED_REP`.
5. **Delay reasons**: guessed automatically by the learned rules (section 5). If real reasons become available for any month, the rules can be re-learned with `gap_learn_reasons.py` so they keep improving.
6. **Region / service type mix** of the download (see above).

## 8. How to run it

### Run on a new PC (one-time setup)
1. **Windows with Microsoft Excel (desktop)** installed. Excel builds the report. Word is only needed to rebuild the Word README.
2. **Install Python 3** (version 3.8 or newer) from <https://www.python.org/downloads/>. In the installer, **tick "Add python.exe to PATH"**, then click *Install Now*.
3. **No extra packages are needed.** The scripts use only what comes with Python, so `requirements.txt` is empty and `pip install` is not required.
4. **Copy these files** into one folder on the new PC (for example `C:\GAP`):
   `run.bat`, `gap_process.py`, `gap_reason_rules.py`, `gap_build_xlsx.ps1`, `gap_summary_pivot.ps1`.
   Optional: `README.md` / `README.docx`, `md_to_docx.ps1`, `gap_learn_reasons.py`, `requirements.txt`.

### Every month
1. Put the new `RepairedAlreadyReport….xls` in that folder.
2. **Double-click `run.bat`.** It picks the newest `RepairedAlreadyReport*.xls` in the folder. You can also drag any report file onto `run.bat`.
3. Wait about a minute. The window shows the headline numbers, then `Done:` with the file name.
4. The report is saved in the `output` folder as `GAP Analysis <Month><Year>.xlsx` (e.g. `GAP Analysis Apr26.xlsx`). An existing file is never overwritten. A second run makes `… (2).xlsx`.

If a needed column is missing from the report, the window says which one (with the closest match it found) and stops. Nothing is written in that case.

**Manual commands** (what `run.bat` does), from the folder in a Command Prompt:
```
python gap_process.py "RepairedAlreadyReport<number>.xls" output\work output
powershell -NoProfile -ExecutionPolicy Bypass -File gap_build_xlsx.ps1 output\work "output\GAP Analysis Apr26.xlsx"
```
The second step refuses to overwrite an existing file.

**Tested:** I copied only the five files above plus the April report into an empty folder and ran `run.bat`. It used the standard Windows PowerShell 5.1 and produced the same report (6,950 jobs, 68.92%).

| File | Purpose |
|---|---|
| `run.bat` | Double-click runner (both steps, picks the newest report, never overwrites). |
| `requirements.txt` | States that no extra Python packages are needed. |
| `gap_process.py` | Reads the raw report and adds the helper columns. All rules from section 3 are written here, with comments. |
| `gap_build_xlsx.ps1` | Opens the result in Excel and adds the Summary sheet with formulas, then saves an .xlsx file. |
| `gap_reason_rules.py` | The learned delay-reason rules (section 5), written out as plain yes/no questions. |
| `gap_learn_reasons.py` | Re-learns those rules from a month whose real reasons are known. |
| `gap_summary_pivot.ps1` | Builds the 2022-style pivot Summary (called by `gap_build_xlsx.ps1`). |
| `md_to_docx.ps1` | Makes `README.docx` from this README (via Word). |
| `output/work/` | Intermediate files (a tab-separated data file and a check file). Safe to delete. |

**Verification done:** running the same rules on the Apr22~May22 raw columns reproduces every helper column (except the 35 Repair Delay cells noted above) and **every number in the original Summary**: totals 28,069 and 28,543, and the YTM row 3,929 / 2,893 / 1,333 / 4,016 / 2,767 / 1,385.
