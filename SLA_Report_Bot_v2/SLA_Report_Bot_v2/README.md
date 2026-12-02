# SLA Report Bot v2

Turns **any** ticket, complaint, incident or work-order file (CSV, TSV, TXT, XLSX, XLSM, XLS), however messy, into:

1. a **cleaned dataset**,
2. an **Excel SLA report** with a live dashboard, findings on *what happened and why*, and action lists,
3. a **Power BI kit**: star-schema CSVs, DAX measures, a Power Query script, a theme and a build guide.

It follows a written rulebook (`sla_rules.json`) exactly, logs every cleaning step and every rule it applied, and never drops a row without listing it.

## How to use (Windows)
1. Drag one or more CSV / Excel files onto **`SLA_Bot.bat`**.
2. Next to each file you get `SLA_Report_<file>_<date>.xlsx` and a folder `SLA_Report_<file>_<date>_PowerBI`.

Command line:
```
python sla_bot.py tickets.xlsx [--rules sla_rules_it_servicedesk.json] [--as-of 2026-11-25 | latest] [--out report.xlsx] [--no-powerbi]
```
It needs Python with pandas and openpyxl. Anaconda already has both, and `SLA_Bot.bat` finds Anaconda automatically.

Two rulebooks are included:
- `sla_rules.json`: **facilities / complaints**. Calendar days; Critical 2, High 7, Medium 14, Low 21 days. These are the same defaults as v1.
- `sla_rules_it_servicedesk.json`: **IT service desk**, ITIL style. Business hours 09:00–18:00; resolution targets P1 4 h, P2 8 h, P3 24 h, P4 40 h; response targets 15 min, 1 h, 4 h, 8 h.

SLA targets are **contractual**: no law or standard fixes them. The defaults are typical values. Replace them with the targets in your own SLA.

## 1. Cleaning (shown on the *Cleaning Log* sheet)
| Problem in the file | What the bot does |
|---|---|
| Title / logo / "Prepared by" rows above the table | finds the real header row and skips the rows above it |
| Several sheets | picks the sheet that holds the ticket table |
| Merged cells (e.g. one "Block A" spanning 20 rows) | un-merges them and fills every row |
| Blank rows, repeated header rows, "Total" rows, notes at the bottom | removes them and lists each one |
| Exact duplicate rows | removes them and lists each one |
| Same ID with different details | flags an error and excludes the later copy |
| `N/A`, `-`, `null`, `#VALUE!`, `#N/A`, `TBD` | turns them into blanks |
| Extra spaces, line breaks, invisible characters, stray quotes | strips them |
| `plumbing`, `PLUMBING `, `Plumbing.` | merges them into one value (the most common spelling) |
| IDs stored as `1001.0` | turns them into `1001` |
| Any column names | detects ID, created, closed, response, status, priority, impact, urgency, category, location, assignee, description, on-hold time and reopen count by name |
| Encodings and delimiters | handles UTF-8, Windows-1252 and Latin-1; comma, semicolon, tab or pipe |

## 2. Dates
The bot reads real Excel dates, Excel serial numbers (`46351.4`), `25/11/2026`, `11/25/2026`, `2026-11-25`, `25.11.2026`, `25th Nov 2026 at 10.30 am`, Unix timestamps, and separate date and time columns.

It decides dd/mm vs mm/dd **from the unambiguous dates in your file** (e.g. 25/11 can only be day-first). If every date in the file could be read both ways, it uses the `ambiguous_default` setting.

ISO dates (2026-11-05) are never flipped. *(v1 had a bug that could read 2026-11-05 as 11 May; it is fixed.)*

## 3. SLA rules
- **Priority**, in this order:
  1. the priority column (understands `P1 - Critical`, `Sev 2`, `1 - High`, `URGENT`, `Lowest`…; `not urgent` is not read as urgent);
  2. the ITIL **impact × urgency matrix**;
  3. category rules;
  4. keywords in the category (and optionally in the description);
  5. the default priority.
- **Resolution SLA** and, if the file has a response, acknowledged or attended column, a **first-response SLA**.
- **Clock**: `calendar`, `business_days` or `business_hours`, with your weekend days, work hours and holidays.
- **On-hold** statuses (pending customer, awaiting parts…) pause the clock. An on-hold-hours column is subtracted from the time.
- Each ticket ends up as **Met**, **Breached**, **Open - On Track / At Risk / Overdue / On Hold**, **Excluded** or **Data issue**, with a plain-English reason.

## 4. What happened and why (the *Insights* sheet)
- Compliance vs target, RAG status, backlog, oldest ticket and response compliance.
- **Breach drivers**: which category, location, assignee, weekday or shift produces more breaches than the overall rate predicts. Each one shows lift, excess breaches and a z-score. A group is only named as a cause when the difference is **statistically significant** (95% confidence), so random noise is not reported as a cause.
- Pareto: the few categories that cause 80% of breaches.
- Trend: month on month, best and worst month, backlog growing or shrinking.
- Near misses vs large overruns, and the age of the open backlog.
- Every finding comes with a **suggested action**.

## 5. Outputs
**Excel report sheets:**
- **Dashboard**: 12 KPI tiles (live formulas), top findings and 6 charts;
- **Insights** and **By Priority / Category / Location / Assignee**;
- **Monthly Trend**, **Open Overdue** (the to-do list) and **Breaches**;
- **Ticket Detail**: every row with its result and reason;
- **Cleaning Log**, **Data Quality**, **Rules Applied** and **Chart Data**.

**Power BI (`…_PowerBI` folder):**
- **`SLA_Dashboard.pbip`: a ready-made Power BI project.** Double-click it, then press **Refresh**. It already contains:
  - the data model: 5 tables, relationships, a marked date table, sort orders and 30 DAX measures;
  - 4 report pages: **Overview** (KPI cards, monthly volume vs compliance, compliance by priority, status donut, slicers), **Why** (driver tables by category / location / assignee, weekday × priority heat table, findings), **Backlog** (aging chart, most-overdue list) and **Data quality**.
- The data behind it: `Fact_Tickets.csv`, `Dim_Date.csv`, `Dim_Priority.csv`, `Insights.csv`, `Drivers.csv`, `Data_Quality.csv`.
- `Measures.dax`, `PowerQuery.m`, `SLA_Theme.json` and `BUILD_DASHBOARD.md`, if you want to build your own version.

## Tested (tests/test_bot.py, 59 checks, run with 4 different random seeds)
- **Messy facilities register (Excel)**: title rows, a second sheet, merged cells, blank / repeated-header / total / note rows, an exact duplicate, six date formats in one column, 25 spellings of priority, messy category spellings, plus planted errors. Results:
  - all 600 tickets matched the ground truth for SLA status, time to the second, and priority;
  - every planted problem was caught.
- **ITSM export (CSV)**: semicolon delimiter, Windows-1252 accents, US dates, impact × urgency, first response, business hours with holidays. Results:
  - all 400 tickets matched a minute-by-minute brute-force clock;
  - due dates land exactly on target.
- **Regression**: on a 3,000-row NYC-311-shaped file, v2 gives the same status and priority as v1 for every ticket.
- **Edge cases**: a file with only a date column, a file with no date column, an empty file, fully ambiguous dates, and separate time columns.
- **Driver test**: a vendor with a real 70% breach rate is found, and random data names no false drivers.
- **Workbook**: dashboard formulas recalculate with zero errors and equal the engine's numbers.
- **Speed**: 100,000 rows in about 1 minute, and compliance matches an independent pandas calculation.
