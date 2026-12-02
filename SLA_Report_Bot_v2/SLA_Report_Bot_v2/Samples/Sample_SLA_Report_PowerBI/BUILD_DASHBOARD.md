# Power BI dashboard

Folder: `/home/claude/pkg/SLA_Report_Bot_v2/Samples/Sample_SLA_Report_PowerBI/`
Data: 607 tickets · as of 25-Nov-2026 · compliance 72.0% (RED)

## Quick way (ready-made dashboard)
1. Double-click **`SLA_Dashboard.pbip`** (Power BI Desktop opens it; model, relationships, 30 measures and
   4 pages are already built: Overview, Why, Backlog, Data quality).
2. Click **Home → Refresh** once to load the CSVs. If you moved this folder, first go to
   **Home → Transform data → Edit parameters** and set *DataFolder* to the new folder (ending with a backslash).
3. Optional: **View → Themes → Browse for themes → `SLA_Theme.json`**.
4. **File → Save as → .pbix** if you want a single file to share.

## Manual way (build your own) 
### 1. Load the data
Power BI Desktop → **Get data → Text/CSV** → load `Fact_Tickets.csv`, `Dim_Date.csv`, `Dim_Priority.csv`, `Insights.csv`
(and `Drivers.csv`, `Data_Quality.csv` if you want those pages).
For exact column types, use the queries in `PowerQuery.m` instead (Blank Query → Advanced Editor → paste).

### 2. Model (Model view)
- `Fact_Tickets[CreatedDate]` → `Dim_Date[Date]` (many-to-one, **active**)
- `Fact_Tickets[ClosedDate]` → `Dim_Date[Date]` (many-to-one, **inactive**; used by *Tickets Closed* measure)
- `Fact_Tickets[Priority]` → `Dim_Priority[Priority]` (many-to-one)
- Select `Dim_Date` → **Mark as date table** → column `Date`.
- Sort `Dim_Date[Month]` by `MonthNo`, `Dim_Date[Weekday]` by `WeekdayNo`, `Fact_Tickets[Priority]` by `PriorityOrder`.

### 3. Measures and theme
- Paste each measure from `Measures.dax` (Fact_Tickets → New measure).
- Format: `SLA Compliance %`, `Breach Rate %`, `Share of Breaches %`, `Response Compliance %` as Percentage (1 decimal).
- View → Themes → Browse for themes → `SLA_Theme.json`.

### 4. Pages
**Page 1 – Overview (what happened)**
- Cards: SLA Compliance %, SLA RAG (conditional font colour = field value `RAG Colour`), Tickets in Scope, Breached, Open Overdue, Median TAT (days)
- Line + clustered column: X = `Dim_Date[YearMonth]`; columns = Tickets Raised, Tickets Closed (by close date); line = SLA Compliance %
- Bar: Y = `Fact_Tickets[Priority]`, X = SLA Compliance %; add constant line at 90%
- Donut: Legend = `SLAStatus`, Values = count of TicketID
- Slicers: `Dim_Date[YearMonth]`, Priority, Location, Category

**Page 2 – Why (drivers)**
- Table: Category | Closed Scored | Breached | Breach Rate % | Breach Lift | Excess Breaches (sort by Excess Breaches ↓; conditional colour on Breach Lift)
- Same table for Location and Assignee (or one table with a field parameter)
- Matrix: rows = `CreatedWeekday`, columns = Priority, values = Breach Rate %
- Table from `Insights`: Type | Finding | Suggested action (filter Type = "Why")

**Page 3 – Backlog (act now)**
- Cards: Open Tickets, Open Overdue, Open At Risk, Open On Hold
- Stacked column: X = `AgingBucket`, Legend = `SLAStatus`, Value = Open Tickets
- Table: TicketID, Priority, Category, Location, Assignee, DueDateTime, DaysOpen, OverrunDays, SLAStatus; filter IsOpen = 1; sort OverrunDays ↓

**Page 4 – Data quality**
- Table from `Data_Quality.csv`: Severity | Issue | count of Source Row; detail table below.

### 5. Refresh next month
Run the bot on the new file with `--out` pointing to the same report name (or copy the new CSVs into this folder), then **Refresh** in Power BI.
