# Riverstone Capital Request Tracker

**A Power BI portfolio project that tracks hospital capital equipment requests from the first ask to the final payment.**

It follows one fictional health network through three funding seasons: 495 requests, 4,122 status changes, 2,286 support team sign-offs and about $111M in asks. The same data loads from **Excel**, **PostgreSQL** or **Snowflake**, and one Power Query parameter switches between them.

> Everything here is made up. Riverstone Health Network, its sites, people, vendors, request numbers and dollar figures are fictional. Any match with a real organization or person is a coincidence.

![Season Overview page](screenshots/01-season-overview.png)

---

## Contents

1. [The problem this solves](#1-the-problem-this-solves)
2. [The fictional world in one page](#2-the-fictional-world-in-one-page)
3. [What is in this repository](#3-what-is-in-this-repository)
4. [How the pieces fit together](#4-how-the-pieces-fit-together)
5. [Quick start: open the report with Excel](#5-quick-start-open-the-report-with-excel)
6. [The data: tables and columns](#6-the-data-tables-and-columns)
7. [Power Query, step by step](#7-power-query-step-by-step)
8. [Option B: load from PostgreSQL](#8-option-b-load-from-postgresql)
9. [Option C: load from Snowflake](#9-option-c-load-from-snowflake)
10. [The data model](#10-the-data-model)
11. [Key DAX measures explained](#11-key-dax-measures-explained)
12. [Build each page yourself](#12-build-each-page-yourself)
13. [Drill-through, tooltip and bookmarks](#13-drill-through-tooltip-and-bookmarks)
14. [Conditional formatting with color measures](#14-conditional-formatting-with-color-measures)
15. [Methods: effort hours and savings](#15-methods-effort-hours-and-savings)
16. [Regenerate the data](#16-regenerate-the-data)
17. [Ideas to take it further](#17-ideas-to-take-it-further)

---

## 1. The problem this solves

Hospitals can't let each department buy expensive clinical equipment on its own. A new ventilator or ultrasound needs IT, facilities, infection control and biomedical engineering to agree before money is spent. It also has a running cost that someone's budget has to carry for years.

In this world, a central **Capital Planning Office** runs every request. The office had three problems:

- **No one could see where a request was stuck.** Requests waited on seven support teams, and each team had its own deadline. Leaders found out about delays at the end of the season.
- **The true cost was hidden.** Leaders saw the purchase price, not the IT work, the renovation, the service contract or the yearly running cost.
- **Funding decisions were slow to explain.** When the budget changed, nobody could quickly say which ranked requests still fit.

This report answers those questions on one screen per audience:

| Who | What they get |
| --- | --- |
| Director and leadership | Season progress, overdue requests, total ask vs budget, funding by source |
| Capital coordinators | Their own workload, requests stuck in a stage, missing vendor documents |
| Support teams | Their turnaround against their own target |
| Prioritization committee | A ranked list and a budget slider that shows what fits |
| Finance and procurement | Purchase order cycle times, late deliveries, invoices past 25 days, savings |

## 2. The fictional world in one page

The full design, with every rule the data follows, is in [docs/world-design.md](docs/world-design.md). The short version:

- **Riverstone Health Network** has four sites: Riverstone General Hospital (with its Summit Tower), Riverstone Children's Hospital, Lakeview Maternity Centre and Northfield Community Health Centre.
- **9 programs and 24 departments** submit requests. Each program has a Program Manager who ranks its requests.
- **6 capital coordinators** each own 20 to 30 requests a season.
- **Seasons** are fiscal years that run April 1 to March 31. The data covers FY2024-25, FY2025-26 and FY2026-27. The "today" date in the data is **December 15, 2025**, during FY2026-27 planning.
- **Four streams** feed requests in: carry-forwards from past seasons, the Biomed risk list, new submissions and urgent replacements.
- **Three categories:** Minor (unit price under $10K), Capital ($10K and up) and Capital Project (meets 3 of 10 complexity tests).
- **Seven support teams** sign off every request, each with its own target in business days. Imaging requests get an eighth sign-off from Imaging Biomed.
- **Status flow:** Request Initiation, Clinical, Vendor Engagement, Support Services, Senior Leadership, then Approved. A request can go On Hold (three hold reasons) or be Cancelled.
- **Nine funding sources:** foundations, four province funds, a carryover reserve and department operating budgets (for renewals only).
- **After funding:** Pre-PO, PO, delivery, inspection, invoice, 3-way match, payment and handover.

The data behaves like a list in a collaboration site. Simple flows move a request to its next status, record each move in a history table and take a weekly snapshot.

## 3. What is in this repository

```
capital-request-tracker/
├── README.md                          You are here
├── data/
│   ├── excel/Riverstone_Capital_Data.xlsx   One sheet (and one Excel table) per data set
│   └── csv/                                 The same 19 tables as CSV files
├── docs/
│   └── world-design.md                The fictional organization and every business rule
├── generator/
│   ├── generate_data.py               Makes the fake data (seeded, so it repeats exactly)
│   ├── build_sql.py                   Writes the PostgreSQL and Snowflake table and load scripts
│   └── build_pbip.py                  Writes the Power BI project (model, measures, pages)
├── powerbi/
│   ├── Riverstone Capital Tracker.pbip           Open this in Power BI Desktop
│   ├── Riverstone Capital Tracker.SemanticModel/ Tables, relationships and measures (TMDL)
│   └── Riverstone Capital Tracker.Report/        Pages and visuals (PBIR)
├── sql/
│   ├── postgresql/                    01 tables, 02 load, 03 analysis views
│   └── snowflake/                     01 setup, 02 tables, 03 stage and load, 04 views
└── screenshots/                       Images used in this README
```

The Power BI project is saved in the **PBIP** format. It is plain text, so every table, measure and page shows up in Git as a readable change. That is how a BI team reviews report changes in a pull request.

## 4. How the pieces fit together

```mermaid
flowchart LR
    subgraph Source["Source system (simulated)"]
        L["Request list<br/>+ status flows"]
    end
    G["generator/<br/>generate_data.py"] --> X["Excel workbook<br/>19 tables"]
    G --> C["CSV files"]
    C --> P[("PostgreSQL<br/>schema riverstone")]
    C --> S[("Snowflake<br/>RIVERSTONE.CAPITAL")]
    L -. modeled by .-> G
    X --> F{{"Power Query<br/>fnGetTable()<br/>SourceType parameter"}}
    P --> F
    S --> F
    F --> M["Star schema model<br/>23 tables, 113 measures"]
    M --> R["Report<br/>14 pages"]
```

You only need **one** of the three sources. Excel is the easiest place to start.

## 5. Quick start: open the report with Excel

**You need:** Windows, and a recent version of [Power BI Desktop](https://www.microsoft.com/power-platform/products/power-bi/desktop) (free). PBIP files open in versions from 2024 on. If yours asks, turn on **File > Options and settings > Options > Preview features > Power BI Project (.pbip) save option**.

1. **Get the files.** Click **Code > Download ZIP** on GitHub, or run `git clone`. Unzip it somewhere simple, like `C:\Riverstone\capital-request-tracker`.
2. **Open the project.** Double-click `powerbi/Riverstone Capital Tracker.pbip`.
3. **Point it at the workbook.** Go to **Home > Transform data > Edit parameters**. Set **SourceType** to `Excel`. Set **ExcelPath** to the full path of `data/excel/Riverstone_Capital_Data.xlsx` on your computer.
4. **Load the data.** Click **Apply changes**, then **Refresh**. If Power BI asks about privacy levels, choose **Organizational** for the file (or tick **Ignore privacy levels** for this file only).
5. **Check it loaded right.** On **Season Overview**, pick **FY2026-27** in the season slicer. You should see:

| Card | Expected value |
| --- | --- |
| Request Count | 180 |
| Total Ask | $42,642,710 |
| Avg Vetting % | 82.5% |
| % Fully Approved | 70.0% |
| Overdue Requests | 28 |

If those match, every table loaded and the relationships work.

## 6. The data: tables and columns

There are 19 source tables. The workbook has one sheet per table, and each sheet holds an Excel table named `tbl_<sheet name>` (for example `tbl_requests`). Column names are in `snake_case`, so the same names work in Excel, PostgreSQL and Snowflake. Power Query renames them to friendly names.

### Fact tables (things that happen)

| Table | One row per | Rows | Key columns |
| --- | --- | --- | --- |
| `requests` | Capital request | 495 | `request_id`, `season`, `status`, `vetting_pct`, `total_cost`, `priority_rank`, `funding_status` |
| `stage_history` | Status change | 4,122 | `request_id`, `step`, `from_status`, `to_status`, `changed_at`, `changed_by_type` |
| `approvals` | Request per support team | 2,286 | `request_id`, `team`, `response`, `turnaround_business_days`, `within_target` |
| `checklist` | Request | 495 | `vendor_docs_received`, `vendor_docs_required`, `opex_type`, sign-off dates |
| `it_assessments` | Request on the IT path | 95 | `proposal_type`, `it_estimate`, `privacy_review`, `days_to_complete` |
| `facilities_assessments` | Request with space or utility work | 53 | `facilities_team`, `work_type`, `estimate`, `days_to_complete` |
| `biomed_risk_list` | Risk-scored asset | 1,650 | `asset_id`, `total_score`, `recommended`, `pm_decision`, `linked_request_id` |
| `funding_decisions` | Request per funding source | 363 | `funding_source`, `amount_requested`, `amount_allocated`, `decision` |
| `procurement` | Funded request | 145 | `po_date`, `baseline_amount`, `po_amount`, discounts, ETA dates, `three_way_match`, `procurement_stage` |
| `renewals` | Contract, licence or subscription renewal | 80 | `annual_cost`, `renewal_due_date`, `renewal_status`, `operating_budget_check` |
| `milestones` | Season plan task | 46 | `phase`, `task`, `finish_date`, `forecast_finish_date`, `pct_complete` |
| `snapshots` | Week | 75 | `snapshot_date`, `requests`, `total_ask`, `avg_vetting_pct`, `overdue` |

### Reference tables (things you filter by)

| Table | What it lists |
| --- | --- |
| `sites` | 4 sites with their type |
| `programs` | 9 programs, their Program Manager and coordinator |
| `departments` | 24 departments and their program |
| `people` | The capital team and each coordinator's season capacity in hours |
| `support_teams` | 8 sign-off teams, what they check and their target in business days |
| `funding_sources` | 9 sources, their rules and the envelope for each season |
| `vendors` | 10 fictional vendors |

### Columns in `requests` worth knowing

| Column | Meaning |
| --- | --- |
| `stream` | Where the request came from: New submission, Biomed risk list, Carry-forward or Urgent replacement |
| `need_type` | Like-for-like, Updated Model, Net New Replacement, New, Expansion or Upgrade |
| `category` | Minor, Capital or Capital Project |
| `status` | Current status in the vetting flow (see section 2) |
| `vetting_pct` | How far through vetting the request is, from 0 to 1 |
| `support_approvals` | How many support teams have approved |
| `sla_status` | Done, Overdue (open more than 90 days), On hold or Closed |
| `late_in_stage` | Yes when the request passed its current stage's target |
| `total_cost` | Equipment + IT + facilities + service agreement + contingency |
| `annual_opex`, `opex_type` | Yearly running cost and whether it is net new and approved |
| `priority_rank` | Rank on the season's list (1 is highest) |
| `carry_forward_count` | How many seasons the request has rolled over |
| `effort_hours` | Coordinator hours the request takes (see section 15) |

## 7. Power Query, step by step

The model reads every table through **one shared function**. That keeps the 19 table queries short and lets you change the source in one place.

### 7.1 The parameters

Open **Transform data**. In the Queries pane you will see eight parameters:

| Parameter | Used for | Default |
| --- | --- | --- |
| `SourceType` | Which source to read: `Excel`, `PostgreSQL` or `Snowflake` | `Excel` |
| `ExcelPath` | Full path to the workbook | `C:\Riverstone\capital-request-tracker\data\excel\Riverstone_Capital_Data.xlsx` |
| `PgServer`, `PgDatabase` | PostgreSQL server and database | `localhost:5432`, `riverstone` |
| `SfServer`, `SfWarehouse`, `SfDatabase`, `SfSchema` | Snowflake account and location | `your_account.snowflakecomputing.com`, `RIVERSTONE_WH`, `RIVERSTONE`, `CAPITAL` |

To make a parameter yourself: **Home > Manage Parameters > New**. For `SourceType`, set **Suggested values** to **List of values** and enter the three options.

### 7.2 The shared function: `fnGetTable`

```m
(TableName as text) as table =>
let
    Result =
        if SourceType = "Excel" then
            Excel.Workbook(File.Contents(ExcelPath), null, true){[Item = "tbl_" & TableName, Kind = "Table"]}[Data]
        else if SourceType = "PostgreSQL" then
            PostgreSQL.Database(PgServer, PgDatabase){[Schema = "riverstone", Item = TableName]}[Data]
        else if SourceType = "Snowflake" then
            Snowflake.Databases(SfServer, SfWarehouse)
                {[Name = SfDatabase, Kind = "Database"]}[Data]
                {[Name = SfSchema, Kind = "Schema"]}[Data]
                {[Name = Text.Upper(TableName), Kind = "Table"]}[Data]
        else
            error "SourceType must be Excel, PostgreSQL or Snowflake",
    LowerNames = Table.TransformColumnNames(Result, Text.Lower)
in
    LowerNames
```

What each part does:

- **Excel:** `Excel.Workbook` opens the file. The third argument (`true`) uses the first row as headers. It picks the Excel **table** (not the sheet), so extra notes on a sheet never break the load.
- **PostgreSQL:** picks the table from the `riverstone` schema.
- **Snowflake:** walks database, then schema, then table. Snowflake stores names in upper case, so the function asks for `REQUESTS`, not `requests`.
- **LowerNames:** makes every column name lower case. Snowflake returns `REQUEST_ID`; after this step every source looks the same.

To create it: **Home > New Source > Blank Query > Advanced Editor**, paste the code and rename the query to `fnGetTable`.

### 7.3 A table query

Every table query has the same three steps. Here is `Requests`, shortened:

```m
let
    Source = fnGetTable("requests"),
    Renamed = Table.RenameColumns(Source, {
        {"request_id", "Request ID"}, {"season", "Season"}, {"site_code", "Site Code"},
        {"total_cost", "Total Cost"}, {"vetting_pct", "Vetting %"}  /* ...and the rest */
    }, MissingField.Ignore),
    Typed = Table.TransformColumnTypes(Renamed, {
        {"Request ID", type text}, {"Season", type text}, {"Total Cost", type number},
        {"Vetting %", type number}, {"Submitted Date", type date}  /* ...and the rest */
    }, "en-US")
in
    Typed
```

- **Source** calls the function with the table's source name.
- **Renamed** turns `snake_case` into names people can read in the field list. `MissingField.Ignore` stops a refresh from failing if a source column is ever dropped.
- **Typed** sets the data types. The `"en-US"` culture makes dates like `2025-04-01` read the same on every computer.

### 7.4 Build it from scratch (if you want to practise)

1. Create the eight parameters (7.1).
2. Create `fnGetTable` (7.2).
3. For each table, **New Source > Blank Query**, type `= fnGetTable("requests")` and press Enter.
4. Rename columns by double-clicking each header, then set each type from the column header icon. Power Query writes the `Renamed` and `Typed` steps for you.
5. Name the query as the table should appear in the model, for example `Requests`.
6. Right-click `fnGetTable` and the parameters and untick **Enable load**, so they don't show as tables.

## 8. Option B: load from PostgreSQL

**You need:** PostgreSQL 14 or later and `psql`. Power BI Desktop includes the PostgreSQL driver in current versions. If it asks for one, install the Npgsql driver it links to.

1. Open a terminal in the repository folder.
2. Create the database and load it:

```bash
createdb riverstone
psql -d riverstone -v ON_ERROR_STOP=1 -f sql/postgresql/01_create_tables.sql
psql -d riverstone -v ON_ERROR_STOP=1 -f sql/postgresql/02_load_data.sql
psql -d riverstone -v ON_ERROR_STOP=1 -f sql/postgresql/03_views.sql
```

3. Check the load:

```sql
SELECT season, COUNT(*) FROM riverstone.requests GROUP BY season ORDER BY season;
-- FY2024-25 150, FY2025-26 165, FY2026-27 180
```

4. In Power BI, **Edit parameters**: set `SourceType` to `PostgreSQL`, and set `PgServer` and `PgDatabase`. Refresh. Sign in with your database user when asked (**Database** tab).

**What the scripts do:**

- `01_create_tables.sql` makes the `riverstone` schema and 19 typed tables with primary and foreign keys. Keys stop a bad row (like an approval for a request that doesn't exist) from loading.
- `02_load_data.sql` uses `\copy`, which reads the CSV files from your own computer.
- `03_views.sql` adds 8 analysis views you can query without Power BI:

| View | Answers |
| --- | --- |
| `v_pipeline_by_status` | How many requests and dollars sit in each status, per season |
| `v_team_turnaround` | Each team's average turnaround and % within its target |
| `v_funding_by_source` | Asked vs funded per source and season |
| `v_procurement_cycle_times` | Days from funding to PO, PO to delivery, delivery to payment |
| `v_savings` | Savings against baseline, split into discounts, trade-ins and bundling |
| `v_coordinator_workload` | Effort hours vs capacity per coordinator |
| `v_biomed_conversion` | How many recommended assets became requests, by program |
| `v_carry_forwards` | Requests that rolled over, and how many times |

Example: which support team is the bottleneck?

```sql
SELECT * FROM riverstone.v_team_turnaround ORDER BY avg_turnaround_days - target_business_days DESC;
```

## 9. Option C: load from Snowflake

Snowflake needs an account. A **free 30-day trial** works and needs no credit card. Running these scripts on an X-Small warehouse that suspends after 60 seconds uses very few trial credits.

### 9.1 Open a trial account

1. Go to [signup.snowflake.com](https://signup.snowflake.com/) and sign up. Pick **Standard** edition and any cloud and region near you.
2. Open the activation email and set your user name and password.
3. In Snowsight, click your name (bottom left) > **Connect a tool to Snowflake** > **Account/Server URL**. Copy the server, which looks like `abc12345.ca-central-1.aws.snowflakecomputing.com`.

### 9.2 Load the data

1. Open `sql/snowflake/01_setup.sql`. Replace `YOUR_USER_NAME` with your Snowflake user name. Run it in a Snowsight worksheet as `ACCOUNTADMIN`. It creates:
   - warehouse `RIVERSTONE_WH` (X-Small, auto-suspends after 60 seconds)
   - database `RIVERSTONE` and schema `CAPITAL`
   - roles `RIVERSTONE_LOADER` (can create and load) and `RIVERSTONE_REPORTING` (read only, for Power BI)
   - a CSV file format and an internal stage
2. Run `sql/snowflake/02_create_tables.sql` to make the 19 tables.
3. Upload the files. `PUT` only works from a client on your computer, so install [SnowSQL](https://docs.snowflake.com/en/user-guide/snowsql-install-config) or the [Snowflake CLI](https://docs.snowflake.com/en/developer-guide/snowflake-cli/installation/installation). From the repository folder, run `sql/snowflake/03_load_data.sql`. It uploads every CSV to the stage, runs one `COPY INTO` per table and prints the row counts.
   - No client? In Snowsight, open **Data > Add Data > Load files into a Stage**, pick `RIVERSTONE.CAPITAL.RIVERSTONE_STAGE` and upload the files from `data/csv`. Then run only the `COPY INTO` part of the script, with the `.gz` removed from each file name.
4. Run `sql/snowflake/04_views.sql` for the same 8 analysis views as PostgreSQL.

### 9.3 Connect Power BI

1. **Edit parameters:** `SourceType` = `Snowflake`, `SfServer` = your server from 9.1, keep the other three.
2. Refresh, and sign in with your Snowflake user when asked.
3. For a real team, use a user with only the `RIVERSTONE_REPORTING` role, so the report can read but never change data.

**Why three sources?** Small teams start in Excel. A department database comes next. A cloud warehouse is where the data ends up at scale. Because only `fnGetTable` knows where the data lives, the model and every page stay the same through all three.

## 10. The data model

The model is a **star schema**: fact tables in the middle, reference (dimension) tables around them. Filters flow from dimensions to facts, one way.

```mermaid
erDiagram
    Sites ||--o{ Requests : "Site Code"
    Departments ||--o{ Requests : Department
    Programs ||--o{ Requests : Program
    People ||--o{ Requests : "Coordinator = Person"
    Vendors ||--o{ Requests : Vendor
    Seasons ||--o{ Requests : Season
    Date ||--o{ Requests : "Submitted Date (active), Approved Date (inactive)"
    Requests ||--o{ StageHistory : "Request ID"
    Requests ||--o{ Approvals : "Request ID"
    SupportTeams ||--o{ Approvals : Team
    Requests ||--o| Checklist : "Request ID"
    Requests ||--o| ITAssessments : "Request ID"
    Requests ||--o| FacilitiesAssessments : "Request ID"
    Requests ||--o{ FundingDecisions : "Request ID"
    FundingSources ||--o{ FundingDecisions : "Funding Source"
    Requests ||--o| Procurement : "Request ID"
    Date ||--o{ Procurement : "PO Date (inactive)"
    Sites ||--o{ BiomedRiskList : "Site Code"
    Seasons ||--o{ BiomedRiskList : Season
    Sites ||--o{ Renewals : "Site Code"
    Seasons ||--o{ Milestones : Season
    Seasons ||--o{ Snapshots : Season
```

### Tables built inside Power BI

| Table | How it is made | Why |
| --- | --- | --- |
| `Date` | DAX `CALENDAR` from April 1, 2023 to March 31, 2027, with fiscal year, fiscal month and quarter columns. Marked as the date table. | Time intelligence needs one continuous calendar. The fiscal year starts April 1. |
| `Seasons` | DAX `DATATABLE` with the three seasons and a `Season Index` (1, 2, 3) | Requests are submitted about a year before their season, so the season can't come from the calendar. The index makes "prior season" a simple subtraction. |
| `BudgetEnvelope` | DAX `GENERATESERIES` from $5M to $45M in $500K steps | The what-if slider on the Budget What-If page |
| `_Measures` | One hidden column | Holds all 113 measures in 12 display folders, so they are easy to find |

### Design choices

- **Requests is the hub.** Child tables (approvals, history, procurement and so on) link to it by `Request ID`. A filter on site or program reaches all of them through Requests.
- **Two inactive date relationships.** `Requests[Approved Date]` and `Procurement[PO Date]` also link to `Date`, but turned off. A model can only have one active path between two tables. Measures turn them on when needed with `USERELATIONSHIP` (see 11.5).
- **Only one path to each table.** `FundingDecisions` links to `FundingSources`, but `Requests` does not, even though it has a funding source column. Two paths would make the filter ambiguous.
- **Auto date/time is off** (`__PBI_TimeIntelligenceEnabled = 0`). The `Date` table does that job, and the file stays smaller.
- **Sort columns.** `Status` sorts by `Status Order`, `Procurement Stage` by `Stage Order`, `Month` by `Fiscal Month Number`, so charts follow the process instead of the alphabet.

### Calculated columns

| Table | Column | Purpose |
| --- | --- | --- |
| Requests | `Stage` | Groups 14 status values into the 5 stages plus Approved, On hold and Cancelled |
| Requests | `Status Order` | Sort order for `Status` |
| Requests | `Cost Band` | Under $10K up to $1M and over |
| Requests | `Days To Approve` | Submitted to approved, in days |
| Requests | `Is Carry Forward` | Yes when the request rolled over at least once |
| Procurement | `Funding To PO Days`, `PO To Delivery Days`, `Delivery To Payment Days`, `Invoice To Payment Days` | Cycle times |
| Procurement | `Savings Amount`, `Stage Order` | Savings per item, and stage sort order |
| Approvals | `Is Answered` | Answered or Waiting |
| BiomedRiskList | `Risk Band`, `Has Request` | High, Medium or Low risk; whether the asset became a request |

## 11. Key DAX measures explained

All measures live in the `_Measures` table, grouped in folders: Labels, Pipeline, Support Teams, Dependencies, Biomed, Funding, Season Over Season, Cost, Procurement, Savings, Workload and What-If. A few of the more interesting ones:

### 11.1 Share of answers within each team's own target

```dax
Within Target % =
DIVIDE (
    CALCULATE ( [Sign-offs], Approvals[Within Target] = "Yes" ),
    CALCULATE ( [Sign-offs], Approvals[Is Answered] = "Answered" )
)
```

Pending sign-offs are left out of the bottom of the fraction, so a team isn't marked down for requests that only just arrived. `DIVIDE` returns blank instead of an error when there is nothing to divide by.

### 11.2 Prior season, without calendar time intelligence

```dax
Total Ask Prior Season =
VAR i = SELECTEDVALUE ( Seasons[Season Index] )
RETURN
    IF ( NOT ISBLANK ( i ),
        CALCULATE ( [Total Ask], REMOVEFILTERS ( Seasons ), Seasons[Season Index] = i - 1 ) )
```

`REMOVEFILTERS` drops the season the user picked, then the filter sets the season before it. `Ask Growth %` and `Extra Funding Won` build on the same pattern.

### 11.3 Fiscal year to date

```dax
Submissions FYTD = CALCULATE ( [Request Count], DATESYTD ( 'Date'[Date], "3/31" ) )
```

The `"3/31"` tells `DATESYTD` that the year ends on March 31.

### 11.4 Budget what-if: which ranked requests fit

```dax
Cumulative Ask By Rank =
VAR CurrentRank = MAX ( Requests[Priority Rank] )
VAR CurrentSeason = SELECTEDVALUE ( Requests[Season], "FY2026-27" )
RETURN
    IF ( NOT ISBLANK ( CurrentRank ),
        CALCULATE ( [Total Ask],
            ALLSELECTED ( Requests ),
            Requests[Priority Rank] <= CurrentRank,
            Requests[Season] = CurrentSeason ) )

Fits Budget =
IF ( ISBLANK ( [Cumulative Ask By Rank] ), BLANK (),
    IF ( [Cumulative Ask By Rank] <= [Budget Envelope Value], "Fits", "Drops out" ) )
```

For each request, it adds up the ask of every request ranked at or above it in the same season. `ALLSELECTED` keeps the user's slicers (like site) but ignores the row the table is drawing. If the running total is still under the budget slider, the request fits. Pick a season on this page, since ranks restart each season.

### 11.5 Turning on an inactive relationship

```dax
PO Value By PO Date =
CALCULATE ( [PO Value],
    USERELATIONSHIP ( Procurement[PO Date], 'Date'[Date] ),
    CROSSFILTER ( Requests[Submitted Date], 'Date'[Date], NONE ) )
```

`USERELATIONSHIP` makes the calendar filter purchase orders by the date they were issued. `CROSSFILTER ... NONE` switches off the normal path (calendar to submitted date) for this one measure, so the two paths don't fight.

### 11.6 Capacity that follows the season slicer

```dax
Capacity Hours =
CALCULATE ( SUM ( People[Season Capacity Hours] ), People[Role] = "Capital Coordinator" )
    * COUNTROWS ( VALUES ( Seasons[Season] ) )
```

One season shows one season of capacity (780 hours per coordinator). All seasons shows three.

### 11.7 Envelope for the selected season

```dax
Season Envelope =
VAR s = SELECTEDVALUE ( Seasons[Season] )
RETURN
    SWITCH ( s,
        "FY2024-25", SUM ( FundingSources[Envelope FY2024-25] ),
        "FY2025-26", SUM ( FundingSources[Envelope FY2025-26] ),
        "FY2026-27", SUM ( FundingSources[Envelope FY2026-27] ),
        SUM ( FundingSources[Envelope FY2024-25] ) + SUM ( FundingSources[Envelope FY2025-26] )
            + SUM ( FundingSources[Envelope FY2026-27] ) )
```

The envelopes are stored as one column per season, the way a finance sheet usually has them. This measure picks the right column. A good exercise: unpivot those columns in Power Query and replace the `SWITCH` with a relationship.

## 12. Build each page yourself

The project already has all 14 pages. This section tells you how to rebuild each one, so you can learn the steps or change them.

**Common layout for every page (1280 x 720):**

- **Header (top left):** a **Card** with the `Report Subtitle` measure. Turn off **Category label** and set the title to the page name. It reads like "Data as of Dec 15, 2025 | FY2026-27".
- **Slicers (top right):** `Seasons[Season]` and `Sites[Site Name]`. Format them as **Tile** or **Dropdown**.
- **KPI row:** 5 or 6 cards across the page, 100 pixels high.
- **Two rows of visuals** under it.
- **Theme:** `Riverstone.json` is applied already (light grey page, white rounded tiles, a calm blue first color). Change it in **View > Themes**.

Tip: build one page, then **Duplicate page** and swap the fields, so the header and slicers stay in the same place.

### Page 1: Season Overview

*For leadership: how big is the season, and how far along are we?*

| Visual | Fields |
| --- | --- |
| Cards | `Request Count`, `Total Ask`, `Avg Vetting %`, `% Fully Approved`, `Overdue Requests`, `Days To Season Close` |
| Clustered bar | Y-axis `Requests[Stage]`, X-axis `Request Count` |
| Clustered column | X-axis `Sites[Site Name]`, Y-axis `Total Ask` |
| Line | X-axis `Snapshots[Snapshot Date]`, Y-axis `Snapshot Avg Vetting %` (from the weekly snapshot flow) |
| Table | `Programs[Program]`, `Request Count`, `Total Ask`, `Avg Vetting %`, `Overdue Requests` |

![Season Overview](screenshots/01-season-overview.png)

### Page 2: Intake and Streams

*Where do requests come from, and did they arrive complete?*

| Visual | Fields |
| --- | --- |
| Cards | `Request Count`, `Final Quote %`, `Fast Track %`, `Carry Forwards`, `Avg Times Carried` |
| Donut | Legend `Requests[Stream]`, Values `Request Count` |
| Clustered bar | `Requests[Need Type]` by `Request Count` |
| 100% stacked bar | Y-axis `Sites[Site Name]`, Legend `Requests[Category]`, X-axis `Request Count` |
| Clustered column | `Date[Month Year]` by `Request Count` (sorted by `Month Key`) |

![Intake and Streams](screenshots/02-intake-and-streams.png)

### Page 3: Vetting Pipeline

*Where are requests stuck, and what is blocking the most money?*

| Visual | Fields |
| --- | --- |
| Cards | `Open Requests`, `On Hold`, `Ask On Hold`, `Late In Current Stage`, `Incomplete Vendor Packages`, `Automated Moves %` |
| Clustered column | `Requests[Status]` by `Request Count` (sorted by `Status Order`) |
| Clustered bar | `StageHistory[From Status]` by `Avg Days In Stage` |
| Treemap | Category `Requests[Hold Reason]`, Values `Ask On Hold` |
| Decomposition tree | Analyze `Open Requests`; Explain by `Stage`, `Site Name`, `Program`, `Coordinator` |

The decomposition tree lets a manager click from "all open requests" down to one coordinator's stuck items in four clicks.

![Vetting Pipeline](screenshots/03-vetting-pipeline.png)

### Page 4: Support Team Approvals

*Which team holds requests past its own target?*

| Visual | Fields |
| --- | --- |
| Cards | `Sign-offs`, `Sign-offs Outstanding`, `Sign-offs Declined`, `Avg Turnaround Days`, `Within Target %` |
| Clustered bar | `SupportTeams[Team]` by `Avg Turnaround Days` and `Target Days` |
| Table (scorecard) | `Team`, `Sign-offs`, `Avg Turnaround Days`, `Target Days`, `Turnaround vs Target`, `Within Target %`, `Sign-offs Outstanding` |
| Matrix | Rows `Sites[Site Name]`, Columns `SupportTeams[Team]`, Values `Within Target %` |

Add conditional formatting to the matrix with `Within Target Color` (section 14). The two IT teams usually stand out in red.

![Support Team Approvals](screenshots/04-support-team-approvals.png)

### Page 5: IT and Facilities

*Which requests depend on IT or renovation work, and how long does that take?*

| Visual | Fields |
| --- | --- |
| Cards | `IT Path Requests`, `Avg IT Assessment Days`, `IT Cost Total`, `Facilities Path Requests`, `Avg Facilities Days`, `Facilities Cost Total` |
| Clustered column | `ITAssessments[Proposal Type]` by `Avg IT Assessment Days` |
| Clustered column | `FacilitiesAssessments[Work Type]` by `Avg Facilities Days` |
| Donut | `Requests[Is Imaging]` by `Request Count` |
| Table | `Request ID`, `Title`, `Site Name`, `IT Path`, `Facilities Path`, `IT Cost`, `Facilities Cost`, `Status` |

![IT and Facilities](screenshots/05-it-and-facilities.png)

### Page 6: Biomed Risk Replacement

*Do programs act on Biomed's list of high-risk equipment?*

Slicers on this page: Season and `BiomedRiskList[Program]`. The risk list has its own program column, because many listed assets never become requests.

| Visual | Fields |
| --- | --- |
| Cards | `Assets Scored`, `Recommended Assets`, `Recommended With Request`, `Biomed Conversion %`, `Replacement Cost Flagged` |
| Clustered bar | `BiomedRiskList[PM Decision]` by `Recommended Assets` |
| Clustered column | `BiomedRiskList[Program]` by `Avg Asset Age` |
| Table | `Program`, `Recommended Assets`, `Recommended With Request`, `Biomed Conversion %` (lowest first) |
| Donut | `BiomedRiskList[Risk Band]` by `Assets Scored` |

![Biomed Risk Replacement](screenshots/06-biomed-risk-replacement.png)

### Page 7: Prioritization and Funding

*How much did we ask for, how much did we get, and from where?*

| Visual | Fields |
| --- | --- |
| Cards | `Funding Requested`, `Amount Funded`, `Funded %`, `Envelope Used %`, `Province Share %`, `Deferred Requests` |
| Clustered bar | `FundingSources[Funding Source]` by `Amount Funded` |
| Donut | `Requests[Deferral Reason]` by `Request Count` |
| Clustered column | `Seasons[Season]` by `Funding Requested` and `Amount Funded` |
| Table | `Priority Rank`, `Request ID`, `Title`, `Total Cost`, `Prioritization Outcome`, `Funding Status` |

![Prioritization and Funding](screenshots/07-prioritization-and-funding.png)

### Page 8: Cost and Running Impact

*What does the ask really cost, now and every year after?*

| Visual | Fields |
| --- | --- |
| Cards | `Equipment Total`, `IT Cost Total`, `Service Agreement Total`, `Contingency Total`, `Annual Running Cost`, `Net New Running Cost Pending` |
| Clustered column | `Requests[Cost Band]` by `Request Count` |
| Donut | `Requests[Opex Type]` by `Annual Running Cost` |
| Table | `Renewals`: `Renewal ID`, `Item`, `Department`, `Annual Cost`, `Renewal Due Date`, `Renewal Status`, `Operating Budget Check` |

Renewals are paid from operating budgets, not capital, so they sit apart from the ranked list.

![Cost and Running Impact](screenshots/08-cost-and-running-impact.png)

### Page 9: Procurement Pipeline

*Once funded, how fast does equipment arrive and get paid for?*

| Visual | Fields |
| --- | --- |
| Cards | `Funded Items In Procurement`, `POs Issued`, `Avg Funding To PO Days`, `Avg PO To Delivery Days`, `ETA At Risk`, `Invoices Past 25 Days` |
| Clustered column | `Procurement[Procurement Stage]` by `Funded Items In Procurement` (sorted by `Stage Order`) |
| Line | `Date[Month Year]` by `PO Value By PO Date` |
| Table | `Request ID`, `PO Number`, `PO Date`, `Lead Time Days`, `ETA Current`, `ETA Slipped`, `3-Way Match`, `Procurement Stage` |

**The 75% rule:** the coordinator rechecks each delivery date when 75% of the vendor's lead time has passed. `ETA At Risk` counts items whose date slipped at that check and haven't arrived yet.

![Procurement Pipeline](screenshots/09-procurement-pipeline.png)

### Page 10: Value and Savings

*What value did the office create?*

| Visual | Fields |
| --- | --- |
| Cards | `Net Savings`, `Savings %`, `Urgent Requests Funded`, `Past Seasons Still Waiting`, `Extra Funding Won` |
| Clustered column | `Seasons[Season]` by `Negotiated Discounts`, `Trade-in Credits`, `Bundling Discounts` |
| Clustered bar | `Procurement[Funding Source]` by `Net Savings` |
| Table | `Season`, `Amount Funded`, `Funded Prior Season`, `Extra Funding Won`, `Baseline On POs`, `Net Savings`, `Savings %` |

![Value and Savings](screenshots/10-value-and-savings.png)

### Page 11: Team Workload and Season Plan

*Is anyone overloaded, and is the season plan on time?*

| Visual | Fields |
| --- | --- |
| Cards | `Effort Hours Total`, `Capacity Hours`, `Utilization %`, `Plan % Complete`, `Late Milestones` |
| Clustered bar | `People[Person]` by `Effort Hours Total` and `Capacity Hours` |
| Table | `Person`, `Request Count`, `Effort Hours Total`, `Utilization %` |
| Table | `Milestones`: `Task ID`, `Phase`, `Task`, `Owner Role`, `Finish Date`, `Forecast Finish Date`, `% Complete` |

Add a data bar to `% Complete` (**Cell elements > Data bars**) to make the table read like a simple Gantt.

![Team Workload and Season Plan](screenshots/11-team-workload.png)

### Page 12: Budget What-If

*If the budget is $X, which ranked requests fit?*

1. **Modeling > New parameter > Numeric range** makes a what-if table. This project already has one: `BudgetEnvelope`, $5M to $45M in $500K steps.
2. Add `BudgetEnvelope[Budget Envelope]` as a **slider** slicer, and pick one season in the season slicer.

| Visual | Fields |
| --- | --- |
| Cards | `Budget Envelope Value`, `Ranked Requests`, `Requests That Fit`, `Requests That Drop Out`, `Ask That Fits`, `Ask That Drops Out` |
| Line | X-axis `Requests[Priority Rank]`; Y-axis `Cumulative Ask By Rank` and `Budget Envelope Value` |
| Table | `Priority Rank`, `Request ID`, `Title`, `Total Ask`, `Cumulative Ask By Rank`, `Fits Budget` |

Color `Fits Budget` with `Fits Budget Color`. Drag the slider and watch the line where the cumulative ask crosses the budget.

![Budget What-If](screenshots/12-budget-what-if.png)

### Page 13: Request Detail (drill-through)

Everything about one request: a table of its main fields, its support team sign-offs and its full stage history. Section 13 shows how to make it a drill-through page.

![Request Detail](screenshots/13-request-detail.png)

### Page 14: Site Tooltip

Three cards (`Request Count`, `Total Ask`, `Overdue Requests`) and a small bar chart of requests by stage. Section 13 shows how to make it appear when you hover over a site.

## 13. Drill-through, tooltip and bookmarks

These three features are set in Power BI Desktop. They take a few clicks each.

### 13.1 Make Request Detail a drill-through page

1. Open the **Request Detail** page.
2. In **Visualizations > Build visual**, find the **Drill through** area at the bottom of the pane.
3. Drag `Requests[Request ID]` into **Add drill-through fields here**.
4. Leave **Keep all filters** on.
5. Power BI adds a back button on the page. Keep it in the top left.
6. Test it: on **Vetting Pipeline** or **Budget What-If**, right-click a request row > **Drill through > Request Detail**.
7. Right-click the page tab > **Hide page**, so people only reach it by drilling.

### 13.2 Make Site Tooltip a report page tooltip

1. Open **Site Tooltip**. In **Format page > Page information**, turn on **Allow use as tooltip**.
2. In **Format page > Canvas settings**, set **Type** to **Tooltip** (320 x 240). Move the four visuals to fit.
3. Drag `Sites[Site Name]` into the **Tooltip** fields area on the page.
4. On **Season Overview**, select **Total ask by site**. In **Format visual > General > Tooltips**, set **Type** to **Report page** and **Page** to **Site Tooltip**.
5. Hover over a site's column to see the tooltip.
6. Hide the page.

### 13.3 Bookmarks for a "focus on problems" view

1. **View > Bookmarks** and **View > Selection** to open both panes.
2. On **Vetting Pipeline**, set the season to **FY2026-27** and filter the table to SLA = Overdue. **Add** a bookmark called `Overdue only`.
3. Clear the filter and add a second bookmark called `All requests`.
4. **Insert > Buttons > Blank**. Name it "Show overdue" and set **Action > Type** to **Bookmark**, **Bookmark** to `Overdue only`. Make a second button for `All requests`.
5. Ctrl+click a button to test it while editing.

For a cleaner version, group the two buttons and use **Insert > Buttons > Navigator > Bookmark navigator**.

## 14. Conditional formatting with color measures

Instead of setting colors rule by rule in each visual, the model has **color measures** that return a hex color. Change the color once in DAX and every visual follows.

| Measure | Returns |
| --- | --- |
| `SLA Color` | Red for Overdue, amber for On hold, green for Done, grey otherwise |
| `Within Target Color` | Green at 80% or more, amber at 60% or more, red below |
| `Fits Budget Color` | Green when the request fits, red when it drops out |

How to apply one:

1. Select the visual (for example the matrix on Support Team Approvals).
2. **Format visual > Cell elements**, pick the series (`Within Target %`) and turn on **Background color**.
3. Click **fx**. Set **Format style** to **Field value** and **What field should we base this on?** to `Within Target Color`.
4. For bar charts, use **Format visual > Columns (or Bars) > Color > fx** the same way.

## 15. Methods: effort hours and savings

### Effort hours per request

Each request carries an estimate of coordinator hours, based on how much work its path takes. These weights were set for this project.

| What the request involves | Hours |
| --- | --- |
| Minor request | 4 |
| Capital request | 10 |
| Capital Project | 30 |
| Plus the IT path | +6 |
| Plus the facilities path | +6 |
| Plus a site-wide trial | +4 |
| Fast-track like-for-like | 3 in total |
| Carry-forward with no change | 2 in total |

Each coordinator has 30 hours a week for request work, or 780 hours a season (26 working weeks of request intake and vetting). `Utilization %` compares the two.

### Savings

- **Baseline** = the approved budget for the item, or the first quote when there was no budget figure.
- **Net savings** = baseline minus the final PO price.
- The report splits savings into three parts so leaders can see where they came from: **negotiated discounts**, **trade-in credits** and **bundling discounts**. **Overruns** are shown separately and never hidden inside the net figure.

In this data, purchase orders came in about $1.05M (4.5%) under baseline across the two closed seasons.

### The like-for-like fast track

A replacement with the same item and the same configuration skips most support team reviews, even if the price changed. It is marked `fast_track = Yes` and carries 3 effort hours in total.

## 16. Regenerate the data

The data is made by a seeded Python script, so it comes out the same every time. Change the seed or the rules to make a new world.

```bash
pip install openpyxl
python generator/generate_data.py    # writes data/csv and data/excel
python generator/build_sql.py        # rewrites the PostgreSQL and Snowflake scripts
python generator/build_pbip.py       # rewrites the Power BI project
```

`build_pbip.py` also checks that every column, measure, relationship and visual field in the project points at something that exists. It stops with a list of problems if not.

After you regenerate, reload the source you use (Excel needs nothing more; run the SQL scripts again for PostgreSQL or Snowflake) and refresh Power BI.

## 17. Ideas to take it further

- **Field parameters:** **Modeling > New parameter > Fields** with `Total Ask`, `Request Count` and `Annual Running Cost`, so one chart can switch its measure.
- **Calculation groups:** build "Current season / Prior season / Change" once and apply it to any measure, instead of writing a prior-season version of each.
- **Row-level security:** a role per coordinator, filtered with `People[Person] = USERPRINCIPALNAME()` through a user mapping table.
- **Incremental refresh:** on `StageHistory` and `Snapshots` when the history grows.
- **Deployment:** publish to a workspace, connect it to this Git repository and use deployment pipelines for test and production.
- **The business case:** the data already holds what a case needs: running cost, savings, cycle times and coordinator capacity.

## Screenshots to add

Take these in Power BI Desktop at 1280 x 720 and save them in `screenshots/` with these names:

| File | Page |
| --- | --- |
| `01-season-overview.png` | Season Overview, FY2026-27 |
| `02-intake-and-streams.png` | Intake and Streams |
| `03-vetting-pipeline.png` | Vetting Pipeline |
| `04-support-team-approvals.png` | Support Team Approvals |
| `05-it-and-facilities.png` | IT and Facilities |
| `06-biomed-risk-replacement.png` | Biomed Risk Replacement |
| `07-prioritization-and-funding.png` | Prioritization and Funding |
| `08-cost-and-running-impact.png` | Cost and Running Impact |
| `09-procurement-pipeline.png` | Procurement Pipeline |
| `10-value-and-savings.png` | Value and Savings, FY2025-26 |
| `11-team-workload.png` | Team Workload and Season Plan |
| `12-budget-what-if.png` | Budget What-If at $20M, FY2026-27 |
| `13-request-detail.png` | Request Detail after drilling through |

---

All data in this project is synthetic and generated for learning and portfolio use.
