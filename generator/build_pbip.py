"""
Writes the Power BI project (PBIP) for the Riverstone Capital Request Tracker:
  powerbi/Riverstone Capital Tracker.pbip
  powerbi/Riverstone Capital Tracker.SemanticModel/   (TMDL: tables, measures, relationships)
  powerbi/Riverstone Capital Tracker.Report/          (PBIR: pages and visuals)

Run after generate_data.py:  python generator/build_pbip.py
The model reads data through one Power Query function, fnGetTable, that switches between
Excel, PostgreSQL and Snowflake with the SourceType parameter.
"""

import ast
import csv
import json
import os
import shutil
import uuid

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CSV_DIR = os.path.join(ROOT, "data", "csv")
OUT = os.path.join(ROOT, "powerbi")
NAME = "Riverstone Capital Tracker"
SM = os.path.join(OUT, f"{NAME}.SemanticModel")
RP = os.path.join(OUT, f"{NAME}.Report")
NS = uuid.UUID("6f1d2c3a-1b2c-4d5e-8f90-a1b2c3d4e5f6")


def tag(*parts):
    """Stable lineage tag, so the files do not change on every run."""
    return str(uuid.uuid5(NS, "|".join(parts)))


# ---------------------------------------------------------------- column types (shared with build_sql.py)
def _sets():
    tree = ast.parse(open(os.path.join(ROOT, "generator", "build_sql.py")).read())
    found = {}
    for node in tree.body:
        if isinstance(node, ast.Assign) and isinstance(node.targets[0], ast.Name):
            n = node.targets[0].id
            if n in ("INT_COLS", "MONEY_COLS", "PCT_COLS", "DATE_COLS"):
                found[n] = ast.literal_eval(node.value)
    return found


S = _sets()
INT_COLS, MONEY_COLS, PCT_COLS, DATE_COLS = S["INT_COLS"], S["MONEY_COLS"], S["PCT_COLS"], S["DATE_COLS"]

WORDS = {"id": "ID", "it": "IT", "po": "PO", "eta": "ETA", "sla": "SLA", "pm": "PM", "us": "US",
         "opex": "Opex", "prepo": "Pre-PO", "year1": "Year 1", "fy2024": "FY2024", "fy2025": "FY2025",
         "fy2026": "FY2026"}
OVERRIDES = {"vetting_pct": "Vetting %", "pct_complete": "% Complete",
             "three_way_match": "3-Way Match", "envelope_fy2024_25": "Envelope FY2024-25",
             "envelope_fy2025_26": "Envelope FY2025-26", "envelope_fy2026_27": "Envelope FY2026-27",
             "site_code": "Site Code", "list_season": "Season", "changed_at": "Changed At",
             "days_in_from_status": "Days In From Status", "requests": "Requests In List",
             "total_ask": "List Total Ask", "avg_vetting_pct": "List Avg Vetting %", "fully_approved": "List Fully Approved",
             "it_path": "IT Path", "requisition_type": "Requisition Type"}


def friendly(c):
    if c in OVERRIDES:
        return OVERRIDES[c]
    return " ".join(WORDS.get(w, w.capitalize()) for w in c.split("_"))


def kind(c):
    if c in INT_COLS:
        return "int"
    if c in MONEY_COLS:
        return "money"
    if c in PCT_COLS:
        return "pct"
    if c == "days_in_from_status":
        return "num"
    if c == "changed_at":
        return "datetime"
    if c.endswith("_date") or c in DATE_COLS:
        return "date"
    return "text"


M_TYPE = {"int": "Int64.Type", "money": "type number", "pct": "type number", "num": "type number",
          "date": "type date", "datetime": "type datetime", "text": "type text"}


def q(name):
    """Quote a TMDL / DAX object name when it needs it."""
    if name.replace("_", "a").isalnum() and not name[0].isdigit():
        return name
    return "'" + name.replace("'", "''") + "'"


def headers(src):
    with open(os.path.join(CSV_DIR, f"{src}.csv"), encoding="utf-8") as fh:
        return next(csv.reader(fh))


# ---------------------------------------------------------------- tables loaded through Power Query
TABLES = [  # (model table, source name, description)
    ("Requests", "requests", "One row per capital request: the request list."),
    ("StageHistory", "stage_history", "One row per status change, written by the status flow."),
    ("Approvals", "approvals", "One row per request per support team sign-off."),
    ("Checklist", "checklist", "Coordinator checklist and vendor package per request."),
    ("ITAssessments", "it_assessments", "IT assessment for requests on the IT path."),
    ("FacilitiesAssessments", "facilities_assessments", "Facilities estimate for requests that need space or utility work."),
    ("BiomedRiskList", "biomed_risk_list", "Biomed risk-scored assets issued each season."),
    ("FundingDecisions", "funding_decisions", "Funding decision per request and source."),
    ("Procurement", "procurement", "Pre-PO, PO, delivery, invoice and handover per funded request."),
    ("Renewals", "renewals", "Service contract, licence and subscription renewals paid from operating budgets."),
    ("Milestones", "milestones", "Season plan tasks."),
    ("Snapshots", "snapshots", "Weekly snapshot of the request list, written by the snapshot flow."),
    ("Sites", "sites", "Riverstone Health Network sites."),
    ("Programs", "programs", "Clinical programs, their Program Manager and coordinator."),
    ("Departments", "departments", "Departments and the program they belong to."),
    ("People", "people", "Capital team members and their request capacity."),
    ("SupportTeams", "support_teams", "The support teams that sign off requests, with their targets."),
    ("FundingSources", "funding_sources", "Funding sources, rules and season envelopes."),
    ("Vendors", "vendors", "Fictional vendors."),
]

# Calculated columns added on top of the source columns: table -> [(name, DAX, dataType, format)]
CALC_COLS = {
    "Requests": [
        ("Status Order", 'SWITCH ( Requests[Status],\n'
         '    "Not Started", 1, "Pending- Request Initiation", 2, "Completed- Request Initiation", 3,\n'
         '    "Pending- Clinical", 4, "Approved- Clinical", 5, "Vendor Engagement", 6,\n'
         '    "Pending- Vendor Engagement", 7, "Completed- Vendor Engagement", 8,\n'
         '    "Pending- Support Services", 9, "Approved- Support Services", 10,\n'
         '    "Pending- Senior Leadership", 11, "Approved- Senior Leadership", 12,\n'
         '    "On Hold", 13, "Cancelled", 14, 99 )', "int64", "0"),
        ("Stage", 'SWITCH ( TRUE (),\n'
         '    Requests[Status] = "On Hold", "On hold",\n'
         '    Requests[Status] = "Cancelled", "Cancelled",\n'
         '    Requests[Status] = "Approved- Senior Leadership", "Approved",\n'
         '    CONTAINSSTRING ( Requests[Status], "Senior Leadership" ), "5 Senior Leadership",\n'
         '    CONTAINSSTRING ( Requests[Status], "Support Services" ), "4 Support Services",\n'
         '    CONTAINSSTRING ( Requests[Status], "Vendor" ), "3 Vendor Engagement",\n'
         '    CONTAINSSTRING ( Requests[Status], "Clinical" ), "2 Clinical",\n'
         '    "1 Request Initiation" )', "string", None),
        ("Cost Band", 'SWITCH ( TRUE (),\n'
         '    Requests[Total Cost] < 10000, "1 Under $10K",\n'
         '    Requests[Total Cost] < 100000, "2 $10K to $100K",\n'
         '    Requests[Total Cost] < 500000, "3 $100K to $500K",\n'
         '    Requests[Total Cost] < 1000000, "4 $500K to $1M",\n'
         '    "5 $1M and up" )', "string", None),
        ("Days To Approve", 'IF ( NOT ISBLANK ( Requests[Approved Date] ),\n'
         '    DATEDIFF ( Requests[Submitted Date], Requests[Approved Date], DAY ) )', "int64", "#,0"),
        ("Is Carry Forward", 'IF ( Requests[Carry Forward Count] > 0, "Yes", "No" )', "string", None),
    ],
    "Procurement": [
        ("Funding To PO Days", 'IF ( NOT ISBLANK ( Procurement[PO Date] ),\n'
         '    DATEDIFF ( Procurement[Funding Date], Procurement[PO Date], DAY ) )', "int64", "#,0"),
        ("PO To Delivery Days", 'IF ( NOT ISBLANK ( Procurement[Delivered Date] ),\n'
         '    DATEDIFF ( Procurement[PO Date], Procurement[Delivered Date], DAY ) )', "int64", "#,0"),
        ("Delivery To Payment Days", 'IF ( NOT ISBLANK ( Procurement[Paid Date] ),\n'
         '    DATEDIFF ( Procurement[Delivered Date], Procurement[Paid Date], DAY ) )', "int64", "#,0"),
        ("Invoice To Payment Days", 'IF ( NOT ISBLANK ( Procurement[Paid Date] ),\n'
         '    DATEDIFF ( Procurement[Invoice Date], Procurement[Paid Date], DAY ) )', "int64", "#,0"),
        ("Savings Amount", 'IF ( NOT ISBLANK ( Procurement[PO Amount] ),\n'
         '    Procurement[Baseline Amount] - Procurement[PO Amount] )', "double", "\\$#,0"),
        ("Stage Order", 'SWITCH ( Procurement[Procurement Stage],\n'
         '    "Pre-PO", 1, "Post-PO", 2, "Delivered", 3, "Payment", 4, "Reconciliation", 5,\n'
         '    "Handover complete", 6, 9 )', "int64", "0"),
    ],
    "Approvals": [
        ("Is Answered", 'IF ( Approvals[Response] <> "Pending", "Answered", "Waiting" )', "string", None),
    ],
    "BiomedRiskList": [
        ("Risk Band", 'SWITCH ( TRUE (),\n'
         '    BiomedRiskList[Total Score] >= 80, "1 High",\n'
         '    BiomedRiskList[Total Score] >= 60, "2 Medium",\n'
         '    "3 Low" )', "string", None),
        ("Has Request", 'IF ( NOT ISBLANK ( BiomedRiskList[Linked Request ID] ), "Yes", "No" )', "string", None),
    ],
}

SORT_BY = {("Requests", "Status"): "Status Order", ("Procurement", "Procurement Stage"): "Stage Order"}

# ---------------------------------------------------------------- calculated tables
DATE_DAX = """VAR StartDate = DATE ( 2023, 4, 1 )
VAR EndDate = DATE ( 2027, 3, 31 )
RETURN
    ADDCOLUMNS (
        CALENDAR ( StartDate, EndDate ),
        "Year", YEAR ( [Date] ),
        "Month Number", MONTH ( [Date] ),
        "Month", FORMAT ( [Date], "mmm" ),
        "Month Year", FORMAT ( [Date], "mmm yyyy" ),
        "Month Key", YEAR ( [Date] ) * 100 + MONTH ( [Date] ),
        "Month Start", DATE ( YEAR ( [Date] ), MONTH ( [Date] ), 1 ),
        "Fiscal Year Start", IF ( MONTH ( [Date] ) >= 4, YEAR ( [Date] ), YEAR ( [Date] ) - 1 ),
        "Fiscal Year", "FY" & IF ( MONTH ( [Date] ) >= 4, YEAR ( [Date] ), YEAR ( [Date] ) - 1 ) & "-"
            & RIGHT ( IF ( MONTH ( [Date] ) >= 4, YEAR ( [Date] ) + 1, YEAR ( [Date] ) ), 2 ),
        "Fiscal Month Number", MOD ( MONTH ( [Date] ) + 8, 12 ) + 1,
        "Fiscal Quarter", "Q" & ROUNDUP ( ( MOD ( MONTH ( [Date] ) + 8, 12 ) + 1 ) / 3, 0 ),
        "Week Start", [Date] - WEEKDAY ( [Date], 3 ),
        "Is Weekday", IF ( WEEKDAY ( [Date], 2 ) <= 5, "Yes", "No" )
    )"""
DATE_COLS_DEF = [("Date", "dateTime", "yyyy-mm-dd"), ("Year", "int64", "0"), ("Month Number", "int64", "0"),
                 ("Month", "string", None), ("Month Year", "string", None), ("Month Key", "int64", "0"),
                 ("Month Start", "dateTime", "mmm yyyy"), ("Fiscal Year Start", "int64", "0"),
                 ("Fiscal Year", "string", None), ("Fiscal Month Number", "int64", "0"),
                 ("Fiscal Quarter", "string", None), ("Week Start", "dateTime", "yyyy-mm-dd"),
                 ("Is Weekday", "string", None)]

SEASONS_DAX = """DATATABLE (
    "Season", STRING,
    "Season Index", INTEGER,
    "Season Start", DATETIME,
    "Season End", DATETIME,
    "Season Status", STRING,
    {
        { "FY2024-25", 1, "2024-04-01", "2025-03-31", "Closed" },
        { "FY2025-26", 2, "2025-04-01", "2026-03-31", "Closed" },
        { "FY2026-27", 3, "2026-04-01", "2027-03-31", "Current" }
    }
)"""
SEASON_COLS_DEF = [("Season", "string", None), ("Season Index", "int64", "0"),
                   ("Season Start", "dateTime", "yyyy-mm-dd"), ("Season End", "dateTime", "yyyy-mm-dd"),
                   ("Season Status", "string", None)]

BUDGET_DAX = """SELECTCOLUMNS (
    GENERATESERIES ( 5000000, 45000000, 500000 ),
    "Budget Envelope", [Value]
)"""

# ---------------------------------------------------------------- measures: (folder, name, DAX, format)
MEASURES = [
    # Report labels
    ("0 Labels", "As Of Date", "DATE ( 2025, 12, 15 )", "mmm d, yyyy"),
    ("0 Labels", "Selected Season", 'SELECTEDVALUE ( Seasons[Season], "All seasons" )', None),
    ("0 Labels", "Report Subtitle", '"Data as of " & FORMAT ( [As Of Date], "mmm d, yyyy" ) & "  |  " & [Selected Season]', None),
    ("0 Labels", "Days To Season Close",
     "VAR CloseDate = CALCULATE ( MAX ( Milestones[Finish Date] ), Milestones[Phase] = \"Closing\" )\n"
     "RETURN IF ( NOT ISBLANK ( CloseDate ), DATEDIFF ( [As Of Date], CloseDate, DAY ) )", "#,0"),

    # Pipeline
    ("1 Pipeline", "Request Count", "COUNTROWS ( Requests )", "#,0"),
    ("1 Pipeline", "Total Ask", "SUM ( Requests[Total Cost] )", "\\$#,0"),
    ("1 Pipeline", "Avg Request Cost", "DIVIDE ( [Total Ask], [Request Count] )", "\\$#,0"),
    ("1 Pipeline", "Avg Vetting %", "AVERAGE ( Requests[Vetting %] )", "0.0%"),
    ("1 Pipeline", "Fully Approved", "CALCULATE ( [Request Count], Requests[Vetting %] >= 1 )", "#,0"),
    ("1 Pipeline", "% Fully Approved", "DIVIDE ( [Fully Approved], [Request Count] )", "0.0%"),
    ("1 Pipeline", "Open Requests",
     'CALCULATE ( [Request Count], NOT Requests[Status] IN { "Approved- Senior Leadership", "Cancelled" } )', "#,0"),
    ("1 Pipeline", "On Hold", 'CALCULATE ( [Request Count], Requests[Status] = "On Hold" )', "#,0"),
    ("1 Pipeline", "Ask On Hold", 'CALCULATE ( [Total Ask], Requests[Status] = "On Hold" )', "\\$#,0"),
    ("1 Pipeline", "Overdue Requests", 'CALCULATE ( [Request Count], Requests[SLA Status] = "Overdue" )', "#,0"),
    ("1 Pipeline", "% Overdue", "DIVIDE ( [Overdue Requests], [Open Requests] )", "0.0%"),
    ("1 Pipeline", "Late In Current Stage", 'CALCULATE ( [Request Count], Requests[Late In Stage] = "Yes" )', "#,0"),
    ("1 Pipeline", "Avg Days Open", "AVERAGE ( Requests[Days Open] )", "#,0"),
    ("1 Pipeline", "Median Days To Approve", "MEDIAN ( Requests[Days To Approve] )", "#,0"),
    ("1 Pipeline", "Fast Track %", 'DIVIDE ( CALCULATE ( [Request Count], Requests[Fast Track] = "Yes" ), [Request Count] )', "0.0%"),
    ("1 Pipeline", "Final Quote %", 'DIVIDE ( CALCULATE ( [Request Count], Requests[Has Final Quote] = "Yes" ), [Request Count] )', "0.0%"),
    ("1 Pipeline", "Vendor Docs Complete %",
     "DIVIDE ( SUM ( Checklist[Vendor Docs Received] ), SUM ( Checklist[Vendor Docs Required] ) )", "0.0%"),
    ("1 Pipeline", "Incomplete Vendor Packages",
     "COUNTROWS ( FILTER ( Checklist, Checklist[Vendor Docs Received] < Checklist[Vendor Docs Required] ) )", "#,0"),
    ("1 Pipeline", "Status Changes", "COUNTROWS ( StageHistory )", "#,0"),
    ("1 Pipeline", "Avg Days In Stage", "AVERAGE ( StageHistory[Days In From Status] )", "#,0.0"),
    ("1 Pipeline", "Automated Moves %",
     'DIVIDE ( CALCULATE ( [Status Changes], StageHistory[Changed By Type] = "Flow" ), [Status Changes] )', "0.0%"),
    ("1 Pipeline", "Carry Forwards", 'CALCULATE ( [Request Count], Requests[Is Carry Forward] = "Yes" )', "#,0"),
    ("1 Pipeline", "Avg Times Carried",
     'CALCULATE ( AVERAGE ( Requests[Carry Forward Count] ), Requests[Is Carry Forward] = "Yes" )', "#,0.0"),
    ("1 Pipeline", "SLA Color",
     'SWITCH ( SELECTEDVALUE ( Requests[SLA Status] ),\n'
     '    "Overdue", "#D64550", "On hold", "#E8A33D", "Done", "#2E9E6A", "#8A94A6" )', None),

    # Support teams
    ("2 Support Teams", "Sign-offs", "COUNTROWS ( Approvals )", "#,0"),
    ("2 Support Teams", "Sign-offs Outstanding", 'CALCULATE ( [Sign-offs], Approvals[Response] = "Pending" )', "#,0"),
    ("2 Support Teams", "Sign-offs Declined", 'CALCULATE ( [Sign-offs], Approvals[Response] = "Reject" )', "#,0"),
    ("2 Support Teams", "Avg Turnaround Days", "AVERAGE ( Approvals[Turnaround Business Days] )", "#,0.0"),
    ("2 Support Teams", "Target Days", "AVERAGE ( SupportTeams[Target Business Days] )", "#,0"),
    ("2 Support Teams", "Turnaround vs Target", "[Avg Turnaround Days] - [Target Days]", "+#,0.0;-#,0.0;0"),
    ("2 Support Teams", "Within Target %",
     'DIVIDE (\n    CALCULATE ( [Sign-offs], Approvals[Within Target] = "Yes" ),\n'
     '    CALCULATE ( [Sign-offs], Approvals[Is Answered] = "Answered" )\n)', "0.0%"),
    ("2 Support Teams", "Within Target Color",
     'VAR p = [Within Target %]\nRETURN SWITCH ( TRUE (), ISBLANK ( p ), "#8A94A6", p >= 0.8, "#2E9E6A", p >= 0.6, "#E8A33D", "#D64550" )', None),

    # IT and facilities
    ("3 Dependencies", "IT Path Requests", 'CALCULATE ( [Request Count], Requests[IT Path] = "Yes" )', "#,0"),
    ("3 Dependencies", "Facilities Path Requests", 'CALCULATE ( [Request Count], Requests[Facilities Path] = "Yes" )', "#,0"),
    ("3 Dependencies", "Avg IT Assessment Days", "AVERAGE ( ITAssessments[Days To Complete] )", "#,0"),
    ("3 Dependencies", "Avg Facilities Days", "AVERAGE ( FacilitiesAssessments[Days To Complete] )", "#,0"),
    ("3 Dependencies", "IT Cost Total", "SUM ( Requests[IT Cost] )", "\\$#,0"),
    ("3 Dependencies", "Facilities Cost Total", "SUM ( Requests[Facilities Cost] )", "\\$#,0"),
    ("3 Dependencies", "Privacy Reviews", 'CALCULATE ( COUNTROWS ( ITAssessments ), ITAssessments[Privacy Review] = "Yes" )', "#,0"),
    ("3 Dependencies", "Imaging Requests", 'CALCULATE ( [Request Count], Requests[Is Imaging] = "Yes" )', "#,0"),

    # Biomed
    ("4 Biomed", "Assets Scored", "COUNTROWS ( BiomedRiskList )", "#,0"),
    ("4 Biomed", "Recommended Assets", 'CALCULATE ( [Assets Scored], BiomedRiskList[Recommended] = "Yes" )', "#,0"),
    ("4 Biomed", "Recommended With Request",
     'CALCULATE ( [Assets Scored], BiomedRiskList[Recommended] = "Yes", BiomedRiskList[Has Request] = "Yes" )', "#,0"),
    ("4 Biomed", "Biomed Conversion %", "DIVIDE ( [Recommended With Request], [Recommended Assets] )", "0.0%"),
    ("4 Biomed", "Avg Asset Age", "AVERAGE ( BiomedRiskList[Age Years] )", "#,0.0"),
    ("4 Biomed", "Replacement Cost Flagged",
     'CALCULATE ( SUM ( BiomedRiskList[Replacement Cost] ), BiomedRiskList[Recommended] = "Yes" )', "\\$#,0"),

    # Funding
    ("5 Funding", "Funding Requested", "SUM ( FundingDecisions[Amount Requested] )", "\\$#,0"),
    ("5 Funding", "Amount Funded", "SUM ( FundingDecisions[Amount Allocated] )", "\\$#,0"),
    ("5 Funding", "Funded %",
     'DIVIDE ( [Amount Funded],\n    CALCULATE ( [Funding Requested], FundingDecisions[Decision] <> "Submitted" ) )', "0.0%"),
    ("5 Funding", "Funded Requests",
     'CALCULATE ( DISTINCTCOUNT ( FundingDecisions[Request ID] ), FundingDecisions[Decision] IN { "Funded", "Partially Funded" } )', "#,0"),
    ("5 Funding", "Deferred Requests", 'CALCULATE ( DISTINCTCOUNT ( FundingDecisions[Request ID] ), FundingDecisions[Decision] = "Deferred" )', "#,0"),
    ("5 Funding", "Deferred With Reason %",
     'DIVIDE (\n    CALCULATE ( [Request Count], Requests[Funding Status] = "Deferred", Requests[Deferral Reason] <> "" ),\n'
     '    CALCULATE ( [Request Count], Requests[Funding Status] = "Deferred" )\n)', "0.0%"),
    ("5 Funding", "Province Share %",
     'DIVIDE ( CALCULATE ( [Amount Funded], FundingSources[Source Type] = "Province" ), [Amount Funded] )', "0.0%"),
    ("5 Funding", "Season Envelope",
     'VAR s = SELECTEDVALUE ( Seasons[Season] )\nRETURN\n    SWITCH ( s,\n'
     '        "FY2024-25", SUM ( FundingSources[Envelope FY2024-25] ),\n'
     '        "FY2025-26", SUM ( FundingSources[Envelope FY2025-26] ),\n'
     '        "FY2026-27", SUM ( FundingSources[Envelope FY2026-27] ),\n'
     '        SUM ( FundingSources[Envelope FY2024-25] ) + SUM ( FundingSources[Envelope FY2025-26] ) + SUM ( FundingSources[Envelope FY2026-27] ) )', "\\$#,0"),
    ("5 Funding", "Envelope Used %", "DIVIDE ( [Amount Funded], [Season Envelope] )", "0.0%"),
    ("5 Funding", "Urgent Requests Funded",
     'CALCULATE ( [Request Count], Requests[Stream] = "Urgent replacement", Requests[Funding Status] IN { "Funded", "Partially Funded" } )', "#,0"),
    ("5 Funding", "Past Seasons Still Waiting",
     'CALCULATE ( [Request Count], Requests[Is Carry Forward] = "Yes", Requests[Funding Status] IN { "Submitted", "Not submitted" } )', "#,0"),

    # Season over season (season index, because seasons are not calendar years)
    ("6 Season Over Season", "Total Ask Prior Season",
     "VAR i = SELECTEDVALUE ( Seasons[Season Index] )\nRETURN\n"
     "    IF ( NOT ISBLANK ( i ), CALCULATE ( [Total Ask], REMOVEFILTERS ( Seasons ), Seasons[Season Index] = i - 1 ) )", "\\$#,0"),
    ("6 Season Over Season", "Ask Growth %", "DIVIDE ( [Total Ask] - [Total Ask Prior Season], [Total Ask Prior Season] )", "0.0%"),
    ("6 Season Over Season", "Funded Prior Season",
     "VAR i = SELECTEDVALUE ( Seasons[Season Index] )\nRETURN\n"
     "    IF ( NOT ISBLANK ( i ), CALCULATE ( [Amount Funded], REMOVEFILTERS ( Seasons ), Seasons[Season Index] = i - 1 ) )", "\\$#,0"),
    ("6 Season Over Season", "Extra Funding Won", "IF ( NOT ISBLANK ( [Funded Prior Season] ), [Amount Funded] - [Funded Prior Season] )", "\\$#,0"),
    ("6 Season Over Season", "Requests Prior Season",
     "VAR i = SELECTEDVALUE ( Seasons[Season Index] )\nRETURN\n"
     "    IF ( NOT ISBLANK ( i ), CALCULATE ( [Request Count], REMOVEFILTERS ( Seasons ), Seasons[Season Index] = i - 1 ) )", "#,0"),
    ("6 Season Over Season", "Submissions FYTD", 'CALCULATE ( [Request Count], DATESYTD ( \'Date\'[Date], "3/31" ) )', "#,0"),

    # Cost and running impact
    ("7 Cost", "Equipment Total", "SUM ( Requests[Equipment Cost] )", "\\$#,0"),
    ("7 Cost", "Service Agreement Total", "SUM ( Requests[Service Agreement Cost] )", "\\$#,0"),
    ("7 Cost", "Contingency Total", "SUM ( Requests[Contingency] )", "\\$#,0"),
    ("7 Cost", "Annual Running Cost", "SUM ( Requests[Annual Opex] )", "\\$#,0"),
    ("7 Cost", "Net New Running Cost Pending",
     'CALCULATE ( [Annual Running Cost], Requests[Opex Type] = "Net new, pending" )', "\\$#,0"),
    ("7 Cost", "Renewal Count", "COUNTROWS ( Renewals )", "#,0"),
    ("7 Cost", "Renewal Annual Cost", "SUM ( Renewals[Annual Cost] )", "\\$#,0"),
    ("7 Cost", "Renewals Due In 180 Days",
     "CALCULATE ( [Renewal Count], Renewals[Renewal Due Date] <= [As Of Date] + 180, Renewals[Renewal Status] <> \"Renewed\" )", "#,0"),

    # Procurement
    ("8 Procurement", "Funded Items In Procurement", "COUNTROWS ( Procurement )", "#,0"),
    ("8 Procurement", "POs Issued", "CALCULATE ( [Funded Items In Procurement], NOT ISBLANK ( Procurement[PO Date] ) )", "#,0"),
    ("8 Procurement", "PO Value", "SUM ( Procurement[PO Amount] )", "\\$#,0"),
    ("8 Procurement", "Avg Funding To PO Days", "AVERAGE ( Procurement[Funding To PO Days] )", "#,0"),
    ("8 Procurement", "Avg PO To Delivery Days", "AVERAGE ( Procurement[PO To Delivery Days] )", "#,0"),
    ("8 Procurement", "Avg Delivery To Payment Days", "AVERAGE ( Procurement[Delivery To Payment Days] )", "#,0"),
    ("8 Procurement", "ETA At Risk",
     'CALCULATE ( [Funded Items In Procurement], Procurement[ETA Slipped] = "Yes", ISBLANK ( Procurement[Delivered Date] ) )', "#,0"),
    ("8 Procurement", "ETA Slipped %",
     'DIVIDE ( CALCULATE ( [POs Issued], Procurement[ETA Slipped] = "Yes" ), [POs Issued] )', "0.0%"),
    ("8 Procurement", "Invoices Past 25 Days",
     "COUNTROWS ( FILTER ( Procurement,\n"
     "    NOT ISBLANK ( Procurement[Invoice Date] )\n"
     "        && COALESCE ( Procurement[Paid Date], [As Of Date] ) - Procurement[Invoice Date] > 25 ) )", "#,0"),
    ("8 Procurement", "3-Way Match Pass %",
     'DIVIDE (\n    CALCULATE ( [Funded Items In Procurement], Procurement[3-Way Match] = "Pass" ),\n'
     '    CALCULATE ( [Funded Items In Procurement], Procurement[3-Way Match] <> "" )\n)', "0.0%"),
    ("8 Procurement", "PO Value By PO Date",
     "CALCULATE ( [PO Value],\n    USERELATIONSHIP ( Procurement[PO Date], 'Date'[Date] ),\n"
     "    CROSSFILTER ( Requests[Submitted Date], 'Date'[Date], NONE ) )", "\\$#,0"),
    ("8 Procurement", "PO Value FYTD",
     "CALCULATE ( [PO Value By PO Date], DATESYTD ( 'Date'[Date], \"3/31\" ) )", "\\$#,0"),

    # Value and savings
    ("9 Savings", "Baseline On POs", "CALCULATE ( SUM ( Procurement[Baseline Amount] ), NOT ISBLANK ( Procurement[PO Amount] ) )", "\\$#,0"),
    ("9 Savings", "Net Savings", "SUM ( Procurement[Savings Amount] )", "\\$#,0"),
    ("9 Savings", "Savings %", "DIVIDE ( [Net Savings], [Baseline On POs] )", "0.0%"),
    ("9 Savings", "Negotiated Discounts", "SUM ( Procurement[Negotiated Discount] )", "\\$#,0"),
    ("9 Savings", "Trade-in Credits", "SUM ( Procurement[Trade In Credit] )", "\\$#,0"),
    ("9 Savings", "Bundling Discounts", "SUM ( Procurement[Bundling Discount] )", "\\$#,0"),
    ("9 Savings", "Overruns", "SUM ( Procurement[Overrun] )", "\\$#,0"),

    # Workload and plan
    ("10 Workload", "Effort Hours Total", "SUM ( Requests[Effort Hours] )", "#,0"),
    ("10 Workload", "Capacity Hours",
     'CALCULATE ( SUM ( People[Season Capacity Hours] ), People[Role] = "Capital Coordinator" ) * COUNTROWS ( VALUES ( Seasons[Season] ) )', "#,0"),
    ("10 Workload", "Utilization %", "DIVIDE ( [Effort Hours Total], [Capacity Hours] )", "0.0%"),
    ("10 Workload", "Plan Tasks", "COUNTROWS ( Milestones )", "#,0"),
    ("10 Workload", "Plan % Complete", "AVERAGE ( Milestones[% Complete] )", "0.0%"),
    ("10 Workload", "Late Milestones",
     "COUNTROWS ( FILTER ( Milestones, Milestones[Forecast Finish Date] > Milestones[Finish Date] ) )", "#,0"),
    ("10 Workload", "Snapshot Ask", "SUM ( Snapshots[List Total Ask] )", "\\$#,0"),
    ("10 Workload", "Snapshot Overdue", "SUM ( Snapshots[Overdue] )", "#,0"),
    ("10 Workload", "Snapshot Avg Vetting %", "AVERAGE ( Snapshots[List Avg Vetting %] )", "0.0%"),

    # Budget what-if
    ("11 What-If", "Budget Envelope Value", "SELECTEDVALUE ( BudgetEnvelope[Budget Envelope], 20000000 )", "\\$#,0"),
    ("11 What-If", "Cumulative Ask By Rank",
     "VAR CurrentRank = MAX ( Requests[Priority Rank] )\n"
     "VAR CurrentSeason = SELECTEDVALUE ( Requests[Season], \"FY2026-27\" )\n"
     "RETURN\n"
     "    IF ( NOT ISBLANK ( CurrentRank ),\n"
     "        CALCULATE ( [Total Ask],\n"
     "            ALLSELECTED ( Requests ),\n"
     "            Requests[Priority Rank] <= CurrentRank,\n"
     "            Requests[Season] = CurrentSeason ) )", "\\$#,0"),
    ("11 What-If", "Fits Budget", 'IF ( ISBLANK ( [Cumulative Ask By Rank] ), BLANK (),\n'
     '    IF ( [Cumulative Ask By Rank] <= [Budget Envelope Value], "Fits", "Drops out" ) )', None),
    ("11 What-If", "Fits Budget Color", 'IF ( [Fits Budget] = "Fits", "#2E9E6A", "#D64550" )', None),
    ("11 What-If", "Ranked Ask",
     "CALCULATE ( [Total Ask], NOT ISBLANK ( Requests[Priority Rank] ) )", "\\$#,0"),
    ("11 What-If", "Ask That Fits",
     "SUMX (\n    FILTER ( VALUES ( Requests[Request ID] ),\n"
     "        VAR c = [Cumulative Ask By Rank] RETURN NOT ISBLANK ( c ) && c <= [Budget Envelope Value] ),\n"
     "    [Total Ask] )", "\\$#,0"),
    ("11 What-If", "Requests That Fit",
     "COUNTROWS ( FILTER ( VALUES ( Requests[Request ID] ),\n"
     "    VAR c = [Cumulative Ask By Rank] RETURN NOT ISBLANK ( c ) && c <= [Budget Envelope Value] ) )", "#,0"),
    ("11 What-If", "Ranked Requests", "CALCULATE ( [Request Count], NOT ISBLANK ( Requests[Priority Rank] ) )", "#,0"),
    ("11 What-If", "Requests That Drop Out", "[Ranked Requests] - [Requests That Fit]", "#,0"),
    ("11 What-If", "Ask That Drops Out", "[Ranked Ask] - [Ask That Fits]", "\\$#,0"),
]

# ---------------------------------------------------------------- relationships: (from table, from col, to table, to col, active)
RELS = [
    ("Requests", "Site Code", "Sites", "Site Code", True),
    ("Requests", "Department", "Departments", "Department", True),
    ("Requests", "Program", "Programs", "Program", True),
    ("Requests", "Coordinator", "People", "Person", True),
    ("Requests", "Vendor", "Vendors", "Vendor", True),
    ("Requests", "Season", "Seasons", "Season", True),
    ("Requests", "Submitted Date", "Date", "Date", True),
    ("Requests", "Approved Date", "Date", "Date", False),
    ("StageHistory", "Request ID", "Requests", "Request ID", True),
    ("Approvals", "Request ID", "Requests", "Request ID", True),
    ("Approvals", "Team", "SupportTeams", "Team", True),
    ("Checklist", "Request ID", "Requests", "Request ID", True),
    ("ITAssessments", "Request ID", "Requests", "Request ID", True),
    ("FacilitiesAssessments", "Request ID", "Requests", "Request ID", True),
    ("FundingDecisions", "Request ID", "Requests", "Request ID", True),
    ("FundingDecisions", "Funding Source", "FundingSources", "Funding Source", True),
    ("Procurement", "Request ID", "Requests", "Request ID", True),
    ("Procurement", "PO Date", "Date", "Date", False),
    ("BiomedRiskList", "Site Code", "Sites", "Site Code", True),
    ("BiomedRiskList", "Department", "Departments", "Department", True),
    ("BiomedRiskList", "Season", "Seasons", "Season", True),
    ("Renewals", "Site Code", "Sites", "Site Code", True),
    ("Renewals", "Department", "Departments", "Department", True),
    ("Milestones", "Season", "Seasons", "Season", True),
    ("Snapshots", "Season", "Seasons", "Season", True),
]


# ================================================================ writers
def write(path, text):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)


def wjson(path, obj):
    write(path, json.dumps(obj, indent=2, ensure_ascii=False) + "\n")


def indent(text, tabs):
    pad = "\t" * tabs
    return "\n".join(pad + line if line.strip() else "" for line in text.split("\n"))


def column_block(table, name, dtype, fmt, source=None, dax=None, hidden=False, sort_by=None,
                 summarize="none", inferred=False, extra=None):
    head = f"\tcolumn {q(name)}"
    if dax is not None:
        if "\n" in dax:
            head += " =\n" + indent(dax, 3)
        else:
            head += f" = {dax}"
    lines = [head, f"\t\tdataType: {dtype}"]
    if inferred:
        lines.append("\t\tisNameInferred")
    if hidden:
        lines.append("\t\tisHidden")
    if fmt:
        lines.append(f"\t\tformatString: {fmt}")
    lines.append(f"\t\tlineageTag: {tag(table, 'col', name)}")
    lines.append(f"\t\tsummarizeBy: {summarize}")
    if source is not None:
        lines.append(f"\t\tsourceColumn: {source}")
    if sort_by:
        lines.append(f"\t\tsortByColumn: {q(sort_by)}")
    for e in extra or []:
        lines.append(f"\t\t{e}")
    lines.append("")
    lines.append("\t\tannotation SummarizationSetBy = Automatic")
    if dtype == "dateTime" and source is not None and dax is None and not inferred:
        lines.append("")
        lines.append("\t\tannotation UnderlyingDateTimeDataType = Date")
    return "\n".join(lines) + "\n"


def m_partition(table, src, cols):
    renames = ", ".join(f'{{"{c}", "{friendly(c)}"}}' for c in cols)
    types = ", ".join(f'{{"{friendly(c)}", {M_TYPE[kind(c)]}}}' for c in cols)
    m = (f"let\n"
         f"    Source = fnGetTable(\"{src}\"),\n"
         f"    Renamed = Table.RenameColumns(Source, {{{renames}}}, MissingField.Ignore),\n"
         f"    Typed = Table.TransformColumnTypes(Renamed, {{{types}}}, \"en-US\")\n"
         f"in\n"
         f"    Typed")
    return f"\tpartition {q(table)} = m\n\t\tmode: import\n\t\tsource =\n{indent(m, 4)}\n"


def table_import(table, src, desc):
    cols = headers(src)
    out = [f"/// {desc}", f"table {q(table)}", f"\tlineageTag: {tag(table)}", ""]
    for c in cols:
        k = kind(c)
        f = friendly(c)
        dtype = {"int": "int64", "money": "double", "pct": "double", "num": "double",
                 "date": "dateTime", "datetime": "dateTime", "text": "string"}[k]
        fmt = {"int": "0", "money": "\\$#,0", "pct": "0%", "num": "#,0.0", "date": "yyyy-mm-dd",
               "datetime": "yyyy-mm-dd hh:nn", "text": None}[k]
        summ = "sum" if k == "money" else "none"
        out.append(column_block(table, f, dtype, fmt, source=f, summarize=summ,
                                sort_by=SORT_BY.get((table, f))))
    for name, dax, dtype, fmt in CALC_COLS.get(table, []):
        out.append(column_block(table, name, dtype, fmt, dax=dax))
    out.append(m_partition(table, src, cols))
    out.append("\tannotation PBI_ResultType = Table\n")
    return "\n".join(out)


def table_calc(table, desc, dax, cols, data_category=None, key=None, sorts=None, hidden_cols=()):
    out = [f"/// {desc}", f"table {q(table)}", f"\tlineageTag: {tag(table)}"]
    if data_category:
        out.append(f"\tdataCategory: {data_category}")
    out.append("")
    for name, dtype, fmt in cols:
        extra = ["isKey"] if name == key else None
        out.append(column_block(table, name, dtype, fmt, source=f"[{name}]", inferred=True,
                                sort_by=(sorts or {}).get(name), hidden=name in hidden_cols, extra=extra))
    out.append(f"\tpartition {q(table)} = calculated\n\t\tmode: import\n\t\tsource =\n{indent(dax, 4)}\n")
    out.append("\tannotation PBI_Id = " + tag(table, "id").replace("-", "") + "\n")
    return "\n".join(out)


def table_measures():
    out = ["/// All report measures, grouped into display folders.", "table _Measures",
           f"\tlineageTag: {tag('_Measures')}", ""]
    for folder, name, dax, fmt in MEASURES:
        if "\n" in dax:
            line = f"\tmeasure {q(name)} =\n{indent(dax, 3)}"
        else:
            line = f"\tmeasure {q(name)} = {dax}"
        lines = [line]
        if fmt:
            lines.append(f"\t\tformatString: {fmt}")
        lines.append(f"\t\tdisplayFolder: {folder}")
        lines.append(f"\t\tlineageTag: {tag('_Measures', name)}")
        out.append("\n".join(lines) + "\n")
    out.append(column_block("_Measures", "Placeholder", "int64", "0", source="[Placeholder]",
                            inferred=True, hidden=True))
    out.append('\tpartition _Measures = calculated\n\t\tmode: import\n\t\tsource = ROW ( "Placeholder", 0 )\n')
    out.append("\tannotation PBI_Id = " + tag("_Measures", "id").replace("-", "") + "\n")
    return "\n".join(out)


EXPRESSIONS = r'''expression SourceType = "Excel" meta [IsParameterQuery=true, List={"Excel", "PostgreSQL", "Snowflake"}, DefaultValue="Excel", Type="Text", IsParameterQueryRequired=true]
	lineageTag: {t1}

	annotation PBI_ResultType = Text

	annotation PBI_NavigationStepName = Navigation

expression ExcelPath = "C:\Riverstone\capital-request-tracker\data\excel\Riverstone_Capital_Data.xlsx" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
	lineageTag: {t2}

	annotation PBI_ResultType = Text

expression PgServer = "localhost:5432" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
	lineageTag: {t3}

	annotation PBI_ResultType = Text

expression PgDatabase = "riverstone" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
	lineageTag: {t4}

	annotation PBI_ResultType = Text

expression SfServer = "your_account.snowflakecomputing.com" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
	lineageTag: {t5}

	annotation PBI_ResultType = Text

expression SfWarehouse = "RIVERSTONE_WH" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
	lineageTag: {t6}

	annotation PBI_ResultType = Text

expression SfDatabase = "RIVERSTONE" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
	lineageTag: {t7}

	annotation PBI_ResultType = Text

expression SfSchema = "CAPITAL" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
	lineageTag: {t8}

	annotation PBI_ResultType = Text

/// Returns one source table with lower-case column names, from Excel, PostgreSQL or Snowflake.
expression fnGetTable =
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
	lineageTag: {t9}

	annotation PBI_ResultType = Function
'''


def build_model():
    d = os.path.join(SM, "definition")
    wjson(os.path.join(SM, "definition.pbism"), {"version": "4.2", "settings": {}})
    write(os.path.join(d, "database.tmdl"), "database\n\tcompatibilityLevel: 1606\n\n")
    names = [t[0] for t in TABLES] + ["Date", "Seasons", "BudgetEnvelope", "_Measures"]
    params = ["SourceType", "ExcelPath", "PgServer", "PgDatabase", "SfServer", "SfWarehouse", "SfDatabase",
              "SfSchema", "fnGetTable"]
    model = ["model Model", "\tculture: en-US", "\tdefaultPowerBIDataSourceVersion: powerBI_V3",
             "\tsourceQueryCulture: en-US", "\tdataAccessOptions", "\t\tlegacyRedirects",
             "\t\treturnErrorValuesAsNull", "",
             "annotation __PBI_TimeIntelligenceEnabled = 0", "",
             "annotation PBI_QueryOrder = " + json.dumps(params + [t[0] for t in TABLES]).replace('","', '", "'), "",
             "annotation PBI_ProTooling = [\"DevMode\"]", ""]
    model += [f"ref table {q(n)}" for n in names]
    model += ["", "ref cultureInfo en-US", ""]
    write(os.path.join(d, "model.tmdl"), "\n".join(model) + "\n")
    write(os.path.join(d, "cultures", "en-US.tmdl"),
          'cultureInfo en-US\n\n\tlinguisticMetadata =\n\t\t\t{\n\t\t\t  "Version": "1.0.0",\n'
          '\t\t\t  "Language": "en-US"\n\t\t\t}\n\t\tcontentType: json\n\n')
    exp = EXPRESSIONS
    for i in range(1, 10):
        exp = exp.replace("{t%d}" % i, tag("expr", str(i)))
    write(os.path.join(d, "expressions.tmdl"), exp)
    for table, src, desc in TABLES:
        write(os.path.join(d, "tables", f"{table}.tmdl"), table_import(table, src, desc))
    write(os.path.join(d, "tables", "Date.tmdl"),
          table_calc("Date", "Calendar with a fiscal year that starts April 1. Marked as the date table.",
                     DATE_DAX, DATE_COLS_DEF, data_category="Time", key="Date",
                     sorts={"Month": "Fiscal Month Number", "Month Year": "Month Key"}))
    write(os.path.join(d, "tables", "Seasons.tmdl"),
          table_calc("Seasons", "The three funding seasons (fiscal years April 1 to March 31).",
                     SEASONS_DAX, SEASON_COLS_DEF))
    write(os.path.join(d, "tables", "BudgetEnvelope.tmdl"),
          table_calc("BudgetEnvelope", "What-if parameter: a budget from $5M to $45M in $500K steps.",
                     BUDGET_DAX, [("Budget Envelope", "double", "\\$#,0")]))
    write(os.path.join(d, "tables", "_Measures.tmdl"), table_measures())
    rel = []
    for ft, fc, tt, tc, active in RELS:
        block = [f"relationship {tag('rel', ft, fc, tt, tc)}"]
        if not active:
            block.append("\tisActive: false")
        block.append(f"\tfromColumn: {q(ft)}.{q(fc)}")
        block.append(f"\ttoColumn: {q(tt)}.{q(tc)}")
        rel.append("\n".join(block) + "\n")
    write(os.path.join(d, "relationships.tmdl"), "\n".join(rel))


# ================================================================ report (PBIR)
SCHEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition"
M = "_Measures"
ALIAS = {"Requests": "Request Count", "Contingency": "Contingency Total", "IT Cost": "IT Cost Total",
         "Facilities Cost": "Facilities Cost Total", "Equipment Cost": "Equipment Total",
         "Service Agreement Cost": "Service Agreement Total", "Effort Hours": "Effort Hours Total"}


def fld(entity, prop):
    k = "Measure" if entity == M else "Column"
    return {k: {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}}


def lit(v):
    return {"expr": {"Literal": {"Value": v}}}


class Page:
    def __init__(self, name, display):
        self.name, self.display, self.visuals, self.z = name, display, [], 0

    def add(self, vid, vtype, x, y, w, h, roles, title=None, sort=None, objects=None):
        self.z += 1
        roles = {r: [(e, ALIAS.get(pr, pr) if e == M else pr) for e, pr in items] for r, items in roles.items()}
        if sort and sort[0] == M:
            sort = (M, ALIAS.get(sort[1], sort[1]), sort[2])
        query = {"queryState": {role: {"projections": [
            {"field": fld(e, p), "queryRef": f"{e}.{p}"} for e, p in items]} for role, items in roles.items()}}
        if sort:
            e, p, direction = sort
            query["sortDefinition"] = {"sort": [{"field": fld(e, p), "direction": direction}],
                                       "isDefaultSort": False}
        visual = {"visualType": vtype, "query": query}
        if objects:
            visual["objects"] = objects
        visual["drillFilterOtherVisuals"] = True
        if title:
            visual["visualContainerObjects"] = {"title": [{"properties": {"show": lit("true"),
                                                                           "text": lit(f"'{title}'")}}]}
        self.visuals.append({"$schema": f"{SCHEMA}/visualContainer/2.0.0/schema.json", "name": vid,
                             "position": {"x": x, "y": y, "z": self.z * 100, "width": w, "height": h,
                                          "tabOrder": self.z * 100},
                             "visual": visual})

    # common building blocks
    def header(self, slicers=(("Seasons", "Season"), ("Sites", "Site Name"))):
        self.add(f"{self.name}hdr", "card", 20, 10, 560, 75, {"Values": [(M, "Report Subtitle")]},
                 title=self.display,
                 objects={"categoryLabels": [{"properties": {"show": lit("false")}}],
                          "labels": [{"properties": {"fontSize": lit("14D")}}]})
        x = 600
        for i, (e, p) in enumerate(slicers):
            self.add(f"{self.name}sl{i}", "slicer", x, 10, 650 // len(slicers) - 10, 75, {"Values": [(e, p)]})
            x += 650 // len(slicers)

    def cards(self, measures, y=95, h=100):
        n = len(measures)
        w = (1240 - 20 * (n - 1)) // n
        for i, m in enumerate(measures):
            self.add(f"{self.name}c{i}", "card", 20 + i * (w + 20), y, w, h, {"Values": [(M, m)]})

    def write(self):
        base = os.path.join(RP, "definition", "pages", self.name)
        wjson(os.path.join(base, "page.json"),
              {"$schema": f"{SCHEMA}/page/1.0.0/schema.json", "name": self.name, "displayName": self.display,
               "displayOption": "FitToPage", "height": 720, "width": 1280})
        for v in self.visuals:
            wjson(os.path.join(base, "visuals", v["name"], "visual.json"), v)


R = "Requests"


def build_pages():
    pages = []

    p = Page("overview", "Season Overview")
    p.header()
    p.cards(["Requests", "Total Ask", "Avg Vetting %", "% Fully Approved", "Overdue Requests", "Days To Season Close"])
    p.add("ovstage", "clusteredBarChart", 20, 210, 610, 240, {"Category": [(R, "Stage")], "Y": [(M, "Request Count")]},
          title="Requests by stage", sort=(R, "Stage", "Ascending"))
    p.add("ovsite", "clusteredColumnChart", 650, 210, 610, 240,
          {"Category": [("Sites", "Site Name")], "Y": [(M, "Total Ask")]}, title="Total ask by site")
    p.add("ovtrend", "lineChart", 20, 465, 610, 235,
          {"Category": [("Snapshots", "Snapshot Date")], "Y": [(M, "Snapshot Avg Vetting %")]},
          title="Weekly vetting progress (snapshot flow)")
    p.add("ovprog", "tableEx", 650, 465, 610, 235,
          {"Values": [("Programs", "Program"), (M, "Request Count"), (M, "Total Ask"), (M, "Avg Vetting %"),
                      (M, "Overdue Requests")]}, title="Programs at a glance", sort=(M, "Total Ask", "Descending"))
    pages.append(p)

    p = Page("intake", "Intake and Streams")
    p.header()
    p.cards(["Requests", "Final Quote %", "Fast Track %", "Carry Forwards", "Avg Times Carried"])
    p.add("instream", "donutChart", 20, 210, 400, 490, {"Category": [(R, "Stream")], "Y": [(M, "Request Count")]},
          title="Requests by stream")
    p.add("inneed", "clusteredBarChart", 440, 210, 400, 240, {"Category": [(R, "Need Type")], "Y": [(M, "Request Count")]},
          title="Requests by need type", sort=(M, "Requests", "Descending"))
    p.add("incat", "hundredPercentStackedBarChart", 440, 465, 400, 235,
          {"Category": [("Sites", "Site Name")], "Y": [(M, "Request Count")], "Series": [(R, "Category")]},
          title="Category mix by site")
    p.add("inmonth", "clusteredColumnChart", 860, 210, 400, 490,
          {"Category": [("Date", "Month Year")], "Y": [(M, "Request Count")]},
          title="Submissions by month", sort=("Date", "Month Year", "Ascending"))
    pages.append(p)

    p = Page("pipeline", "Vetting Pipeline")
    p.header()
    p.cards(["Open Requests", "On Hold", "Ask On Hold", "Late In Current Stage", "Incomplete Vendor Packages",
             "Automated Moves %"])
    p.add("pistatus", "clusteredColumnChart", 20, 210, 610, 240, {"Category": [(R, "Status")], "Y": [(M, "Request Count")]},
          title="Requests by status", sort=(R, "Status", "Ascending"))
    p.add("pidays", "clusteredBarChart", 650, 210, 610, 240,
          {"Category": [("StageHistory", "From Status")], "Y": [(M, "Avg Days In Stage")]},
          title="Average days spent in each status", sort=(M, "Avg Days In Stage", "Descending"))
    p.add("pihold", "treemap", 20, 465, 400, 235, {"Group": [(R, "Hold Reason")], "Values": [(M, "Ask On Hold")]},
          title="Dollars blocked by hold reason")
    p.add("pidecomp", "decompositionTreeVisual", 440, 465, 820, 235,
          {"Analyze": [(M, "Open Requests")],
           "ExplainBy": [(R, "Stage"), ("Sites", "Site Name"), ("Programs", "Program"), (R, "Coordinator")]},
          title="Where open requests sit")
    pages.append(p)

    p = Page("approvals", "Support Team Approvals")
    p.header()
    p.cards(["Sign-offs", "Sign-offs Outstanding", "Sign-offs Declined", "Avg Turnaround Days", "Within Target %"])
    p.add("apteam", "clusteredBarChart", 20, 210, 610, 490,
          {"Category": [("SupportTeams", "Team")], "Y": [(M, "Avg Turnaround Days"), (M, "Target Days")]},
          title="Average turnaround vs target (business days)", sort=(M, "Avg Turnaround Days", "Descending"))
    p.add("aptable", "tableEx", 650, 210, 610, 240,
          {"Values": [("SupportTeams", "Team"), (M, "Sign-offs"), (M, "Avg Turnaround Days"), (M, "Target Days"),
                      (M, "Turnaround vs Target"), (M, "Within Target %"), (M, "Sign-offs Outstanding")]},
          title="Team scorecard", sort=(M, "Turnaround vs Target", "Descending"))
    p.add("apmatrix", "pivotTable", 650, 465, 610, 235,
          {"Rows": [("Sites", "Site Name")], "Columns": [("SupportTeams", "Team")], "Values": [(M, "Within Target %")]},
          title="Within target % by site and team")
    pages.append(p)

    p = Page("dependencies", "IT and Facilities")
    p.header()
    p.cards(["IT Path Requests", "Avg IT Assessment Days", "IT Cost", "Facilities Path Requests",
             "Avg Facilities Days", "Facilities Cost"])
    p.add("depprop", "clusteredColumnChart", 20, 210, 400, 240,
          {"Category": [("ITAssessments", "Proposal Type")], "Y": [(M, "Avg IT Assessment Days")]},
          title="IT assessment days by proposal type")
    p.add("depfac", "clusteredColumnChart", 440, 210, 400, 240,
          {"Category": [("FacilitiesAssessments", "Work Type")], "Y": [(M, "Avg Facilities Days")]},
          title="Facilities days by work type")
    p.add("depimg", "donutChart", 860, 210, 400, 240, {"Category": [(R, "Is Imaging")], "Y": [(M, "Request Count")]},
          title="Imaging requests (extra Imaging Biomed sign-off)")
    p.add("deptable", "tableEx", 20, 465, 1240, 235,
          {"Values": [(R, "Request ID"), (R, "Title"), ("Sites", "Site Name"), (R, "IT Path"), (R, "Facilities Path"),
                      (R, "IT Cost"), (R, "Facilities Cost"), (R, "Status")]},
          title="Requests with IT or facilities work", sort=(R, "IT Cost", "Descending"))
    pages.append(p)

    p = Page("biomed", "Biomed Risk Replacement")
    p.header(slicers=(("Seasons", "Season"), ("BiomedRiskList", "Program")))
    p.cards(["Assets Scored", "Recommended Assets", "Recommended With Request", "Biomed Conversion %",
             "Replacement Cost Flagged"])
    p.add("bmdec", "clusteredBarChart", 20, 210, 610, 240,
          {"Category": [("BiomedRiskList", "PM Decision")], "Y": [(M, "Recommended Assets")]},
          title="Program Manager decisions on recommended assets", sort=(M, "Recommended Assets", "Descending"))
    p.add("bmage", "clusteredColumnChart", 650, 210, 610, 240,
          {"Category": [("BiomedRiskList", "Program")], "Y": [(M, "Avg Asset Age")]}, title="Average asset age by program",
          sort=(M, "Avg Asset Age", "Descending"))
    p.add("bmprog", "tableEx", 20, 465, 610, 235,
          {"Values": [("BiomedRiskList", "Program"), (M, "Recommended Assets"), (M, "Recommended With Request"),
                      (M, "Biomed Conversion %")]},
          title="Conversion by program", sort=(M, "Biomed Conversion %", "Ascending"))
    p.add("bmrisk", "donutChart", 650, 465, 610, 235, {"Category": [("BiomedRiskList", "Risk Band")],
                                                         "Y": [(M, "Assets Scored")]}, title="Assets by risk band")
    pages.append(p)

    p = Page("funding", "Prioritization and Funding")
    p.header()
    p.cards(["Funding Requested", "Amount Funded", "Funded %", "Envelope Used %", "Province Share %",
             "Deferred Requests"])
    p.add("fusource", "clusteredBarChart", 20, 210, 610, 240,
          {"Category": [("FundingSources", "Funding Source")], "Y": [(M, "Amount Funded")]},
          title="Funded by source", sort=(M, "Amount Funded", "Descending"))
    p.add("fudefer", "donutChart", 650, 210, 610, 240, {"Category": [(R, "Deferral Reason")], "Y": [(M, "Request Count")]},
          title="Why requests were deferred")
    p.add("fuseason", "clusteredColumnChart", 20, 465, 610, 235,
          {"Category": [("Seasons", "Season")], "Y": [(M, "Funding Requested"), (M, "Amount Funded")]},
          title="Asked vs funded by season")
    p.add("furank", "tableEx", 650, 465, 610, 235,
          {"Values": [(R, "Priority Rank"), (R, "Request ID"), (R, "Title"), (R, "Total Cost"),
                      (R, "Prioritization Outcome"), (R, "Funding Status")]},
          title="Ranked list", sort=(R, "Priority Rank", "Ascending"))
    pages.append(p)

    p = Page("cost", "Cost and Running Impact")
    p.header()
    p.cards(["Equipment Cost", "IT Cost", "Service Agreement Cost", "Contingency", "Annual Running Cost",
             "Net New Running Cost Pending"])
    p.add("coband", "clusteredColumnChart", 20, 210, 610, 240, {"Category": [(R, "Cost Band")], "Y": [(M, "Request Count")]},
          title="Requests by cost band", sort=(R, "Cost Band", "Ascending"))
    p.add("coopex", "donutChart", 650, 210, 610, 240, {"Category": [(R, "Opex Type")], "Y": [(M, "Annual Running Cost")]},
          title="Annual running cost by type")
    p.add("corenew", "tableEx", 20, 465, 1240, 235,
          {"Values": [("Renewals", "Renewal ID"), ("Renewals", "Item"), ("Renewals", "Department"),
                      ("Renewals", "Annual Cost"), ("Renewals", "Renewal Due Date"), ("Renewals", "Renewal Status"),
                      ("Renewals", "Operating Budget Check")]},
          title="Renewals paid from operating budgets", sort=("Renewals", "Renewal Due Date", "Ascending"))
    pages.append(p)

    p = Page("procurement", "Procurement Pipeline")
    p.header()
    p.cards(["Funded Items In Procurement", "POs Issued", "Avg Funding To PO Days", "Avg PO To Delivery Days",
             "ETA At Risk", "Invoices Past 25 Days"])
    p.add("prstage", "clusteredColumnChart", 20, 210, 610, 240,
          {"Category": [("Procurement", "Procurement Stage")], "Y": [(M, "Funded Items In Procurement")]},
          title="Funded items by procurement stage", sort=("Procurement", "Procurement Stage", "Ascending"))
    p.add("prpo", "lineChart", 650, 210, 610, 240,
          {"Category": [("Date", "Month Year")], "Y": [(M, "PO Value By PO Date")]},
          title="PO value by month issued", sort=("Date", "Month Year", "Ascending"))
    p.add("prtable", "tableEx", 20, 465, 1240, 235,
          {"Values": [("Procurement", "Request ID"), ("Procurement", "PO Number"), ("Procurement", "PO Date"),
                      ("Procurement", "Lead Time Days"), ("Procurement", "ETA Current"), ("Procurement", "ETA Slipped"),
                      ("Procurement", "3-Way Match"), ("Procurement", "Procurement Stage")]},
          title="Open procurement items", sort=("Procurement", "ETA Current", "Ascending"))
    pages.append(p)

    p = Page("savings", "Value and Savings")
    p.header()
    p.cards(["Net Savings", "Savings %", "Urgent Requests Funded", "Past Seasons Still Waiting", "Extra Funding Won"])
    p.add("savparts", "clusteredColumnChart", 20, 210, 610, 240,
          {"Category": [("Seasons", "Season")],
           "Y": [(M, "Negotiated Discounts"), (M, "Trade-in Credits"), (M, "Bundling Discounts")]},
          title="Where the savings came from")
    p.add("savsrc", "clusteredBarChart", 650, 210, 610, 240,
          {"Category": [("Procurement", "Funding Source")], "Y": [(M, "Net Savings")]},
          title="Net savings by funding source", sort=(M, "Net Savings", "Descending"))
    p.add("savtable", "tableEx", 20, 465, 1240, 235,
          {"Values": [("Seasons", "Season"), (M, "Amount Funded"), (M, "Funded Prior Season"), (M, "Extra Funding Won"),
                      (M, "Baseline On POs"), (M, "Net Savings"), (M, "Savings %")]},
          title="Season over season")
    pages.append(p)

    p = Page("workload", "Team Workload and Season Plan")
    p.header(slicers=(("Seasons", "Season"),))
    p.cards(["Effort Hours", "Capacity Hours", "Utilization %", "Plan % Complete", "Late Milestones"])
    p.add("wkcoord", "clusteredBarChart", 20, 210, 610, 240,
          {"Category": [("People", "Person")], "Y": [(M, "Effort Hours Total"), (M, "Capacity Hours")]},
          title="Coordinator effort hours vs capacity", sort=(M, "Effort Hours", "Descending"))
    p.add("wkutil", "tableEx", 650, 210, 610, 240,
          {"Values": [("People", "Person"), (M, "Request Count"), (M, "Effort Hours Total"), (M, "Utilization %")]},
          title="Coordinator utilization", sort=(M, "Utilization %", "Descending"))
    p.add("wkplan", "tableEx", 20, 465, 1240, 235,
          {"Values": [("Milestones", "Task ID"), ("Milestones", "Phase"), ("Milestones", "Task"),
                      ("Milestones", "Owner Role"), ("Milestones", "Finish Date"),
                      ("Milestones", "Forecast Finish Date"), ("Milestones", "% Complete")]},
          title="Season plan", sort=("Milestones", "Finish Date", "Ascending"))
    pages.append(p)

    p = Page("whatif", "Budget What-If")
    p.header(slicers=(("Seasons", "Season"), ("BudgetEnvelope", "Budget Envelope")))
    p.cards(["Budget Envelope Value", "Ranked Requests", "Requests That Fit", "Requests That Drop Out",
             "Ask That Fits", "Ask That Drops Out"])
    p.add("wiline", "lineChart", 20, 210, 610, 490,
          {"Category": [(R, "Priority Rank")], "Y": [(M, "Cumulative Ask By Rank"), (M, "Budget Envelope Value")]},
          title="Cumulative ask by priority rank vs budget", sort=(R, "Priority Rank", "Ascending"))
    p.add("witable", "tableEx", 650, 210, 610, 490,
          {"Values": [(R, "Priority Rank"), (R, "Request ID"), (R, "Title"), (M, "Total Ask"),
                      (M, "Cumulative Ask By Rank"), (M, "Fits Budget")]},
          title="Which ranked requests fit", sort=(R, "Priority Rank", "Ascending"))
    pages.append(p)

    p = Page("detail", "Request Detail")
    p.add("dthdr", "card", 20, 10, 1240, 75, {"Values": [(M, "Report Subtitle")]}, title="Request Detail",
          objects={"categoryLabels": [{"properties": {"show": lit("false")}}],
                   "labels": [{"properties": {"fontSize": lit("14D")}}]})
    p.add("dtinfo", "tableEx", 20, 95, 1240, 120,
          {"Values": [(R, "Request ID"), (R, "Title"), ("Sites", "Site Name"), (R, "Department"), (R, "Need Type"),
                      (R, "Category"), (R, "Status"), (R, "Vetting %"), (R, "Total Cost"), (R, "Funding Status")]},
          title="Request")
    p.add("dtappr", "tableEx", 20, 230, 610, 470,
          {"Values": [("Approvals", "Team"), ("Approvals", "Response"), ("Approvals", "Requested Date"),
                      ("Approvals", "Response Date"), ("Approvals", "Turnaround Business Days"),
                      ("Approvals", "Within Target")]}, title="Support team sign-offs")
    p.add("dthist", "tableEx", 650, 230, 610, 470,
          {"Values": [("StageHistory", "Step"), ("StageHistory", "From Status"), ("StageHistory", "To Status"),
                      ("StageHistory", "Changed At"), ("StageHistory", "Changed By Type"),
                      ("StageHistory", "Days In From Status")]},
          title="Stage history", sort=("StageHistory", "Step", "Ascending"))
    pages.append(p)

    p = Page("sitetip", "Site Tooltip")
    p.add("ttc0", "card", 10, 10, 300, 70, {"Values": [(M, "Request Count")]})
    p.add("ttc1", "card", 10, 90, 300, 70, {"Values": [(M, "Total Ask")]})
    p.add("ttc2", "card", 10, 170, 300, 70, {"Values": [(M, "Overdue Requests")]})
    p.add("ttbar", "clusteredBarChart", 320, 10, 300, 230, {"Category": [(R, "Stage")], "Y": [(M, "Request Count")]},
          title="By stage")
    pages.append(p)
    return pages


THEME = {
    "name": "Riverstone",
    "dataColors": ["#2F6FDE", "#2E9E6A", "#E8A33D", "#7B61C9", "#D64550", "#1FA3B5", "#8A94A6", "#F07F4F",
                   "#4C9BE8", "#6DBF8B"],
    "foreground": "#1F2A44",
    "foregroundNeutralSecondary": "#5B6578",
    "background": "#FFFFFF",
    "backgroundLight": "#F4F6FA",
    "tableAccent": "#2F6FDE",
    "good": "#2E9E6A",
    "neutral": "#E8A33D",
    "bad": "#D64550",
    "maximum": "#2F6FDE",
    "center": "#A9C4F2",
    "minimum": "#EEF3FC",
    "textClasses": {
        "callout": {"fontSize": 26, "fontFace": "Segoe UI Semibold", "color": "#1F2A44"},
        "title": {"fontSize": 12, "fontFace": "Segoe UI Semibold", "color": "#1F2A44"},
        "header": {"fontSize": 11, "fontFace": "Segoe UI Semibold", "color": "#1F2A44"},
        "label": {"fontSize": 10, "fontFace": "Segoe UI", "color": "#5B6578"}
    },
    "visualStyles": {
        "*": {"*": {
            "border": [{"show": True, "color": {"solid": {"color": "#E3E7EF"}}, "radius": 10}],
            "background": [{"show": True, "color": {"solid": {"color": "#FFFFFF"}}, "transparency": 0}],
            "dropShadow": [{"show": False}],
            "padding": [{"top": 10, "bottom": 10, "left": 12, "right": 12}]
        }},
        "page": {"*": {
            "background": [{"color": {"solid": {"color": "#F4F6FA"}}, "transparency": 0}],
            "outspace": [{"color": {"solid": {"color": "#F4F6FA"}}, "transparency": 0}]
        }}
    }
}


def build_report(pages):
    d = os.path.join(RP, "definition")
    wjson(os.path.join(RP, "definition.pbir"),
          {"version": "4.0", "datasetReference": {"byPath": {"path": f"../{NAME}.SemanticModel"}}})
    ver = {"visual": "1.8.0", "report": "2.0.0", "page": "1.3.0"}
    wjson(os.path.join(d, "report.json"), {
        "$schema": f"{SCHEMA}/report/3.0.0/schema.json",
        "themeCollection": {
            "baseTheme": {"name": "CY24SU10", "reportVersionAtImport": ver, "type": "SharedResources"},
            "customTheme": {"name": "Riverstone.json", "reportVersionAtImport": ver, "type": "RegisteredResources"}},
        "resourcePackages": [
            {"name": "SharedResources", "type": "SharedResources",
             "items": [{"name": "CY24SU10", "path": "BaseThemes/CY24SU10.json", "type": "BaseTheme"}]},
            {"name": "RegisteredResources", "type": "RegisteredResources",
             "items": [{"name": "Riverstone.json", "path": "Riverstone.json", "type": "CustomTheme"}]}],
        "settings": {"useStylableVisualContainerHeader": True, "defaultDrillFilterOtherVisuals": True,
                     "allowChangeFilterTypes": True, "useEnhancedTooltips": True,
                     "useDefaultAggregateDisplayName": True}})
    wjson(os.path.join(d, "version.json"), {"$schema": f"{SCHEMA}/versionMetadata/1.0.0/schema.json",
                                             "version": "2.0.0"})
    wjson(os.path.join(d, "pages", "pages.json"), {"$schema": f"{SCHEMA}/pagesMetadata/1.0.0/schema.json",
                                                    "pageOrder": [p.name for p in pages],
                                                    "activePageName": pages[0].name})
    for p in pages:
        p.write()
    res = os.path.join(RP, "StaticResources")
    base_theme = os.path.join(ROOT, "generator", "assets", "CY24SU10.json")
    os.makedirs(os.path.join(res, "SharedResources", "BaseThemes"), exist_ok=True)
    shutil.copy(base_theme, os.path.join(res, "SharedResources", "BaseThemes", "CY24SU10.json"))
    wjson(os.path.join(res, "RegisteredResources", "Riverstone.json"), THEME)


# ================================================================ checks
def validate(pages):
    import re
    cols = {}
    for table, src, _ in TABLES:
        cols[table] = {friendly(c) for c in headers(src)} | {c[0] for c in CALC_COLS.get(table, [])}
    cols["Date"] = {c[0] for c in DATE_COLS_DEF}
    cols["Seasons"] = {c[0] for c in SEASON_COLS_DEF}
    cols["BudgetEnvelope"] = {"Budget Envelope"}
    measures = {m[1] for m in MEASURES}
    problems = []
    allcols = set().union(*cols.values())
    for m in measures:
        if m in allcols or m in cols:
            problems.append(f"measure name clashes with a column or table: {m}")
    if len(measures) != len(MEASURES):
        problems.append("duplicate measure names")
    texts = [m[2] for m in MEASURES] + [c[1] for v in CALC_COLS.values() for c in v]
    for t in texts:
        for tbl, col in re.findall(r"'?([A-Za-z_]+)'?\[([^\]]+)\]", t):
            if tbl not in cols or col not in cols[tbl]:
                problems.append(f"unknown column {tbl}[{col}]")
        for ref in re.findall(r"(?<![A-Za-z_'\]])\[([^\]]+)\]", t):
            if ref not in measures and not any(ref in c for c in cols.values()):
                problems.append(f"unknown measure [{ref}]")
    for ft, fc, tt, tc, _ in RELS:
        for t, c in ((ft, fc), (tt, tc)):
            if c not in cols.get(t, set()):
                problems.append(f"relationship column missing {t}[{c}]")
    for p in pages:
        for v in p.visuals:
            for role in v["visual"]["query"]["queryState"].values():
                for pr in role["projections"]:
                    f = pr["field"]
                    k = "Measure" if "Measure" in f else "Column"
                    e, prop = f[k]["Expression"]["SourceRef"]["Entity"], f[k]["Property"]
                    if k == "Measure" and prop not in measures:
                        problems.append(f"{p.name}/{v['name']}: unknown measure {prop}")
                    if k == "Column" and prop not in cols.get(e, set()):
                        problems.append(f"{p.name}/{v['name']}: unknown column {e}[{prop}]")
    for (t, c), sb in SORT_BY.items():
        if sb not in cols[t]:
            problems.append(f"sort column missing {t}[{sb}]")
    if problems:
        raise SystemExit("Checks failed:\n  " + "\n  ".join(sorted(set(problems))))
    print("Checks passed: every column, measure, relationship and visual field resolves.")


def main():
    for d in (SM, RP):
        if os.path.isdir(d):
            shutil.rmtree(d)
    wjson(os.path.join(OUT, f"{NAME}.pbip"), {"version": "1.0", "artifacts": [{"report": {"path": f"{NAME}.Report"}}],
                                               "settings": {"enableAutoRecovery": True}})
    build_model()
    pages = build_pages()
    validate(pages)
    build_report(pages)
    write(os.path.join(OUT, ".gitignore"), "**/.pbi/localSettings.json\n**/.pbi/cache.abf\n")
    print(f"PBIP written: {len(TABLES) + 4} tables, {len(MEASURES)} measures, {len(RELS)} relationships, "
          f"{len(pages)} pages, {sum(len(p.visuals) for p in pages)} visuals.")


if __name__ == "__main__":
    main()
