import os, sys, json
sys.path.insert(0, os.path.dirname(__file__))
from model_defs import *
OUT, EXPECTED = sys.argv[1], sys.argv[2]
LP = "\\\\?\\"
exp = json.load(open(EXPECTED))

def write(path, txt):
    path = LP + os.path.abspath(path)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    open(path, "w", encoding="utf-8", newline="\n").write(txt)

def fmt(v):
    if isinstance(v, float) and abs(v) < 1.5: return f"{v:.2%}"
    if isinstance(v, float): return f"{v:,.2f}"
    return f"{v:,}" if isinstance(v, int) else str(v)

L = []
A = L.append
A("# IT Operations Command Center — Technical Documentation\n")
A("Power BI Project (`ITOC_Command_Center.pbip`) built from three Excel workbooks. This document covers the ETL, the semantic model, every DAX measure, security, refresh, performance, and testing.\n")
A("## Contents\n1. Solution overview\n2. Source data and data-quality findings\n3. Power Query (ETL)\n4. Data model\n5. DAX measures\n6. Calculation group and field parameters\n7. Report pages\n8. Row-level security\n9. Incremental refresh\n10. Performance optimisation\n11. Testing and validation\n12. Assumptions and open items\n13. Deployment steps\n")

A("## 1. Solution overview\n")
A("| Layer | Contents |\n|---|---|")
A(f"| Power Query | {len(PARAMETERS)} parameters, {len(FUNCTIONS)} reusable functions, {len(RAW_SHEETS)} raw sheet queries, {len(STAGING)} staging queries (not loaded) |")
A(f"| Semantic model | {len(TABLES)+4} tables (9 facts, 9 dimensions, 2 data-quality tables, security table, measure table, calculation group, 2 field parameters), {len(RELATIONSHIPS)} relationships |")
A(f"| DAX | {len(MEASURES)} measures in 11 display folders, {len(CALC_ITEMS)} calculation items |")
A("| Report | 4 main pages + 2 drill-through pages, 2 bookmarks, page navigation buttons |")
A(f"| Security | {len(ROLES)} roles (2 dynamic, 2 static test roles, 1 full access) |\n")

A("## 2. Source data and data-quality findings\n")
A("| Workbook | Sheets | Rows |\n|---|---|---|")
A("| ITOC_01_Operational_Data | Incidents, IncidentHistory, SLATransactions, ChangeRequests, ServiceRequests | 100,000 / 250,000 / 150,000 / 20,000 / 40,000 |")
A("| ITOC_02_Reference_Data | Clients, Employees, Teams, Services, Priorities, SLAContracts, BusinessCalendar, CostCentres | 12 / 2,000 / 40 / 150 / 4 / 60 / 1,461 / 50 |")
A("| ITOC_03_Historical_Operations | BacklogSnapshots, WorkforceAllocation | 87,600 / 48,000 |\n")
A("Profiling findings and how each one is handled (the same checks run on every refresh in the `DataQualityChecks` table):\n")
A("| Table | Issue | Rows affected | Treatment |\n|---|---|---|---|")
dq = [("SLATransactions", "Duplicate IncidentID + SLAType", exp["DQ: SLA duplicates"], "Keep latest StartDateTime"),
      ("SLATransactions", "ClientID disagrees with parent incident", exp["DQ: SLA client mismatch"], "Use incident ClientID (system of record)"),
      ("SLAContracts", "Duplicate Client + SLAType + Priority", exp["DQ: contract duplicates"], "Keep highest ContractID"),
      ("WorkforceAllocation", "'MonthStart' not on the 1st (drifts by 30 days)", exp["DQ: workforce non-month-start"], "Round to nearest month start → 24 clean months"),
      ("Incidents", "Missing AssignmentGroupID", exp["DQ: missing AssignmentGroupID"], "Map to UNASSIGNED team member"),
      ("Incidents", "Missing AssignedToEmployeeID", exp["DQ: missing AssignedTo"], "Map to UNASSIGNED employee member"),
      ("Incidents", "ResolvedDateTime after the data as-of date (15 Nov 2026)", exp["DQ: resolved after as-of"], "Flag `DQ_ResolvedAfterAsOf`"),
      ("ServiceRequests", "Missing CompletedDateTime", exp["DQ: SR missing completed"], "Treated as not completed"),
      ("BacklogSnapshots", "Opening + Opened − Resolved ≠ Closing", exp["Backlog balance mismatches"], "Closing balance used as reported; flag `DQ_BalanceMismatch`")]
for r in dq: A(f"| {r[0]} | {r[1]} | {r[2]:,} | {r[3]} |")
A("\nAll text columns are trimmed, cleaned of control characters, and null tokens (`''`, `NULL`, `N/A`, `NA`, `-`, `NONE`) become real nulls. Key columns are upper-cased. No orphan client/service/team keys were found.\n")

A("## 3. Power Query (ETL)\n")
A("### 3.1 Query layers\n")
A("```\nParameters ─┐\nFunctions ──┼─> Raw_<Sheet> (fnLoadSheet) ─> stg_<Entity> (clean, type, dedupe) ─> Fact*/Dim* (business logic, merges, appends) ─> model\n            └─> DataQualityChecks / DataQualityProfile\n```\n")
A("Raw and staging queries are not loaded (they live as shared expressions), so only modelled tables reach VertiPaq.\n")
A("### 3.2 Parameters\n\n| Parameter | Purpose |\n|---|---|")
for n_, e, t, d in PARAMETERS: A(f"| `{n_}` ({t}) | {d} |")
A("\n### 3.3 Reusable functions\n")
fdesc = {"fnLoadSheet": "Opens a workbook from `DataFolder` and returns a sheet with promoted headers (delayed typing for speed).",
         "fnCleanText": "Trims, cleans and null-standardises a list of text columns.",
         "fnStandardiseKey": "Upper-cases and trims key columns so joins are case-insensitive.",
         "fnRemoveDuplicateKeys": "Removes duplicates on a key; optionally keeps the latest row by a sort column.",
         "fnHoursBetween": "Hours between two datetimes; blank if either is missing or end < start.",
         "fnNearestMonthStart": "Standardises drifting period dates to the nearest month start.",
         "fnAgeBucket": "Backlog ageing bucket label.", "fnAgeBucketSort": "Sort key for the ageing bucket.",
         "fnDQProfile": "Returns row count, duplicate keys, null keys and null cells for any table (used Raw vs Clean)."}
for k, v in FUNCTIONS.items():
    A(f"**`{k}`** — {fdesc[k]}\n```m\n{v.strip()}\n```\n")
A("### 3.4 Merges and appends\n")
A("- **Merge** `FactSLA` ← `stg_Incidents` (client, priority, team, engineer, service) and ← `stg_SLAContracts` (contract target on client + SLA type + priority, checked against effective dates).")
A("- **Merge** `FactWorkforce` ← `stg_Employees` (role) ← `RateCard` (hourly rate) for labour cost.")
A("- **Merge** `stg_CostCentres` ← `FXRates` for USD budgets; `DimEmployee` ← `stg_Teams` for current team name; `DimDate` ← `BusinessCalendar`.")
A("- **Append** `FactWorkItem` = Incidents + Service Requests + Changes in one conformed shape.")
A("- **Cross join** `FactBudget` = cost centres × months (Jan 2024 – Dec 2026).\n")
A("### 3.5 Query performance choices\n")
A("- `Excel.Workbook(..., true, true)` delays type detection; types are set once, explicitly.")
A("- Raw datetime columns (≈97k distinct values) are dropped after deriving date + hour, shrinking the model.")
A("- `Table.Buffer` only where order matters (dedupe-keep-latest, SCD grouping) or a table is scanned repeatedly (DQ checks).")
A("- Auto date/time is disabled; one shared `DimDate` serves every date.")
A("- Recommended next step for production: land the workbooks as CSV/Parquet in SharePoint or a Fabric lakehouse so incremental refresh can fold.\n")
A("### 3.6 Full M code of every loaded table\n")
for t, d in TABLES.items():
    A(f"<details><summary><b>{t}</b></summary>\n\n```m\n{d['m'].strip()}\n```\n</details>\n")
A("<details><summary><b>Staging queries</b></summary>\n")
for k, v in STAGING.items(): A(f"**{k}**\n```m\n{v.strip()}\n```\n")
A("</details>\n")

A("## 4. Data model\n")
A("Star schema with conformed dimensions. All relationships are single-direction, many-to-one; no bidirectional filters.\n")
A("### 4.1 Tables, grain and keys\n\n| Table | Type | Grain / primary key | Rows (approx.) |\n|---|---|---|---|")
rows = {"FactIncident": "100,000", "FactSLA": "105,413", "FactIncidentEvent": "250,000", "FactChange": "20,000", "FactServiceRequest": "40,000",
        "FactWorkItem": "160,000", "FactBacklog": "87,600", "FactWorkforce": "48,000", "FactBudget": "1,800", "DimDate": "1,461",
        "DimClient": "12", "DimEmployee": "2,001", "DimEmployeeTeamHistory": f"{exp['Team assignment stints']:,}", "DimTeam": "41",
        "DimRegion": "5", "DimService": "150", "DimPriority": "4", "DimCostCentre": "50", "SecurityUserRegion": "4",
        "DataQualityChecks": "16", "DataQualityProfile": "9"}
for t, d in TABLES.items():
    kind = "Fact" if t.startswith("Fact") else "Dimension" if t.startswith("Dim") else "Utility"
    A(f"| `{t}` | {kind} | {d['description']} | {rows.get(t, '')} |")
A("\n### 4.2 Relationships\n\n| From (many) | To (one) | Active |\n|---|---|---|")
for ft, fc, tt, tc, a in RELATIONSHIPS: A(f"| {ft}[{fc}] | {tt}[{tc}] | {'Yes' if a else '**No** (USERELATIONSHIP)'} |")
A("\n### 4.3 Design decisions\n")
A("- **Multiple dates (role-playing):** one active relationship per fact (opened / start / created / snapshot / month); resolved, planned and completed dates are inactive and switched on with `USERELATIONSHIP` (e.g. `[Resolved Incidents]`).")
A("- **Historical team and employee assignments:** facts carry the team *at the time of the event* (`AssignmentGroupID` on incidents, `TeamID` on workforce months). `DimEmployee[CurrentTeam*]` is a descriptive attribute only and is **not** related to `DimTeam`. That would create two paths from DimTeam to FactIncident (ambiguous). Stint history is in `DimEmployeeTeamHistory` (SCD Type 2: ValidFrom/ValidTo/IsCurrent), built with `Table.Group(..., GroupKind.Local)`.")
A("- **Avoiding ambiguity:** `DimRegion` filters only `DimTeam` and `DimCostCentre` (operations region). Client region is an attribute on `DimClient`, so there is exactly one path from any dimension to any fact.")
A("- **Unknown members:** `UNASSIGNED` rows in DimTeam/DimEmployee keep referential integrity (no blank rows in visuals).")
A("- **Semi-additive snapshots:** backlog balances use the last snapshot date in context, not SUM over time.")
A("- **Date table:** contiguous 2024–2027, marked as date table, with business-day/holiday flags from BusinessCalendar and a `MonthOffset` column for relative filters.\n")

A("## 5. DAX measures\n")
A(f"{len(MEASURES)} measures, all in the `_Measures` table and grouped by display folder.\n")
cur = None
for folder, name, dax, f in MEASURES:
    if folder != cur:
        A(f"\n### {folder}\n\n| Measure | Format | DAX |\n|---|---|---|")
        cur = folder
    ff = "dynamic" if f and f.startswith("FSD:") else (f or "text")
    A(f"| **{name}** | `{ff}` | <code>{dax.replace('|', '&#124;').replace(chr(10), '<br>')}</code> |")
A("\n### Key definitions\n")
A("- **Backlog (current):** incidents with Status in New, In Progress, On Hold, Reopened. **Backlog As Of Date** is the point-in-time version: opened on/before the date and not resolved by it.")
A("- **SLA compliance:** share of SLA records (one per incident and SLA type, after de-duplication) with `BreachFlag = No`. Breach is consistent with `Elapsed − Paused > Target` on 100% of rows.")
A("- **Contract SLA compliance:** effective elapsed hours vs the client's contracted target for that SLA type and priority. Only rows with a matching contract count.")
A("- **Reopen rate:** reopened incidents ÷ incidents with a resolution timestamp (opened in the period).")
A("- **Ageing:** days from opened date to the data as-of date (15 Nov 2026).\n")

A("## 6. Calculation group and field parameters\n")
A("**Calculation group `Time Intelligence`** (precedence 1). It works with any measure:\n\n| Item | Logic |\n|---|---|")
for nm, dax, fsd in CALC_ITEMS: A(f"| {nm} | <code>{dax.replace(chr(10), '<br>')}</code>{' (format 0.0%)' if fsd else ''} |")
A("\n**Field parameter `KPI Selector`:** " + ", ".join(k for k, _ in KPI_PARAM) + ". It drives `[Selected KPI]`, which has a dynamic format string.")
A("\n**Field parameter `Dimension Selector`:** " + ", ".join(k for k, *_ in DIM_PARAM) + ". It swaps the axis of the workload chart.\n")

A("## 7. Report pages\n")
A("| Page | Purpose | Main visuals |\n|---|---|---|")
A("| Executive Command Center | Overall performance | 6 KPI cards, opened vs resolved trend, SLA gauge vs 95% target, priority mix, SLA by client, backlog snapshot trend, dynamic KPI chart (field parameter) |")
A("| Incident & SLA Intelligence | Breaches, trends, priorities, ageing | SLA cards, breaches vs compliance combo **or** service detail table (bookmarks), priority × SLA type matrix, ageing buckets, category mix, MoM/YoY matrix (calculation group) |")
A("| Workforce & Productivity | Engineers, teams, utilisation | Engineer leaderboard with ranks (drill-through), utilisation/overtime trend, workload by field parameter, team workload, team scorecard with historical headcount |")
A("| Client & Financial Performance | Clients, contracts, cost | Client scorecard (drill-through), labour cost vs budget, cost vs budget by region, contract SLA matrix, change outcomes |")
A("| Engineer Detail *(hidden, drill-through)* | One engineer | Cards, trend, SLA by priority |")
A("| Client Detail *(hidden, drill-through)* | One client | Cards, trend, SLA by service category |\n")
A("Every page has date-range, ops-region, client and priority slicers, plus one page-specific slicer, and navigation buttons. Bookmarks `SLA - Trend view` and `SLA - Detail view` switch the top-left visual on page 2.\n")

A("## 8. Row-level security\n")
A("| Role | Rule |\n|---|---|")
for nm, d, perms in ROLES:
    rule = "<br>".join(f"`{t}`: <code>{e}</code>" for t, e in perms) or "No filter"
    A(f"| **{nm}** — {d} | {rule} |")
A("\n**Set-up after publishing:** replace the sample addresses in `SecurityUserRegion` (Power Query) with real UPNs, publish, then in the Service open *Semantic model → Security* and add users or groups to the roles. **Test in Desktop:** *Modeling → View as → Test - Europe Clients*. The client slicer should show only Enterprise Client 04, 05 and 06 (Europe), and totals should drop.\n")

A("## 9. Incremental refresh\n")
A("- `RangeStart` / `RangeEnd` (DateTime) parameters filter `FactIncident` on `OpenedDateTime`.")
A("- Policy defined in the model: keep **5 years**, refresh the last **3 months** incrementally.")
A("- It takes effect only after publishing to the Power BI Service (Pro, PPU or Premium/Fabric). In Desktop the parameters load 2024-01-01 → 2027-01-01, which is all data.")
A("- Excel sources do not fold, so the Service still reads the file once per partition. For real gains, move the source to a foldable store (SQL, lakehouse, Dataverse).\n")

A("## 10. Performance optimisation (DAX Studio)\n")
A("`Performance/DAXStudio_Benchmark.dax` holds the benchmark queries. Procedure:\n")
A("1. Open the report in Power BI Desktop, start DAX Studio and connect to the open PBIX model.")
A("2. Turn on **Server Timings** and **Query Plan**, clear the cache, and run each query. Record Total, FE and SE time and the SE query count.")
A("3. **Advanced → View Metrics** (VertiPaq Analyzer): check column sizes. Expected largest columns are IDs (`IncidentID`, `HistoryID`, `SLATransactionID`). Hide them, or remove them if not needed for drill-down.")
A("4. In Desktop, **Optimize → Performance Analyzer**: record each page and copy slow visual queries into DAX Studio.\n")
A("Optimisations already applied:\n")
A("- Boolean flag columns (`IsBacklog`, `IsBreached`, `IsResolved`, …) give cheap storage-engine filters instead of string tests in FILTER.")
A("- `Backlog As Of Date` filters a two-column `ALL()` table rather than the whole fact.")
A("- `DIVIDE` everywhere, variables to avoid repeated evaluation, and no bidirectional relationships.")
A("- High-cardinality datetime columns removed; auto date/time off; implicit measures discouraged.")
A("- Ranking measures are guarded with `ISINSCOPE` so they don't evaluate at total level.\n")

A("## 11. Testing and validation\n")
A("### 11.1 Expected values (computed independently in Python from the raw workbooks)\n")
A("Check these in Desktop with no slicers applied. A table visual or DAX Studio `EVALUATE ROW(...)` works.\n")
A("| Check | Expected |\n|---|---|")
for k, v in exp.items():
    if not k.startswith("DQ:"): A(f"| {k} | {fmt(v)} |")
A("\n### 11.2 Data-quality checks (table `DataQualityChecks`)\n\n| Rule | Expected failed rows |\n|---|---|")
for k, v in exp.items():
    if k.startswith("DQ:"): A(f"| {k[4:]} | {v:,} |")
A("\n### 11.3 Test checklist\n")
tests = [
 ("ETL", "Refresh completes without errors; `DataQualityProfile` shows Clean SLA duplicates = 0 and Workforce duplicates = 0."),
 ("ETL", "`DimDate` has 1,461 rows, contiguous dates, and is marked as the date table."),
 ("ETL", "`FactWorkforce[MonthStart]` has 24 distinct values, all on the 1st of a month."),
 ("Relationships", "Model view: no dashed active lines except the 3 intended inactive date relationships; no bidirectional arrows."),
 ("Relationships", "Table visual of DimTeam[TeamName] + [Total Incidents]: totals = 100,000 with an 'Unassigned' row = 1,564."),
 ("DAX", "Every value in 11.1 matches (tolerance ±0.1% for averages)."),
 ("DAX", "`[Resolved Incidents]` by YearMonth differs from `[Incidents Resolved (Opened Cohort)]` (proves USERELATIONSHIP)."),
 ("DAX", "Calculation group 'PY' for Nov 2026 equals `[Incidents PY]` for Nov 2026."),
 ("SLA", "`[SLA Met] + [SLA Breaches] = [SLA Measured]` for every client; compliance by Response/Resolution matches 11.1."),
 ("SLA", "Pick one incident in FactSLA: EffectiveElapsedHours = Elapsed − Paused, and IsBreached matches Effective > Target."),
 ("Security", "View as 'Test - Europe Clients' → only Europe clients; 'Test - APAC Operations' → only APAC teams and cost centres."),
 ("Security", "View as 'Client Region Manager' with *Other user* = europe.manager@example.com → same as the Europe test role."),
 ("Report", "Drill-through from the engineer and client tables opens the detail page filtered to the selected row; Back works."),
 ("Report", "Bookmark buttons toggle the trend chart and detail table on page 2; KPI slicer changes the dynamic chart and its format."),
]
A("| # | Area | Test | Result |\n|---|---|---|---|")
for i, (a, t) in enumerate(tests, 1): A(f"| {i} | {a} | {t} | ☐ |")
A("\n## 12. Assumptions and open items\n")
A("- **Labour cost:** the data has no cost actuals. Cost = allocated hours × role rate + overtime × rate × 1.5. Rates (USD/h): " + ", ".join(f"{r} {v}" for r, v in [("L1", 28), ("L2", 38), ("L3", 52), ("Specialist", 65), ("Manager", 75)]) + ". Edit `RateCard`.")
A("- **FX:** budgets are converted to USD with planning rates (GBP 1.27, AED 0.2723, INR 0.0118). Edit `FXRates`.")
A("- **Client cost** is allocated by incident share (`[Client Allocated Cost (USD)]`), because workforce data has no client dimension.")
A("- **SLA hours** are taken as reported (`ElapsedHours − PausedHours`). Business-hours SLA clocks would need event timestamps that the source doesn't have.")
A("- **Data shape:** the source looks synthetic. Statuses are spread evenly, about 74% of SLAs breach, and the average backlog age is about 525 days. The numbers are correct for the data but would look extreme to a business audience.")
A("- **IncidentHistory** values are not consistent with ChangedField (for example, priority values appear in 'Assigned To' rows). Only event counts and reassignment flags are used.\n")
A("## 13. Deployment steps\n")
A("1. Copy the `ITOC_PowerBI` folder to a short path (for example `C:\\ITOC`). Windows path-length limits break deep paths.")
A("2. Open `ITOC_Command_Center.pbip` in Power BI Desktop. If asked, enable *File → Options → Preview features → Power BI Project (.pbip) save option* and *Store reports using enhanced metadata format (PBIR)*.")
A("3. *Transform data → Edit parameters*: set `DataFolder` to the folder that holds the three workbooks (with a trailing `\\`). Refresh.")
A("4. Run the checks in section 11. *File → Save as* `.pbix` if a single file is needed.")
A("5. Publish, set the data source credentials or gateway, configure RLS membership, and let the first refresh create the incremental partitions.\n")
write(os.path.join(OUT, "Documentation", "ITOC_Technical_Documentation.md"), "\n".join(L))

# DAX Studio benchmark script
dax = """// ITOC - DAX Studio benchmark queries. Enable Server Timings, clear cache, then run each query (select + F5).

// Q1 Executive cards
EVALUATE
ROW (
    "Total Incidents", [Total Incidents],
    "Open Incidents", [Open Incidents],
    "SLA Compliance %", [SLA Compliance %],
    "Avg Resolution Hours", [Avg Resolution Hours],
    "Reopen Rate %", [Reopen Rate %],
    "Labour Cost (USD)", [Labour Cost (USD)]
)

// Q2 Monthly trend with point-in-time backlog (heaviest measure)
EVALUATE
SUMMARIZECOLUMNS (
    DimDate[YearMonthSort], DimDate[YearMonth],
    "Incidents", [Total Incidents],
    "Resolved", [Resolved Incidents],
    "Backlog As Of", [Backlog As Of Date],
    "Rolling 30D", [Rolling 30D Incidents]
)
ORDER BY DimDate[YearMonthSort]

// Q3 Engineer leaderboard with ranking
EVALUATE
TOPN (
    50,
    SUMMARIZECOLUMNS (
        DimEmployee[EmployeeName],
        "Resolved", [Incidents Resolved (Opened Cohort)],
        "SLA", [SLA Compliance %],
        "Score", [Engineer Productivity Score],
        "Rank", [Engineer Rank (Resolved)]
    ),
    [Resolved], DESC
)

// Q4 Calculation group
EVALUATE
SUMMARIZECOLUMNS (
    DimPriority[Priority],
    'Time Intelligence'[Time Calculation],
    "Incidents", [Total Incidents]
)

// Q5 Validation - compare with section 11.1 of the documentation
EVALUATE
ROW (
    "Total Incidents", [Total Incidents],
    "Open Incidents", [Open Incidents],
    "Resolved Cohort", [Incidents Resolved (Opened Cohort)],
    "SLA Measured", [SLA Measured],
    "SLA Breaches", [SLA Breaches],
    "Contract SLA %", [Contract SLA Compliance %],
    "Utilisation %", [Utilisation %],
    "Labour Cost", [Labour Cost (USD)],
    "Backlog As Of", CALCULATE ( [Backlog As Of Date], DimDate[Date] = DATE ( 2026, 11, 15 ) )
)
"""
write(os.path.join(OUT, "Performance", "DAXStudio_Benchmark.dax"), dax)
write(os.path.join(OUT, "README.md"), """# ITOC Command Center - Power BI Project

- `ITOC_Command_Center.pbip`: open this in Power BI Desktop
- `ITOC_Command_Center.SemanticModel/`: model (TMDL: Power Query, relationships, measures, RLS, calculation group, incremental refresh)
- `ITOC_Command_Center.Report/`: report (PBIR: 4 pages + 2 drill-through pages, bookmarks)
- `Documentation/ITOC_Technical_Documentation.md`: ETL, model, measures, security, testing
- `Performance/DAXStudio_Benchmark.dax`: benchmark and validation queries

Quick start: copy this folder to a short path such as C:\\ITOC, open the .pbip, set the DataFolder parameter, then refresh.
""")
print("docs written")
