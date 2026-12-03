# IT Operations Command Center — Technical Documentation

Power BI Project (`ITOC_Command_Center.pbip`) built from three Excel workbooks. This document covers the ETL, the semantic model, every DAX measure, security, refresh, performance, and testing.

## Contents
1. Solution overview
2. Source data and data-quality findings
3. Power Query (ETL)
4. Data model
5. DAX measures
6. Calculation group and field parameters
7. Report pages
8. Row-level security
9. Incremental refresh
10. Performance optimisation
11. Testing and validation
12. Assumptions and open items
13. Deployment steps

## 1. Solution overview

| Layer | Contents |
|---|---|
| Power Query | 5 parameters, 9 reusable functions, 15 raw sheet queries, 13 staging queries (not loaded) |
| Semantic model | 25 tables (9 facts, 9 dimensions, 2 data-quality tables, security table, measure table, calculation group, 2 field parameters), 42 relationships |
| DAX | 107 measures in 11 display folders, 10 calculation items |
| Report | 4 main pages + 2 drill-through pages, 2 bookmarks, page navigation buttons |
| Security | 5 roles (2 dynamic, 2 static test roles, 1 full access) |

## 2. Source data and data-quality findings

| Workbook | Sheets | Rows |
|---|---|---|
| ITOC_01_Operational_Data | Incidents, IncidentHistory, SLATransactions, ChangeRequests, ServiceRequests | 100,000 / 250,000 / 150,000 / 20,000 / 40,000 |
| ITOC_02_Reference_Data | Clients, Employees, Teams, Services, Priorities, SLAContracts, BusinessCalendar, CostCentres | 12 / 2,000 / 40 / 150 / 4 / 60 / 1,461 / 50 |
| ITOC_03_Historical_Operations | BacklogSnapshots, WorkforceAllocation | 87,600 / 48,000 |

Profiling findings and how each one is handled (the same checks run on every refresh in the `DataQualityChecks` table):

| Table | Issue | Rows affected | Treatment |
|---|---|---|---|
| SLATransactions | Duplicate IncidentID + SLAType | 44,587 | Keep latest StartDateTime |
| SLATransactions | ClientID disagrees with parent incident | 137,660 | Use incident ClientID (system of record) |
| SLAContracts | Duplicate Client + SLAType + Priority | 13 | Keep highest ContractID |
| WorkforceAllocation | 'MonthStart' not on the 1st (drifts by 30 days) | 42,000 | Round to nearest month start → 24 clean months |
| Incidents | Missing AssignmentGroupID | 1,564 | Map to UNASSIGNED team member |
| Incidents | Missing AssignedToEmployeeID | 985 | Map to UNASSIGNED employee member |
| Incidents | ResolvedDateTime after the data as-of date (15 Nov 2026) | 454 | Flag `DQ_ResolvedAfterAsOf` |
| ServiceRequests | Missing CompletedDateTime | 4,731 | Treated as not completed |
| BacklogSnapshots | Opening + Opened − Resolved ≠ Closing | 2,563 | Closing balance used as reported; flag `DQ_BalanceMismatch` |

All text columns are trimmed, cleaned of control characters, and null tokens (`''`, `NULL`, `N/A`, `NA`, `-`, `NONE`) become real nulls. Key columns are upper-cased. No orphan client/service/team keys were found.

## 3. Power Query (ETL)

### 3.1 Query layers

```
Parameters ─┐
Functions ──┼─> Raw_<Sheet> (fnLoadSheet) ─> stg_<Entity> (clean, type, dedupe) ─> Fact*/Dim* (business logic, merges, appends) ─> model
            └─> DataQualityChecks / DataQualityProfile
```

Raw and staging queries are not loaded (they live as shared expressions), so only modelled tables reach VertiPaq.

### 3.2 Parameters

| Parameter | Purpose |
|---|---|
| `DataFolder` (Text) | Folder that holds the three ITOC workbooks (must end with a backslash). |
| `DataAsOfDate` (Date) | Extract date of the source data; used for ageing and data-quality checks. |
| `RangeStart` (DateTime) | Incremental refresh window start (managed by the Power BI Service after publish). |
| `RangeEnd` (DateTime) | Incremental refresh window end (managed by the Power BI Service after publish). |
| `OvertimeMultiplier` (Number) | Overtime pay multiplier applied to the hourly rate. |

### 3.3 Reusable functions

**`fnLoadSheet`** — Opens a workbook from `DataFolder` and returns a sheet with promoted headers (delayed typing for speed).
```m
(WorkbookFile as text, SheetName as text) as table =>
let
    // Excel.Workbook(file, useHeaders = true, delayTypes = true) - headers promoted, types applied later
    Source = Excel.Workbook(File.Contents(DataFolder & WorkbookFile), true, true),
    Sheet = Source{[Item = SheetName, Kind = "Sheet"]}[Data]
in
    Sheet
```

**`fnCleanText`** — Trims, cleans and null-standardises a list of text columns.
```m
(InputTable as table, Columns as list) as table =>
let
    NullTokens = {"", "NULL", "N/A", "NA", "-", "NONE", "UNKNOWN?"},
    CleanValue = (v as any) as nullable text =>
        let
            t = if v = null then null else Text.Clean(Text.Trim(Text.From(v)))
        in
            if t = null or List.Contains(NullTokens, Text.Upper(t)) then null else t,
    Cleaned = Table.TransformColumns(InputTable, List.Transform(Columns, (c) => {c, CleanValue, type nullable text}))
in
    Cleaned
```

**`fnStandardiseKey`** — Upper-cases and trims key columns so joins are case-insensitive.
```m
(InputTable as table, Columns as list) as table =>
let
    Upper = Table.TransformColumns(InputTable, List.Transform(Columns, (c) => {c, (v) => if v = null then null else Text.Upper(Text.Trim(Text.From(v))), type nullable text}))
in
    Upper
```

**`fnRemoveDuplicateKeys`** — Removes duplicates on a key; optionally keeps the latest row by a sort column.
```m
(InputTable as table, KeyColumns as list, optional KeepLatestBy as nullable text) as table =>
let
    // When KeepLatestBy is given, the row with the highest value of that column wins
    Sorted = if KeepLatestBy = null then InputTable else Table.Buffer(Table.Sort(InputTable, {{KeepLatestBy, Order.Descending}})),
    Deduped = Table.Distinct(Sorted, KeyColumns)
in
    Deduped
```

**`fnHoursBetween`** — Hours between two datetimes; blank if either is missing or end < start.
```m
(StartDT as nullable datetime, EndDT as nullable datetime) as nullable number =>
    if StartDT = null or EndDT = null or EndDT < StartDT then null
    else Number.Round(Duration.TotalHours(EndDT - StartDT), 2)
```

**`fnNearestMonthStart`** — Standardises drifting period dates to the nearest month start.
```m
(d as nullable date) as nullable date =>
    if d = null then null
    else if Date.Day(d) >= 15 then Date.StartOfMonth(Date.AddMonths(d, 1))
    else Date.StartOfMonth(d)
```

**`fnAgeBucket`** — Backlog ageing bucket label.
```m
(AgeDays as nullable number) as text =>
    if AgeDays = null then "Not in backlog"
    else if AgeDays <= 1 then "0-1 days"
    else if AgeDays <= 7 then "2-7 days"
    else if AgeDays <= 30 then "8-30 days"
    else if AgeDays <= 90 then "31-90 days"
    else if AgeDays <= 365 then "91-365 days"
    else "365+ days"
```

**`fnAgeBucketSort`** — Sort key for the ageing bucket.
```m
(AgeDays as nullable number) as number =>
    if AgeDays = null then 99
    else if AgeDays <= 1 then 1
    else if AgeDays <= 7 then 2
    else if AgeDays <= 30 then 3
    else if AgeDays <= 90 then 4
    else if AgeDays <= 365 then 5
    else 6
```

**`fnDQProfile`** — Returns row count, duplicate keys, null keys and null cells for any table (used Raw vs Clean).
```m
(InputTable as table, TableName as text, Stage as text, KeyColumns as list) as table =>
let
    Buffered = Table.Buffer(InputTable),
    RowCount = Table.RowCount(Buffered),
    DistinctKeys = Table.RowCount(Table.Distinct(Table.SelectColumns(Buffered, KeyColumns))),
    NullKeyRows = Table.RowCount(Table.SelectRows(Buffered, (r) => List.AnyTrue(List.Transform(KeyColumns, (k) => Record.Field(r, k) = null)))),
    NullCells = List.Sum(List.Transform(Table.ColumnNames(Buffered), (c) => List.Count(List.Select(Table.Column(Buffered, c), each _ = null)))),
    Result = #table(
        type table [TableName = text, Stage = text, RowCount = Int64.Type, DuplicateKeyRows = Int64.Type, NullKeyRows = Int64.Type, NullCells = Int64.Type, ColumnCount = Int64.Type],
        {{TableName, Stage, RowCount, RowCount - DistinctKeys, NullKeyRows, NullCells, Table.ColumnCount(Buffered)}})
in
    Result
```

### 3.4 Merges and appends

- **Merge** `FactSLA` ← `stg_Incidents` (client, priority, team, engineer, service) and ← `stg_SLAContracts` (contract target on client + SLA type + priority, checked against effective dates).
- **Merge** `FactWorkforce` ← `stg_Employees` (role) ← `RateCard` (hourly rate) for labour cost.
- **Merge** `stg_CostCentres` ← `FXRates` for USD budgets; `DimEmployee` ← `stg_Teams` for current team name; `DimDate` ← `BusinessCalendar`.
- **Append** `FactWorkItem` = Incidents + Service Requests + Changes in one conformed shape.
- **Cross join** `FactBudget` = cost centres × months (Jan 2024 – Dec 2026).

### 3.5 Query performance choices

- `Excel.Workbook(..., true, true)` delays type detection; types are set once, explicitly.
- Raw datetime columns (≈97k distinct values) are dropped after deriving date + hour, shrinking the model.
- `Table.Buffer` only where order matters (dedupe-keep-latest, SCD grouping) or a table is scanned repeatedly (DQ checks).
- Auto date/time is disabled; one shared `DimDate` serves every date.
- Recommended next step for production: land the workbooks as CSV/Parquet in SharePoint or a Fabric lakehouse so incremental refresh can fold.

### 3.6 Full M code of every loaded table

<details><summary><b>FactIncident</b></summary>

```m
let
    Source = stg_Incidents,
    // Incremental refresh filter (RangeStart / RangeEnd are managed by the Service)
    IncrementalWindow = Table.SelectRows(Source, each [OpenedDateTime] >= RangeStart and [OpenedDateTime] < RangeEnd),
    AsOfDT = DateTime.From(DataAsOfDate) + #duration(0, 23, 59, 59),
    FillUnassigned = Table.ReplaceValue(IncrementalWindow, null, "UNASSIGNED", Replacer.ReplaceValue, {"AssignmentGroupID", "AssignedToEmployeeID"}),
    AddOpened = Table.AddColumn(FillUnassigned, "OpenedDate", each Date.From([OpenedDateTime]), type date),
    AddHour = Table.AddColumn(AddOpened, "OpenedHour", each Time.Hour([OpenedDateTime]), Int64.Type),
    AddResolved = Table.AddColumn(AddHour, "ResolvedDate", each if [ResolvedDateTime] = null then null else Date.From([ResolvedDateTime]), type nullable date),
    AddResHours = Table.AddColumn(AddResolved, "ResolutionHours", each fnHoursBetween([OpenedDateTime], [ResolvedDateTime]), type nullable number),
    AddIsResolved = Table.AddColumn(AddResHours, "IsResolved", each [ResolvedDateTime] <> null, type logical),
    AddBacklog = Table.AddColumn(AddIsResolved, "IsBacklog", each List.Contains({"New", "In Progress", "On Hold", "Reopened"}, [Status]), type logical),
    AddReopened = Table.AddColumn(AddBacklog, "IsReopened", each [Status] = "Reopened", type logical),
    AddVIP = Table.AddColumn(AddReopened, "IsVIP", each [VIPFlag] = "Yes", type logical),
    AddAge = Table.AddColumn(AddVIP, "AgeDays", each if [IsBacklog] then Duration.Days(DataAsOfDate - [OpenedDate]) else null, Int64.Type),
    AddBucket = Table.AddColumn(AddAge, "AgeBucket", each fnAgeBucket([AgeDays]), type text),
    AddBucketSort = Table.AddColumn(AddBucket, "AgeBucketSort", each fnAgeBucketSort([AgeDays]), Int64.Type),
    AddDQ = Table.AddColumn(AddBucketSort, "DQ_ResolvedAfterAsOf", each [ResolvedDateTime] <> null and [ResolvedDateTime] > AsOfDT, type logical),
    // Drop raw datetime columns: high cardinality, not needed for analysis (date + hour kept)
    Final = Table.SelectColumns(AddDQ, {"IncidentID", "ClientID", "ServiceID", "Priority", "Status", "Category", "Channel", "AssignmentGroupID", "AssignedToEmployeeID", "OpenedDate", "OpenedHour", "ResolvedDate", "ResolutionHours", "ReassignmentCount", "IsResolved", "IsBacklog", "IsReopened", "IsVIP", "AgeDays", "AgeBucket", "AgeBucketSort", "DQ_ResolvedAfterAsOf"})
in
    Final
```
</details>

<details><summary><b>FactSLA</b></summary>

```m
let
    Source = stg_SLATransactions,
    Deduped = fnRemoveDuplicateKeys(Source, {"IncidentID", "SLAType"}, "StartDateTime"),
    IncAttr = Table.SelectColumns(stg_Incidents, {"IncidentID", "ClientID", "Priority", "AssignmentGroupID", "AssignedToEmployeeID", "ServiceID"}),
    RenamedInc = Table.RenameColumns(IncAttr, {{"ClientID", "IncClientID"}, {"AssignmentGroupID", "TeamID"}, {"AssignedToEmployeeID", "EmployeeID"}}),
    Merged = Table.NestedJoin(Deduped, {"IncidentID"}, RenamedInc, {"IncidentID"}, "Inc", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "Inc", {"IncClientID", "Priority", "TeamID", "EmployeeID", "ServiceID"}),
    // Incident is the system of record for client (SLA ClientID disagrees on ~92% of rows)
    ClientResolved = Table.AddColumn(Expanded, "ClientKey", each if [IncClientID] <> null then [IncClientID] else [ClientID], type text),
    Dropped = Table.RemoveColumns(ClientResolved, {"ClientID", "IncClientID"}),
    RenClient = Table.RenameColumns(Dropped, {{"ClientKey", "ClientID"}}),
    FillUnassigned = Table.ReplaceValue(RenClient, null, "UNASSIGNED", Replacer.ReplaceValue, {"TeamID", "EmployeeID"}),
    AddStartDate = Table.AddColumn(FillUnassigned, "StartDate", each Date.From([StartDateTime]), type date),
    ContractCols = Table.SelectColumns(stg_SLAContracts, {"ClientID", "SLAType", "Priority", "ContractID", "TargetHours", "CoverageWindow", "EffectiveStartDate", "EffectiveEndDate"}),
    ContractRen = Table.RenameColumns(ContractCols, {{"TargetHours", "ContractTargetHours"}}),
    MergedC = Table.NestedJoin(AddStartDate, {"ClientID", "SLAType", "Priority"}, ContractRen, {"ClientID", "SLAType", "Priority"}, "Con", JoinKind.LeftOuter),
    ExpandedC = Table.ExpandTableColumn(MergedC, "Con", {"ContractID", "ContractTargetHours", "CoverageWindow", "EffectiveStartDate", "EffectiveEndDate"}),
    AddEffective = Table.AddColumn(ExpandedC, "EffectiveElapsedHours", each List.Max({0, [ElapsedHours] - [PausedHours]}), type number),
    AddBreach = Table.AddColumn(AddEffective, "IsBreached", each [BreachFlag] = "Yes", type logical),
    AddContractOutcome = Table.AddColumn(AddBreach, "ContractOutcome", each
        if [ContractID] = null or [StartDate] < [EffectiveStartDate] or [StartDate] > [EffectiveEndDate] then "No Contract"
        else if [EffectiveElapsedHours] > [ContractTargetHours] then "Breached"
        else "Met", type text),
    AddAtRisk = Table.AddColumn(AddContractOutcome, "IsAtRisk", each [SLAStatus] <> "Completed" and not [IsBreached] and [EffectiveElapsedHours] >= 0.8 * [TargetHours], type logical),
    AddConsumption = Table.AddColumn(AddAtRisk, "SLAConsumptionPct", each if [TargetHours] = null or [TargetHours] = 0 then null else [EffectiveElapsedHours] / [TargetHours], type nullable number),
    FillCoverage = Table.ReplaceValue(AddConsumption, null, "No Contract", Replacer.ReplaceValue, {"CoverageWindow"}),
    Final = Table.SelectColumns(FillCoverage, {"SLATransactionID", "IncidentID", "SLAType", "SLAStatus", "ClientID", "Priority", "TeamID", "EmployeeID", "ServiceID", "StartDate", "TargetHours", "ElapsedHours", "PausedHours", "EffectiveElapsedHours", "IsBreached", "IsAtRisk", "SLAConsumptionPct", "ContractID", "ContractTargetHours", "CoverageWindow", "ContractOutcome"})
in
    Final
```
</details>

<details><summary><b>FactIncidentEvent</b></summary>

```m
let
    Source = Raw_IncidentHistory,
    Cleaned = fnCleanText(Source, {"HistoryID", "IncidentID", "ChangedField", "OldValue", "NewValue", "ChangedByEmployeeID", "Source"}),
    Keys = fnStandardiseKey(Cleaned, {"HistoryID", "IncidentID", "ChangedByEmployeeID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"EventDateTime", type datetime}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"HistoryID"}, null),
    Renamed = Table.RenameColumns(Deduped, {{"Source", "EventSource"}}),
    AddDate = Table.AddColumn(Renamed, "EventDate", each Date.From([EventDateTime]), type date),
    AddReassign = Table.AddColumn(AddDate, "IsReassignment", each List.Contains({"Assignment Group", "Assigned To"}, [ChangedField]), type logical),
    Final = Table.SelectColumns(AddReassign, {"HistoryID", "IncidentID", "EventDate", "ChangedField", "OldValue", "NewValue", "ChangedByEmployeeID", "EventSource", "IsReassignment"})
in
    Final
```
</details>

<details><summary><b>FactChange</b></summary>

```m
let
    Source = stg_ChangeRequests,
    AddCreated = Table.AddColumn(Source, "CreatedDate", each Date.From([CreatedDateTime]), type date),
    AddPlanned = Table.AddColumn(AddCreated, "PlannedDate", each if [PlannedDateTime] = null then null else Date.From([PlannedDateTime]), type nullable date),
    AddLead = Table.AddColumn(AddPlanned, "LeadTimeHours", each fnHoursBetween([CreatedDateTime], [PlannedDateTime]), type nullable number),
    AddSuccess = Table.AddColumn(AddLead, "IsSuccessful", each [Outcome] = "Successful", type logical),
    Final = Table.SelectColumns(AddSuccess, {"ChangeID", "ClientID", "ServiceID", "AssignmentGroupID", "ChangeStatus", "ChangeType", "Outcome", "CreatedDate", "PlannedDate", "LeadTimeHours", "IsSuccessful"})
in
    Final
```
</details>

<details><summary><b>FactServiceRequest</b></summary>

```m
let
    Source = stg_ServiceRequests,
    FillUnassigned = Table.ReplaceValue(Source, null, "UNASSIGNED", Replacer.ReplaceValue, {"AssignmentGroupID", "AssignedToEmployeeID"}),
    AddCreated = Table.AddColumn(FillUnassigned, "CreatedDate", each Date.From([CreatedDateTime]), type date),
    AddCompleted = Table.AddColumn(AddCreated, "CompletedDate", each if [CompletedDateTime] = null then null else Date.From([CompletedDateTime]), type nullable date),
    AddHours = Table.AddColumn(AddCompleted, "FulfilmentHours", each fnHoursBetween([CreatedDateTime], [CompletedDateTime]), type nullable number),
    AddDone = Table.AddColumn(AddHours, "IsCompleted", each [CompletedDateTime] <> null, type logical),
    Renamed = Table.RenameColumns(AddDone, {{"Priority", "RequestPriority"}}),
    Final = Table.SelectColumns(Renamed, {"RequestID", "ClientID", "ServiceID", "RequestType", "RequestPriority", "Status", "AssignmentGroupID", "AssignedToEmployeeID", "CreatedDate", "CompletedDate", "FulfilmentHours", "IsCompleted"})
in
    Final
```
</details>

<details><summary><b>FactWorkItem</b></summary>

```m
let
    Inc0 = Table.SelectColumns(stg_Incidents, {"IncidentID", "ClientID", "ServiceID", "AssignmentGroupID", "OpenedDateTime", "ResolvedDateTime", "Status"}),
    Inc1 = Table.RenameColumns(Inc0, {{"IncidentID", "WorkItemID"}, {"AssignmentGroupID", "TeamID"}, {"OpenedDateTime", "CreatedDateTime"}, {"ResolvedDateTime", "ClosedDateTime"}}),
    Inc2 = Table.AddColumn(Inc1, "WorkItemType", each "Incident", type text),
    Req0 = Table.SelectColumns(stg_ServiceRequests, {"RequestID", "ClientID", "ServiceID", "AssignmentGroupID", "CreatedDateTime", "CompletedDateTime", "Status"}),
    Req1 = Table.RenameColumns(Req0, {{"RequestID", "WorkItemID"}, {"AssignmentGroupID", "TeamID"}, {"CompletedDateTime", "ClosedDateTime"}}),
    Req2 = Table.AddColumn(Req1, "WorkItemType", each "Service Request", type text),
    Chg0 = Table.SelectColumns(stg_ChangeRequests, {"ChangeID", "ClientID", "ServiceID", "AssignmentGroupID", "CreatedDateTime", "ChangeStatus"}),
    Chg1 = Table.RenameColumns(Chg0, {{"ChangeID", "WorkItemID"}, {"AssignmentGroupID", "TeamID"}, {"ChangeStatus", "Status"}}),
    Chg2 = Table.AddColumn(Table.AddColumn(Chg1, "ClosedDateTime", each null, type nullable datetime), "WorkItemType", each "Change", type text),
    Appended = Table.Combine({Inc2, Req2, Chg2}),
    FillUnassigned = Table.ReplaceValue(Appended, null, "UNASSIGNED", Replacer.ReplaceValue, {"TeamID"}),
    AddCreated = Table.AddColumn(FillUnassigned, "CreatedDate", each Date.From([CreatedDateTime]), type date),
    AddClosed = Table.AddColumn(AddCreated, "ClosedDate", each if [ClosedDateTime] = null then null else Date.From([ClosedDateTime]), type nullable date),
    AddCycle = Table.AddColumn(AddClosed, "CycleTimeHours", each fnHoursBetween([CreatedDateTime], [ClosedDateTime]), type nullable number),
    Final = Table.TransformColumnTypes(Table.SelectColumns(AddCycle, {"WorkItemID", "WorkItemType", "ClientID", "ServiceID", "TeamID", "Status", "CreatedDate", "ClosedDate", "CycleTimeHours"}), {{"WorkItemID", type text}, {"ClientID", type text}, {"ServiceID", type text}, {"TeamID", type text}, {"Status", type text}})
in
    Final
```
</details>

<details><summary><b>FactBacklog</b></summary>

```m
let
    Source = Raw_BacklogSnapshots,
    Cleaned = fnCleanText(Source, {"ClientID", "AssignmentGroupID"}),
    Keys = fnStandardiseKey(Cleaned, {"ClientID", "AssignmentGroupID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"SnapshotDate", type date}, {"OpeningBacklog", Int64.Type}, {"OpenedIncidents", Int64.Type}, {"ResolvedIncidents", Int64.Type}, {"ClosingBacklog", Int64.Type}, {"P1P2Backlog", Int64.Type}, {"Over30Days", Int64.Type}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"SnapshotDate", "ClientID", "AssignmentGroupID"}, null),
    AddCheck = Table.AddColumn(Deduped, "DQ_BalanceMismatch", each [OpeningBacklog] + [OpenedIncidents] - [ResolvedIncidents] <> [ClosingBacklog], type logical)
in
    AddCheck
```
</details>

<details><summary><b>FactWorkforce</b></summary>

```m
let
    Source = stg_WorkforceAllocation,
    Emp = Table.SelectColumns(stg_Employees, {"EmployeeID", "Role"}),
    Merged = Table.NestedJoin(Source, {"EmployeeID"}, Emp, {"EmployeeID"}, "Emp", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "Emp", {"Role"}),
    MergedRate = Table.NestedJoin(Expanded, {"Role"}, RateCard, {"Role"}, "Rate", JoinKind.LeftOuter),
    ExpandedRate = Table.ExpandTableColumn(MergedRate, "Rate", {"HourlyRateUSD"}),
    AddOTCost = Table.AddColumn(ExpandedRate, "OvertimeCostUSD", each [OvertimeHours] * [HourlyRateUSD] * OvertimeMultiplier, type number),
    AddCost = Table.AddColumn(AddOTCost, "LabourCostUSD", each [AllocatedHours] * [HourlyRateUSD] + [OvertimeCostUSD], type number),
    Final = Table.SelectColumns(AddCost, {"MonthStart", "PeriodDateRaw", "EmployeeID", "TeamID", "CapacityStatus", "AvailableHours", "AllocatedHours", "OvertimeHours", "HourlyRateUSD", "LabourCostUSD", "OvertimeCostUSD"})
in
    Final
```
</details>

<details><summary><b>FactBudget</b></summary>

```m
let
    Months = List.Generate(() => #date(2024, 1, 1), each _ <= #date(2026, 12, 1), each Date.AddMonths(_, 1)),
    MonthTable = Table.TransformColumnTypes(Table.FromList(Months, Splitter.SplitByNothing(), {"MonthStart"}), {{"MonthStart", type date}}),
    CC = Table.SelectColumns(stg_CostCentres, {"CostCentreID", "MonthlyBudget", "Currency", "MonthlyBudgetUSD"}),
    Cross = Table.AddColumn(MonthTable, "CC", each CC),
    Expanded = Table.ExpandTableColumn(Cross, "CC", {"CostCentreID", "MonthlyBudget", "Currency", "MonthlyBudgetUSD"}, {"CostCentreID", "BudgetLocal", "Currency", "BudgetUSD"}),
    Typed = Table.TransformColumnTypes(Expanded, {{"CostCentreID", type text}, {"Currency", type text}, {"BudgetLocal", type number}, {"BudgetUSD", type number}})
in
    Typed
```
</details>

<details><summary><b>DimDate</b></summary>

```m
let
    StartDate = #date(2024, 1, 1),
    EndDate = #date(2027, 12, 31),
    Dates = List.Dates(StartDate, Duration.Days(EndDate - StartDate) + 1, #duration(1, 0, 0, 0)),
    DateTable = Table.TransformColumnTypes(Table.FromList(Dates, Splitter.SplitByNothing(), {"Date"}), {{"Date", type date}}),
    Cal0 = Table.TransformColumnTypes(Raw_BusinessCalendar, {{"CalendarDate", type date}}),
    Cal1 = fnCleanText(Cal0, {"PublicHolidayFlag"}),
    Cal2 = fnRemoveDuplicateKeys(Table.SelectColumns(Cal1, {"CalendarDate", "IsBusinessDay", "PublicHolidayFlag"}), {"CalendarDate"}, null),
    Merged = Table.NestedJoin(DateTable, {"Date"}, Cal2, {"CalendarDate"}, "Cal", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "Cal", {"IsBusinessDay", "PublicHolidayFlag"}, {"SrcBusinessDay", "SrcHoliday"}),
    AddYear = Table.AddColumn(Expanded, "Year", each Date.Year([Date]), Int64.Type),
    AddQNo = Table.AddColumn(AddYear, "QuarterNo", each Date.QuarterOfYear([Date]), Int64.Type),
    AddQ = Table.AddColumn(AddQNo, "Quarter", each "Q" & Text.From([QuarterNo]), type text),
    AddYQ = Table.AddColumn(AddQ, "YearQuarter", each Text.From([Year]) & " Q" & Text.From([QuarterNo]), type text),
    AddYQS = Table.AddColumn(AddYQ, "YearQuarterSort", each [Year] * 10 + [QuarterNo], Int64.Type),
    AddMNo = Table.AddColumn(AddYQS, "MonthNo", each Date.Month([Date]), Int64.Type),
    AddMName = Table.AddColumn(AddMNo, "MonthName", each Date.MonthName([Date], "en-US"), type text),
    AddMShort = Table.AddColumn(AddMName, "MonthShort", each Text.Start([MonthName], 3), type text),
    AddYM = Table.AddColumn(AddMShort, "YearMonth", each [MonthShort] & " " & Text.From([Year]), type text),
    AddYMS = Table.AddColumn(AddYM, "YearMonthSort", each [Year] * 100 + [MonthNo], Int64.Type),
    AddMStart = Table.AddColumn(AddYMS, "MonthStart", each Date.StartOfMonth([Date]), type date),
    AddWeek = Table.AddColumn(AddMStart, "WeekStart", each Date.StartOfWeek([Date], Day.Monday), type date),
    AddDow = Table.AddColumn(AddWeek, "DayOfWeekNo", each Date.DayOfWeek([Date], Day.Monday) + 1, Int64.Type),
    AddDName = Table.AddColumn(AddDow, "DayName", each Date.DayOfWeekName([Date], "en-US"), type text),
    AddWeekend = Table.AddColumn(AddDName, "IsWeekend", each [DayOfWeekNo] >= 6, type logical),
    AddBiz = Table.AddColumn(AddWeekend, "IsBusinessDay", each if [SrcBusinessDay] = null then not [IsWeekend] else [SrcBusinessDay] = true, type logical),
    AddHol = Table.AddColumn(AddBiz, "IsPublicHoliday", each [SrcHoliday] = "Yes", type logical),
    AddFuture = Table.AddColumn(AddHol, "IsAfterDataAsOf", each [Date] > DataAsOfDate, type logical),
    AddOffset = Table.AddColumn(AddFuture, "MonthOffset", each ([Year] - Date.Year(DataAsOfDate)) * 12 + [MonthNo] - Date.Month(DataAsOfDate), Int64.Type),
    Final = Table.RemoveColumns(AddOffset, {"SrcBusinessDay", "SrcHoliday"})
in
    Final
```
</details>

<details><summary><b>DimClient</b></summary>

```m
let
    Source = stg_Clients,
    AddTierSort = Table.AddColumn(Source, "TierSort", each if [ServiceTier] = "Platinum" then 1 else if [ServiceTier] = "Gold" then 2 else if [ServiceTier] = "Silver" then 3 else 9, Int64.Type)
in
    AddTierSort
```
</details>

<details><summary><b>DimEmployee</b></summary>

```m
let
    Source = stg_Employees,
    Teams = Table.SelectColumns(stg_Teams, {"TeamID", "TeamName"}),
    Merged = Table.NestedJoin(Source, {"CurrentTeamID"}, Teams, {"TeamID"}, "T", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "T", {"TeamName"}, {"CurrentTeamName"}),
    AddTenure = Table.AddColumn(Expanded, "TenureMonths", each if [HireDate] = null then null else (Date.Year(DataAsOfDate) - Date.Year([HireDate])) * 12 + Date.Month(DataAsOfDate) - Date.Month([HireDate]), Int64.Type),
    Unassigned = Table.FromRecords({[EmployeeID = "UNASSIGNED", EmployeeName = "Unassigned", CurrentTeamID = "UNASSIGNED", Role = "Unassigned", Location = "Unknown", HireDate = null, EmploymentStatus = "N/A", SkillLevel = null, CurrentTeamName = "Unassigned", TenureMonths = null]}),
    Combined = Table.Combine({AddTenure, Unassigned}),
    Final = Table.TransformColumnTypes(Table.SelectColumns(Combined, {"EmployeeID", "EmployeeName", "CurrentTeamID", "CurrentTeamName", "Role", "Location", "HireDate", "EmploymentStatus", "SkillLevel", "TenureMonths"}), {{"EmployeeID", type text}, {"EmployeeName", type text}, {"CurrentTeamID", type text}, {"CurrentTeamName", type text}, {"Role", type text}, {"Location", type text}, {"HireDate", type date}, {"EmploymentStatus", type text}, {"SkillLevel", Int64.Type}, {"TenureMonths", Int64.Type}})
in
    Final
```
</details>

<details><summary><b>DimEmployeeTeamHistory</b></summary>

```m
let
    Source = stg_WorkforceAllocation,
    Base = Table.Buffer(Table.Sort(Table.SelectColumns(Source, {"EmployeeID", "TeamID", "MonthStart"}), {{"EmployeeID", Order.Ascending}, {"MonthStart", Order.Ascending}})),
    // GroupKind.Local groups consecutive months in the same team = one assignment stint
    Grouped = Table.Group(Base, {"EmployeeID", "TeamID"}, {{"ValidFrom", each List.Min([MonthStart]), type date}, {"LastMonthStart", each List.Max([MonthStart]), type date}, {"MonthsInTeam", each Table.RowCount(_), Int64.Type}}, GroupKind.Local),
    MaxMonth = List.Max(Base[MonthStart]),
    AddValidTo = Table.AddColumn(Grouped, "ValidTo", each Date.EndOfMonth([LastMonthStart]), type date),
    AddCurrent = Table.AddColumn(AddValidTo, "IsCurrent", each [LastMonthStart] = MaxMonth, type logical),
    FirstFrom = Table.Group(AddCurrent, {"EmployeeID"}, {{"FirstValidFrom", each List.Min([ValidFrom]), type date}}),
    MergedF = Table.NestedJoin(AddCurrent, {"EmployeeID"}, FirstFrom, {"EmployeeID"}, "F", JoinKind.LeftOuter),
    ExpandedF = Table.ExpandTableColumn(MergedF, "F", {"FirstValidFrom"}),
    AddFirst = Table.AddColumn(ExpandedF, "IsFirstAssignment", each [ValidFrom] = [FirstValidFrom], type logical),
    Sorted = Table.Sort(AddFirst, {{"EmployeeID", Order.Ascending}, {"ValidFrom", Order.Ascending}}),
    Indexed = Table.AddIndexColumn(Sorted, "AssignmentKey", 1, 1, Int64.Type),
    Final = Table.SelectColumns(Indexed, {"AssignmentKey", "EmployeeID", "TeamID", "ValidFrom", "ValidTo", "MonthsInTeam", "IsCurrent", "IsFirstAssignment"})
in
    Final
```
</details>

<details><summary><b>DimTeam</b></summary>

```m
let
    Source = stg_Teams,
    Unassigned = Table.FromRecords({[TeamID = "UNASSIGNED", TeamName = "Unassigned", SupportTier = "N/A", Region = "Unassigned", ManagerID = null]}),
    Combined = Table.Combine({Source, Unassigned}),
    Final = Table.TransformColumnTypes(Combined, {{"TeamID", type text}, {"TeamName", type text}, {"SupportTier", type text}, {"Region", type text}, {"ManagerID", type text}})
in
    Final
```
</details>

<details><summary><b>DimRegion</b></summary>

```m
let
    Regions = List.Sort(List.Distinct(List.RemoveNulls(List.Combine({stg_Teams[Region], stg_CostCentres[Region], stg_Clients[Region], {"Unassigned"}})))),
    T = Table.FromList(Regions, Splitter.SplitByNothing(), {"Region"}),
    Typed = Table.TransformColumnTypes(T, {{"Region", type text}})
in
    Typed
```
</details>

<details><summary><b>DimService</b></summary>

```m
let
    Source = stg_Services
in
    Source
```
</details>

<details><summary><b>DimPriority</b></summary>

```m
let
    Source = Raw_Priorities,
    Cleaned = fnCleanText(Source, {"Priority", "PriorityLabel"}),
    Typed = Table.TransformColumnTypes(Cleaned, {{"PrioritySort", Int64.Type}, {"DefaultTargetHours", type number}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"Priority"}, null)
in
    Deduped
```
</details>

<details><summary><b>DimCostCentre</b></summary>

```m
let
    Source = stg_CostCentres,
    Final = Table.SelectColumns(Source, {"CostCentreID", "CostCentreName", "Region", "Currency", "MonthlyBudget", "RateToUSD", "MonthlyBudgetUSD"})
in
    Final
```
</details>

<details><summary><b>SecurityUserRegion</b></summary>

```m
let
    Source = #table(type table [UserPrincipalName = text, Region = text], {
        {"europe.manager@example.com", "Europe"},
        {"namerica.manager@example.com", "North America"},
        {"apac.manager@example.com", "APAC"},
        {"mideast.manager@example.com", "Middle East"}})
in
    Source
```
</details>

<details><summary><b>DataQualityChecks</b></summary>

```m
let
    Inc = Table.Buffer(stg_Incidents),
    AsOfDT = DateTime.From(DataAsOfDate) + #duration(0, 23, 59, 59),
    SLA = Table.Buffer(stg_SLATransactions),
    ClientList = List.Buffer(stg_Clients[ClientID]),
    ServiceList = List.Buffer(stg_Services[ServiceID]),
    IncClient = Table.SelectColumns(Inc, {"IncidentID", "ClientID"}),
    SLAJoin = Table.NestedJoin(Table.SelectColumns(SLA, {"IncidentID", "ClientID"}), {"IncidentID"}, IncClient, {"IncidentID"}, "I", JoinKind.LeftOuter),
    SLAExp = Table.Buffer(Table.ExpandTableColumn(SLAJoin, "I", {"ClientID"}, {"IncClientID"})),
    WFRaw = Table.TransformColumnTypes(Table.SelectColumns(Raw_WorkforceAllocation, {"MonthStart"}), {{"MonthStart", type date}}),
    SR = stg_ServiceRequests,
    BL = Table.TransformColumnTypes(Raw_BacklogSnapshots, {{"OpeningBacklog", Int64.Type}, {"OpenedIncidents", Int64.Type}, {"ResolvedIncidents", Int64.Type}, {"ClosingBacklog", Int64.Type}}),
    Count = (t as table) as number => Table.RowCount(t),
    Rows = {
        {"Incidents", "Duplicate IncidentID", Count(Raw_Incidents) - Count(Inc), "Removed (first occurrence kept)", "High"},
        {"Incidents", "Missing AssignmentGroupID", Count(Table.SelectRows(Inc, each [AssignmentGroupID] = null)), "Mapped to UNASSIGNED team member", "Medium"},
        {"Incidents", "Missing AssignedToEmployeeID", Count(Table.SelectRows(Inc, each [AssignedToEmployeeID] = null)), "Mapped to UNASSIGNED employee member", "Medium"},
        {"Incidents", "ResolvedDateTime after data as-of date", Count(Table.SelectRows(Inc, each [ResolvedDateTime] <> null and [ResolvedDateTime] > AsOfDT)), "Flagged in FactIncident[DQ_ResolvedAfterAsOf]", "Low"},
        {"Incidents", "ResolvedDateTime before OpenedDateTime", Count(Table.SelectRows(Inc, each [ResolvedDateTime] <> null and [ResolvedDateTime] < [OpenedDateTime])), "Resolution hours set to blank", "High"},
        {"Incidents", "Resolved/Closed without ResolvedDateTime", Count(Table.SelectRows(Inc, each List.Contains({"Resolved", "Closed"}, [Status]) and [ResolvedDateTime] = null)), "Reported only", "Medium"},
        {"Incidents", "Open status with ResolvedDateTime", Count(Table.SelectRows(Inc, each List.Contains({"New", "In Progress", "On Hold"}, [Status]) and [ResolvedDateTime] <> null)), "Status drives backlog", "Medium"},
        {"Incidents", "Unknown ClientID", Count(Table.SelectRows(Inc, each not List.Contains(ClientList, [ClientID]))), "Reported only", "High"},
        {"Incidents", "Unknown ServiceID", Count(Table.SelectRows(Inc, each not List.Contains(ServiceList, [ServiceID]))), "Reported only", "High"},
        {"SLATransactions", "Duplicate IncidentID + SLAType", Count(SLA) - Count(Table.Distinct(SLA, {"IncidentID", "SLAType"})), "Latest StartDateTime kept", "High"},
        {"SLATransactions", "ClientID differs from parent incident", Count(Table.SelectRows(SLAExp, each [IncClientID] <> null and [IncClientID] <> [ClientID])), "Incident ClientID used", "High"},
        {"SLATransactions", "Orphan IncidentID", Count(Table.SelectRows(SLAExp, each [IncClientID] = null)), "Kept with SLA ClientID", "Medium"},
        {"SLAContracts", "Duplicate ClientID + SLAType + Priority", Count(Raw_SLAContracts) - Count(stg_SLAContracts), "Highest ContractID kept", "Medium"},
        {"WorkforceAllocation", "MonthStart not first day of month", Count(Table.SelectRows(WFRaw, each [MonthStart] <> null and Date.Day([MonthStart]) <> 1)), "Rounded to nearest month start", "Medium"},
        {"ServiceRequests", "Missing CompletedDateTime", Count(Table.SelectRows(SR, each [CompletedDateTime] = null)), "Treated as not completed", "Low"},
        {"BacklogSnapshots", "Opening + Opened - Resolved <> Closing", Count(Table.SelectRows(BL, each [OpeningBacklog] + [OpenedIncidents] - [ResolvedIncidents] <> [ClosingBacklog])), "Closing balance used as reported", "Medium"}
    },
    Result = #table(type table [TableName = text, RuleName = text, FailedRows = Int64.Type, Action = text, Severity = text], Rows),
    AddStatus = Table.AddColumn(Result, "Status", each if [FailedRows] = 0 then "Pass" else "Issue handled", type text)
in
    AddStatus
```
</details>

<details><summary><b>DataQualityProfile</b></summary>

```m
let
    Profiles = Table.Combine({
        fnDQProfile(Raw_Incidents, "Incidents", "1 Raw", {"IncidentID"}),
        fnDQProfile(stg_Incidents, "Incidents", "2 Clean", {"IncidentID"}),
        fnDQProfile(Raw_SLATransactions, "SLATransactions", "1 Raw", {"IncidentID", "SLAType"}),
        fnDQProfile(fnRemoveDuplicateKeys(stg_SLATransactions, {"IncidentID", "SLAType"}, "StartDateTime"), "SLATransactions", "2 Clean", {"IncidentID", "SLAType"}),
        fnDQProfile(Raw_SLAContracts, "SLAContracts", "1 Raw", {"ClientID", "SLAType", "Priority"}),
        fnDQProfile(stg_SLAContracts, "SLAContracts", "2 Clean", {"ClientID", "SLAType", "Priority"}),
        fnDQProfile(Raw_Employees, "Employees", "1 Raw", {"EmployeeID"}),
        fnDQProfile(Raw_WorkforceAllocation, "WorkforceAllocation", "1 Raw", {"MonthStart", "EmployeeID"}),
        fnDQProfile(stg_WorkforceAllocation, "WorkforceAllocation", "2 Clean", {"MonthStart", "EmployeeID"})
    })
in
    Profiles
```
</details>

<details><summary><b>Staging queries</b></summary>

**stg_Incidents**
```m
let
    Source = Raw_Incidents,
    Cleaned = fnCleanText(Source, {"IncidentID", "ClientID", "ServiceID", "Priority", "Status", "Category", "Channel", "AssignmentGroupID", "AssignedToEmployeeID", "VIPFlag"}),
    Keys = fnStandardiseKey(Cleaned, {"IncidentID", "ClientID", "ServiceID", "AssignmentGroupID", "AssignedToEmployeeID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"OpenedDateTime", type datetime}, {"ResolvedDateTime", type datetime}, {"ReassignmentCount", Int64.Type}}),
    NoBlankKey = Table.SelectRows(Typed, each [IncidentID] <> null),
    Deduped = fnRemoveDuplicateKeys(NoBlankKey, {"IncidentID"}, null)
in
    Deduped
```

**stg_SLATransactions**
```m
let
    Source = Raw_SLATransactions,
    Cleaned = fnCleanText(Source, {"SLATransactionID", "IncidentID", "SLAType", "BreachFlag", "SLAStatus", "ClientID"}),
    Keys = fnStandardiseKey(Cleaned, {"SLATransactionID", "IncidentID", "ClientID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"StartDateTime", type datetime}, {"TargetHours", type number}, {"ElapsedHours", type number}, {"PausedHours", type number}}),
    NoBlankKey = Table.SelectRows(Typed, each [IncidentID] <> null)
in
    NoBlankKey
```

**stg_ChangeRequests**
```m
let
    Source = Raw_ChangeRequests,
    Cleaned = fnCleanText(Source, {"ChangeID", "ClientID", "ServiceID", "ChangeStatus", "ChangeType", "AssignmentGroupID", "Outcome"}),
    Keys = fnStandardiseKey(Cleaned, {"ChangeID", "ClientID", "ServiceID", "AssignmentGroupID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"CreatedDateTime", type datetime}, {"PlannedDateTime", type datetime}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"ChangeID"}, null)
in
    Deduped
```

**stg_ServiceRequests**
```m
let
    Source = Raw_ServiceRequests,
    Cleaned = fnCleanText(Source, {"RequestID", "ClientID", "ServiceID", "RequestType", "Priority", "Status", "AssignmentGroupID", "AssignedToEmployeeID"}),
    Keys = fnStandardiseKey(Cleaned, {"RequestID", "ClientID", "ServiceID", "AssignmentGroupID", "AssignedToEmployeeID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"CreatedDateTime", type datetime}, {"CompletedDateTime", type datetime}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"RequestID"}, null)
in
    Deduped
```

**stg_Clients**
```m
let
    Source = Raw_Clients,
    Cleaned = fnCleanText(Source, {"ClientID", "ClientName", "Region", "Country", "ServiceTier", "AccountManagerID", "ClientStatus"}),
    Keys = fnStandardiseKey(Cleaned, {"ClientID", "AccountManagerID"}),
    Deduped = fnRemoveDuplicateKeys(Keys, {"ClientID"}, null)
in
    Deduped
```

**stg_Employees**
```m
let
    Source = Raw_Employees,
    Cleaned = fnCleanText(Source, {"EmployeeID", "EmployeeName", "CurrentTeamID", "Role", "Location", "EmploymentStatus"}),
    Keys = fnStandardiseKey(Cleaned, {"EmployeeID", "CurrentTeamID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"HireDate", type date}, {"SkillLevel", Int64.Type}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"EmployeeID"}, null)
in
    Deduped
```

**stg_Teams**
```m
let
    Source = Raw_Teams,
    Cleaned = fnCleanText(Source, {"TeamID", "TeamName", "SupportTier", "Region", "ManagerID"}),
    Keys = fnStandardiseKey(Cleaned, {"TeamID", "ManagerID"}),
    Deduped = fnRemoveDuplicateKeys(Keys, {"TeamID"}, null)
in
    Deduped
```

**stg_Services**
```m
let
    Source = Raw_Services,
    Cleaned = fnCleanText(Source, {"ServiceID", "ServiceName", "ServiceCategory", "Criticality", "HostingModel", "ServiceStatus"}),
    Keys = fnStandardiseKey(Cleaned, {"ServiceID"}),
    Deduped = fnRemoveDuplicateKeys(Keys, {"ServiceID"}, null)
in
    Deduped
```

**stg_SLAContracts**
```m
let
    Source = Raw_SLAContracts,
    Cleaned = fnCleanText(Source, {"ContractID", "ClientID", "SLAType", "Priority", "CoverageWindow"}),
    Keys = fnStandardiseKey(Cleaned, {"ContractID", "ClientID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"TargetHours", type number}, {"ServiceHoursPerDay", Int64.Type}, {"EffectiveStartDate", type date}, {"EffectiveEndDate", type date}}),
    // 13 duplicate Client+SLAType+Priority combinations exist: the highest ContractID is treated as the current contract
    Deduped = fnRemoveDuplicateKeys(Typed, {"ClientID", "SLAType", "Priority"}, "ContractID")
in
    Deduped
```

**stg_CostCentres**
```m
let
    Source = Raw_CostCentres,
    Cleaned = fnCleanText(Source, {"CostCentreID", "CostCentreName", "Region", "Currency"}),
    Keys = fnStandardiseKey(Cleaned, {"CostCentreID", "Currency"}),
    Typed = Table.TransformColumnTypes(Keys, {{"MonthlyBudget", type number}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"CostCentreID"}, null),
    WithFX = Table.NestedJoin(Deduped, {"Currency"}, FXRates, {"Currency"}, "FX", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(WithFX, "FX", {"RateToUSD"}),
    AddUSD = Table.AddColumn(Expanded, "MonthlyBudgetUSD", each if [RateToUSD] = null then null else Number.Round([MonthlyBudget] * [RateToUSD], 2), type nullable number)
in
    AddUSD
```

**stg_WorkforceAllocation**
```m
let
    Source = Raw_WorkforceAllocation,
    Cleaned = fnCleanText(Source, {"EmployeeID", "TeamID", "CapacityStatus"}),
    Keys = fnStandardiseKey(Cleaned, {"EmployeeID", "TeamID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"MonthStart", type date}, {"AvailableHours", type number}, {"AllocatedHours", type number}, {"OvertimeHours", type number}}),
    Renamed = Table.RenameColumns(Typed, {{"MonthStart", "PeriodDateRaw"}}),
    // Source "MonthStart" values drift (e.g. 2025-01-31, 2025-05-31): standardise to the nearest month start
    AddMonth = Table.AddColumn(Renamed, "MonthStart", each fnNearestMonthStart([PeriodDateRaw]), type date),
    Deduped = fnRemoveDuplicateKeys(AddMonth, {"MonthStart", "EmployeeID"}, "PeriodDateRaw")
in
    Deduped
```

**RateCard**
```m
let
    // ASSUMPTION: loaded hourly cost per role (USD). Replace with the HR rate card when available.
    Source = #table(type table [Role = text, HourlyRateUSD = number], {{"L1", 28}, {"L2", 38}, {"L3", 52}, {"Specialist", 65}, {"Manager", 75}})
in
    Source
```

**FXRates**
```m
let
    // ASSUMPTION: planning FX rates to USD. Replace with treasury rates when available.
    Source = #table(type table [Currency = text, RateToUSD = number], {{"USD", 1}, {"GBP", 1.27}, {"AED", 0.2723}, {"INR", 0.0118}})
in
    Source
```

</details>

## 4. Data model

Star schema with conformed dimensions. All relationships are single-direction, many-to-one; no bidirectional filters.

### 4.1 Tables, grain and keys

| Table | Type | Grain / primary key | Rows (approx.) |
|---|---|---|---|
| `FactIncident` | Fact | One row per incident (grain: IncidentID). Opened date is the active date relationship; resolved date is inactive. | 100,000 |
| `FactSLA` | Fact | One row per incident per SLA type (grain: IncidentID + SLAType) after removing duplicate SLA transactions. Client, priority, team and engineer come from the parent incident; the contract target is matched on client + SLA type + priority + effective dates. | 105,413 |
| `FactIncidentEvent` | Fact | One row per incident history event (grain: HistoryID). | 250,000 |
| `FactChange` | Fact | One row per change request (grain: ChangeID). Created date active, planned date inactive. | 20,000 |
| `FactServiceRequest` | Fact | One row per service request (grain: RequestID). Created date active, completed date inactive. | 40,000 |
| `FactWorkItem` | Fact | APPEND of incidents, service requests and changes into one unified work-item fact (grain: WorkItemID + WorkItemType). | 160,000 |
| `FactBacklog` | Fact | Daily backlog snapshot (grain: SnapshotDate + ClientID + AssignmentGroupID). Semi-additive: balances use the last snapshot in context. | 87,600 |
| `FactWorkforce` | Fact | Monthly workforce allocation (grain: MonthStart + EmployeeID). TeamID is the team the engineer was in that month (historical assignment). Labour cost = hours x role rate (assumption). | 48,000 |
| `FactBudget` | Fact | Monthly budget per cost centre (grain: MonthStart + CostCentreID), converted to USD. | 1,800 |
| `DimDate` | Dimension | Date dimension 2024-01-01 to 2027-12-31, enriched with the business calendar. Marked as date table. | 1,461 |
| `DimClient` | Dimension | Client dimension (grain: ClientID). | 12 |
| `DimEmployee` | Dimension | Engineer dimension (grain: EmployeeID) incl. an 'UNASSIGNED' member. CurrentTeam is an attribute only (historical teams live in DimEmployeeTeamHistory / FactWorkforce) to avoid ambiguous filter paths. | 2,001 |
| `DimEmployeeTeamHistory` | Dimension | SCD Type-2 style history of engineer-to-team assignments derived from monthly WorkforceAllocation (grain: AssignmentKey = one continuous stint in a team). | 45,681 |
| `DimTeam` | Dimension | Assignment group / team dimension (grain: TeamID) incl. an 'UNASSIGNED' member. | 41 |
| `DimRegion` | Dimension | Conformed operations region (grain: Region). Filters teams and cost centres so cost vs budget compares like-for-like. | 5 |
| `DimService` | Dimension | Business service dimension (grain: ServiceID). | 150 |
| `DimPriority` | Dimension | Incident priority dimension (grain: Priority). | 4 |
| `DimCostCentre` | Dimension | Cost centre dimension (grain: CostCentreID) with USD budget. | 50 |
| `SecurityUserRegion` | Utility | RLS mapping of user principal name to region. Replace the sample addresses with real users. | 4 |
| `DataQualityChecks` | Utility | Rule-based data-quality checks evaluated on every refresh. | 16 |
| `DataQualityProfile` | Utility | Row/key/null profile of key tables before (Raw) and after (Clean) transformation. | 9 |

### 4.2 Relationships

| From (many) | To (one) | Active |
|---|---|---|
| FactIncident[OpenedDate] | DimDate[Date] | Yes |
| FactIncident[ResolvedDate] | DimDate[Date] | **No** (USERELATIONSHIP) |
| FactIncident[ClientID] | DimClient[ClientID] | Yes |
| FactIncident[ServiceID] | DimService[ServiceID] | Yes |
| FactIncident[Priority] | DimPriority[Priority] | Yes |
| FactIncident[AssignmentGroupID] | DimTeam[TeamID] | Yes |
| FactIncident[AssignedToEmployeeID] | DimEmployee[EmployeeID] | Yes |
| FactSLA[StartDate] | DimDate[Date] | Yes |
| FactSLA[ClientID] | DimClient[ClientID] | Yes |
| FactSLA[ServiceID] | DimService[ServiceID] | Yes |
| FactSLA[Priority] | DimPriority[Priority] | Yes |
| FactSLA[TeamID] | DimTeam[TeamID] | Yes |
| FactSLA[EmployeeID] | DimEmployee[EmployeeID] | Yes |
| FactIncidentEvent[EventDate] | DimDate[Date] | Yes |
| FactIncidentEvent[ChangedByEmployeeID] | DimEmployee[EmployeeID] | Yes |
| FactChange[CreatedDate] | DimDate[Date] | Yes |
| FactChange[PlannedDate] | DimDate[Date] | **No** (USERELATIONSHIP) |
| FactChange[ClientID] | DimClient[ClientID] | Yes |
| FactChange[ServiceID] | DimService[ServiceID] | Yes |
| FactChange[AssignmentGroupID] | DimTeam[TeamID] | Yes |
| FactServiceRequest[CreatedDate] | DimDate[Date] | Yes |
| FactServiceRequest[CompletedDate] | DimDate[Date] | **No** (USERELATIONSHIP) |
| FactServiceRequest[ClientID] | DimClient[ClientID] | Yes |
| FactServiceRequest[ServiceID] | DimService[ServiceID] | Yes |
| FactServiceRequest[AssignmentGroupID] | DimTeam[TeamID] | Yes |
| FactServiceRequest[AssignedToEmployeeID] | DimEmployee[EmployeeID] | Yes |
| FactWorkItem[CreatedDate] | DimDate[Date] | Yes |
| FactWorkItem[ClientID] | DimClient[ClientID] | Yes |
| FactWorkItem[ServiceID] | DimService[ServiceID] | Yes |
| FactWorkItem[TeamID] | DimTeam[TeamID] | Yes |
| FactBacklog[SnapshotDate] | DimDate[Date] | Yes |
| FactBacklog[ClientID] | DimClient[ClientID] | Yes |
| FactBacklog[AssignmentGroupID] | DimTeam[TeamID] | Yes |
| FactWorkforce[MonthStart] | DimDate[Date] | Yes |
| FactWorkforce[EmployeeID] | DimEmployee[EmployeeID] | Yes |
| FactWorkforce[TeamID] | DimTeam[TeamID] | Yes |
| FactBudget[MonthStart] | DimDate[Date] | Yes |
| FactBudget[CostCentreID] | DimCostCentre[CostCentreID] | Yes |
| DimTeam[Region] | DimRegion[Region] | Yes |
| DimCostCentre[Region] | DimRegion[Region] | Yes |
| DimEmployeeTeamHistory[EmployeeID] | DimEmployee[EmployeeID] | Yes |
| DimEmployeeTeamHistory[TeamID] | DimTeam[TeamID] | Yes |

### 4.3 Design decisions

- **Multiple dates (role-playing):** one active relationship per fact (opened / start / created / snapshot / month); resolved, planned and completed dates are inactive and switched on with `USERELATIONSHIP` (e.g. `[Resolved Incidents]`).
- **Historical team and employee assignments:** facts carry the team *at the time of the event* (`AssignmentGroupID` on incidents, `TeamID` on workforce months). `DimEmployee[CurrentTeam*]` is a descriptive attribute only and is **not** related to `DimTeam`. That would create two paths from DimTeam to FactIncident (ambiguous). Stint history is in `DimEmployeeTeamHistory` (SCD Type 2: ValidFrom/ValidTo/IsCurrent), built with `Table.Group(..., GroupKind.Local)`.
- **Avoiding ambiguity:** `DimRegion` filters only `DimTeam` and `DimCostCentre` (operations region). Client region is an attribute on `DimClient`, so there is exactly one path from any dimension to any fact.
- **Unknown members:** `UNASSIGNED` rows in DimTeam/DimEmployee keep referential integrity (no blank rows in visuals).
- **Semi-additive snapshots:** backlog balances use the last snapshot date in context, not SUM over time.
- **Date table:** contiguous 2024–2027, marked as date table, with business-day/holiday flags from BusinessCalendar and a `MonthOffset` column for relative filters.

## 5. DAX measures

107 measures, all in the `_Measures` table and grouped by display folder.


### 0. Utility

| Measure | Format | DAX |
|---|---|---|
| **Data As Of Date** | `dd mmm yyyy` | <code>CALCULATE ( MAX ( FactIncident[OpenedDate] ), REMOVEFILTERS () )</code> |
| **Data As Of Label** | `text` | <code>"Data as of " & FORMAT ( [Data As Of Date], "dd mmm yyyy" )</code> |
| **SLA Target %** | `0.0%` | <code>0.95</code> |
| **Gauge Max** | `0%` | <code>1</code> |

### 1. Incidents

| Measure | Format | DAX |
|---|---|---|
| **Total Incidents** | `#,0` | <code>COUNTROWS ( FactIncident )</code> |
| **Resolved Incidents** | `#,0` | <code>CALCULATE ( COUNTROWS ( FactIncident ), USERELATIONSHIP ( FactIncident[ResolvedDate], DimDate[Date] ) )</code> |
| **Incidents Resolved (Opened Cohort)** | `#,0` | <code>CALCULATE ( [Total Incidents], FactIncident[IsResolved] = TRUE () )</code> |
| **Resolution Rate %** | `0.0%` | <code>DIVIDE ( [Incidents Resolved (Opened Cohort)], [Total Incidents] )</code> |
| **Open Incidents** | `#,0` | <code>CALCULATE ( [Total Incidents], FactIncident[IsBacklog] = TRUE () )</code> |
| **P1 Incidents** | `#,0` | <code>CALCULATE ( [Total Incidents], DimPriority[PrioritySort] = 1 )</code> |
| **P1/P2 Incidents** | `#,0` | <code>CALCULATE ( [Total Incidents], DimPriority[PrioritySort] <= 2 )</code> |
| **Critical Incident %** | `0.0%` | <code>DIVIDE ( [P1/P2 Incidents], [Total Incidents] )</code> |
| **VIP Incidents** | `#,0` | <code>CALCULATE ( [Total Incidents], FactIncident[IsVIP] = TRUE () )</code> |
| **Unassigned Incidents** | `#,0` | <code>CALCULATE ( [Total Incidents], FactIncident[AssignedToEmployeeID] = "UNASSIGNED" )</code> |
| **Avg Resolution Hours** | `#,0.0` | <code>AVERAGE ( FactIncident[ResolutionHours] )</code> |
| **Median Resolution Hours** | `#,0.0` | <code>MEDIAN ( FactIncident[ResolutionHours] )</code> |
| **Avg Reassignments** | `0.00` | <code>AVERAGE ( FactIncident[ReassignmentCount] )</code> |
| **Avg Daily Incidents** | `#,0.0` | <code>DIVIDE ( [Total Incidents], DISTINCTCOUNT ( FactIncident[OpenedDate] ) )</code> |

### 2. SLA

| Measure | Format | DAX |
|---|---|---|
| **SLA Measured** | `#,0` | <code>COUNTROWS ( FactSLA )</code> |
| **SLA Breaches** | `#,0` | <code>CALCULATE ( COUNTROWS ( FactSLA ), FactSLA[IsBreached] = TRUE () )</code> |
| **SLA Met** | `#,0` | <code>VAR Measured = [SLA Measured]<br>RETURN IF ( NOT ISBLANK ( Measured ), Measured - [SLA Breaches] )</code> |
| **SLA Compliance %** | `0.0%` | <code>DIVIDE ( [SLA Met], [SLA Measured] )</code> |
| **SLA Breach %** | `0.0%` | <code>DIVIDE ( [SLA Breaches], [SLA Measured] )</code> |
| **Response SLA Compliance %** | `0.0%` | <code>CALCULATE ( [SLA Compliance %], FactSLA[SLAType] = "Response" )</code> |
| **Resolution SLA Compliance %** | `0.0%` | <code>CALCULATE ( [SLA Compliance %], FactSLA[SLAType] = "Resolution" )</code> |
| **Contract SLA Breaches** | `#,0` | <code>CALCULATE ( COUNTROWS ( FactSLA ), FactSLA[ContractOutcome] = "Breached" )</code> |
| **Contract SLA Compliance %** | `0.0%` | <code>DIVIDE (<br>    CALCULATE ( COUNTROWS ( FactSLA ), FactSLA[ContractOutcome] = "Met" ),<br>    CALCULATE ( COUNTROWS ( FactSLA ), FactSLA[ContractOutcome] <> "No Contract" )<br>)</code> |
| **SLA Gap to Target (pts)** | `+0.0%;-0.0%;0.0%` | <code>VAR Compliance = [SLA Compliance %]<br>RETURN IF ( NOT ISBLANK ( Compliance ), Compliance - [SLA Target %] )</code> |
| **SLA At-Risk** | `#,0` | <code>CALCULATE ( COUNTROWS ( FactSLA ), FactSLA[IsAtRisk] = TRUE () )</code> |
| **Avg SLA Consumption %** | `0.0%` | <code>DIVIDE ( SUM ( FactSLA[EffectiveElapsedHours] ), SUM ( FactSLA[TargetHours] ) )</code> |
| **SLA Status Colour** | `text` | <code>VAR Compliance = [SLA Compliance %]<br>VAR Target = [SLA Target %]<br>RETURN<br>    SWITCH (<br>        TRUE (),<br>        ISBLANK ( Compliance ), BLANK (),<br>        Compliance >= Target, "#1B7F3B",<br>        Compliance >= Target - 0.10, "#B7791F",<br>        "#B42318"<br>    )</code> |

### 3. Backlog & Ageing

| Measure | Format | DAX |
|---|---|---|
| **Backlog As Of Date** | `#,0` | <code>VAR AsOf = MIN ( MAX ( DimDate[Date] ), [Data As Of Date] )<br>RETURN<br>    CALCULATE (<br>        COUNTROWS ( FactIncident ),<br>        REMOVEFILTERS ( DimDate ),<br>        FILTER (<br>            ALL ( FactIncident[OpenedDate], FactIncident[ResolvedDate] ),<br>            FactIncident[OpenedDate] <= AsOf<br>                && ( ISBLANK ( FactIncident[ResolvedDate] ) &#124;&#124; FactIncident[ResolvedDate] > AsOf )<br>        )<br>    )</code> |
| **Avg Backlog Age (Days)** | `#,0.0` | <code>CALCULATE ( AVERAGE ( FactIncident[AgeDays] ), FactIncident[IsBacklog] = TRUE () )</code> |
| **Backlog > 30 Days** | `#,0` | <code>CALCULATE ( [Open Incidents], FactIncident[AgeDays] > 30 )</code> |
| **Backlog > 30 Days %** | `0.0%` | <code>DIVIDE ( [Backlog > 30 Days], [Open Incidents] )</code> |
| **Oldest Open Incident (Days)** | `#,0` | <code>CALCULATE ( MAX ( FactIncident[AgeDays] ), FactIncident[IsBacklog] = TRUE () )</code> |
| **Snapshot Closing Backlog** | `#,0` | <code>VAR LastSnap = CALCULATE ( MAX ( FactBacklog[SnapshotDate] ) )<br>RETURN CALCULATE ( SUM ( FactBacklog[ClosingBacklog] ), DimDate[Date] = LastSnap )</code> |
| **Snapshot Opening Backlog** | `#,0` | <code>VAR FirstSnap = CALCULATE ( MIN ( FactBacklog[SnapshotDate] ) )<br>RETURN CALCULATE ( SUM ( FactBacklog[OpeningBacklog] ), DimDate[Date] = FirstSnap )</code> |
| **Snapshot P1/P2 Backlog** | `#,0` | <code>VAR LastSnap = CALCULATE ( MAX ( FactBacklog[SnapshotDate] ) )<br>RETURN CALCULATE ( SUM ( FactBacklog[P1P2Backlog] ), DimDate[Date] = LastSnap )</code> |
| **Snapshot Backlog > 30 Days** | `#,0` | <code>VAR LastSnap = CALCULATE ( MAX ( FactBacklog[SnapshotDate] ) )<br>RETURN CALCULATE ( SUM ( FactBacklog[Over30Days] ), DimDate[Date] = LastSnap )</code> |
| **Snapshot Opened** | `#,0` | <code>SUM ( FactBacklog[OpenedIncidents] )</code> |
| **Snapshot Resolved** | `#,0` | <code>SUM ( FactBacklog[ResolvedIncidents] )</code> |
| **Net Backlog Change** | `+#,0;-#,0;0` | <code>[Snapshot Opened] - [Snapshot Resolved]</code> |
| **Backlog Burn Rate** | `0.00` | <code>DIVIDE ( [Snapshot Resolved], [Snapshot Opened] )</code> |

### 4. Reopened

| Measure | Format | DAX |
|---|---|---|
| **Reopened Incidents** | `#,0` | <code>CALCULATE ( [Total Incidents], FactIncident[IsReopened] = TRUE () )</code> |
| **Reopen Rate %** | `0.0%` | <code>DIVIDE ( [Reopened Incidents], [Incidents Resolved (Opened Cohort)] )</code> |
| **Reopened P1/P2** | `#,0` | <code>CALCULATE ( [Reopened Incidents], DimPriority[PrioritySort] <= 2 )</code> |
| **Reopen Rate MoM (pts)** | `+0.0%;-0.0%;0.0%` | <code>VAR Curr = [Reopen Rate %]<br>VAR Prev = CALCULATE ( [Reopen Rate %], DATEADD ( DimDate[Date], -1, MONTH ) )<br>RETURN IF ( NOT ISBLANK ( Curr ) && NOT ISBLANK ( Prev ), Curr - Prev )</code> |

### 5. Engineer Productivity

| Measure | Format | DAX |
|---|---|---|
| **Active Engineers** | `#,0` | <code>CALCULATE ( DISTINCTCOUNT ( FactIncident[AssignedToEmployeeID] ), FactIncident[AssignedToEmployeeID] <> "UNASSIGNED" )</code> |
| **Incidents per Engineer** | `#,0.0` | <code>DIVIDE ( [Total Incidents], [Active Engineers] )</code> |
| **Resolved per Engineer** | `#,0.0` | <code>DIVIDE ( [Incidents Resolved (Opened Cohort)], [Active Engineers] )</code> |
| **Engineer Productivity Score** | `0.0` | <code>VAR Volume = [Resolved per Engineer]<br>VAR Benchmark = CALCULATE ( [Resolved per Engineer], ALLSELECTED ( DimEmployee ) )<br>VAR Quality = [SLA Compliance %]<br>RETURN IF ( NOT ISBLANK ( Volume ), 100 * ( 0.5 * MIN ( DIVIDE ( Volume, Benchmark ), 2 ) / 2 + 0.5 * Quality ) )</code> |
| **Engineer Rank (Resolved)** | `0` | <code>IF (<br>    ISINSCOPE ( DimEmployee[EmployeeName] ),<br>    RANKX ( ALLSELECTED ( DimEmployee[EmployeeName] ), [Incidents Resolved (Opened Cohort)], , DESC, DENSE )<br>)</code> |
| **Engineer Rank in Team** | `0` | <code>IF (<br>    ISINSCOPE ( DimEmployee[EmployeeName] ),<br>    VAR Team = SELECTEDVALUE ( DimEmployee[CurrentTeamID] )<br>    RETURN<br>        RANKX (<br>            CALCULATETABLE ( VALUES ( DimEmployee[EmployeeName] ), ALLSELECTED ( DimEmployee ), DimEmployee[CurrentTeamID] = Team ),<br>            [Incidents Resolved (Opened Cohort)], , DESC, DENSE<br>        )<br>)</code> |
| **Top 10 Engineers Resolved** | `#,0` | <code>CALCULATE (<br>    [Incidents Resolved (Opened Cohort)],<br>    TOPN ( 10, ALLSELECTED ( DimEmployee[EmployeeName] ), [Incidents Resolved (Opened Cohort)], DESC )<br>)</code> |
| **Team Rank (SLA Compliance)** | `0` | <code>IF (<br>    ISINSCOPE ( DimTeam[TeamName] ),<br>    RANKX ( ALLSELECTED ( DimTeam[TeamName] ), [SLA Compliance %], , DESC, DENSE )<br>)</code> |
| **Reassignment Events** | `#,0` | <code>CALCULATE ( COUNTROWS ( FactIncidentEvent ), FactIncidentEvent[IsReassignment] = TRUE () )</code> |

### 6. Workforce

| Measure | Format | DAX |
|---|---|---|
| **Available Hours** | `#,0` | <code>SUM ( FactWorkforce[AvailableHours] )</code> |
| **Allocated Hours** | `#,0` | <code>SUM ( FactWorkforce[AllocatedHours] )</code> |
| **Overtime Hours** | `#,0` | <code>SUM ( FactWorkforce[OvertimeHours] )</code> |
| **Utilisation %** | `0.0%` | <code>DIVIDE ( [Allocated Hours], [Available Hours] )</code> |
| **Utilisation incl. Overtime %** | `0.0%` | <code>DIVIDE ( [Allocated Hours] + [Overtime Hours], [Available Hours] )</code> |
| **Overtime %** | `0.0%` | <code>DIVIDE ( [Overtime Hours], [Allocated Hours] )</code> |
| **Idle Capacity Hours** | `#,0` | <code>[Available Hours] - [Allocated Hours]</code> |
| **Workforce Headcount** | `#,0` | <code>DISTINCTCOUNT ( FactWorkforce[EmployeeID] )</code> |
| **Over-Utilised Engineers** | `#,0` | <code>COUNTROWS ( FILTER ( VALUES ( FactWorkforce[EmployeeID] ), [Utilisation incl. Overtime %] > 1 ) )</code> |
| **Team Headcount (Historical)** | `#,0` | <code>VAR MinDate = MIN ( DimDate[Date] )<br>VAR MaxDate = MAX ( DimDate[Date] )<br>RETURN<br>    CALCULATE (<br>        DISTINCTCOUNT ( DimEmployeeTeamHistory[EmployeeID] ),<br>        DimEmployeeTeamHistory[ValidFrom] <= MaxDate,<br>        DimEmployeeTeamHistory[ValidTo] >= MinDate<br>    )</code> |
| **Team Transfers** | `#,0` | <code>VAR MinDate = MIN ( DimDate[Date] )<br>VAR MaxDate = MAX ( DimDate[Date] )<br>RETURN<br>    CALCULATE (<br>        COUNTROWS ( DimEmployeeTeamHistory ),<br>        DimEmployeeTeamHistory[IsFirstAssignment] = FALSE (),<br>        DimEmployeeTeamHistory[ValidFrom] >= MinDate,<br>        DimEmployeeTeamHistory[ValidFrom] <= MaxDate<br>    )</code> |

### 7. Client

| Measure | Format | DAX |
|---|---|---|
| **Active Clients** | `#,0` | <code>DISTINCTCOUNT ( FactIncident[ClientID] )</code> |
| **Client Incident Share %** | `0.0%` | <code>DIVIDE ( [Total Incidents], CALCULATE ( [Total Incidents], ALL ( DimClient ) ) )</code> |
| **Client Rank (SLA Breaches)** | `0` | <code>IF (<br>    ISINSCOPE ( DimClient[ClientName] ),<br>    RANKX ( ALLSELECTED ( DimClient[ClientName] ), [SLA Breaches], , DESC, DENSE )<br>)</code> |
| **Client Health Score** | `0.0` | <code>VAR Compliance = [SLA Compliance %]<br>VAR Reopen = [Reopen Rate %]<br>VAR Aged = [Backlog > 30 Days %]<br>RETURN<br>    IF (<br>        NOT ISBLANK ( Compliance ),<br>        ROUND ( 100 * ( 0.5 * Compliance + 0.3 * ( 1 - Reopen ) + 0.2 * ( 1 - Aged ) ), 1 )<br>    )</code> |
| **Avg Contract Target Hours** | `#,0.0` | <code>AVERAGE ( FactSLA[ContractTargetHours] )</code> |
| **Service Requests** | `#,0` | <code>COUNTROWS ( FactServiceRequest )</code> |
| **Avg Fulfilment Hours** | `#,0.0` | <code>AVERAGE ( FactServiceRequest[FulfilmentHours] )</code> |
| **Total Changes** | `#,0` | <code>COUNTROWS ( FactChange )</code> |
| **Change Success Rate %** | `0.0%` | <code>DIVIDE (<br>    CALCULATE ( [Total Changes], FactChange[Outcome] = "Successful" ),<br>    CALCULATE ( [Total Changes], FactChange[Outcome] <> "Pending" )<br>)</code> |
| **Emergency Change %** | `0.0%` | <code>DIVIDE ( CALCULATE ( [Total Changes], FactChange[ChangeType] = "Emergency" ), [Total Changes] )</code> |
| **Total Work Items** | `#,0` | <code>COUNTROWS ( FactWorkItem )</code> |

### 8. Financial

| Measure | Format | DAX |
|---|---|---|
| **Labour Cost (USD)** | `$#,0` | <code>SUM ( FactWorkforce[LabourCostUSD] )</code> |
| **Overtime Cost (USD)** | `$#,0` | <code>SUM ( FactWorkforce[OvertimeCostUSD] )</code> |
| **Overtime Cost %** | `0.0%` | <code>DIVIDE ( [Overtime Cost (USD)], [Labour Cost (USD)] )</code> |
| **Budget (USD)** | `$#,0` | <code>SUM ( FactBudget[BudgetUSD] )</code> |
| **Budget Variance (USD)** | `$#,0;-$#,0` | <code>[Budget (USD)] - [Labour Cost (USD)]</code> |
| **Budget Variance %** | `0.0%` | <code>DIVIDE ( [Budget Variance (USD)], [Budget (USD)] )</code> |
| **Budget Utilisation %** | `0.0%` | <code>DIVIDE ( [Labour Cost (USD)], [Budget (USD)] )</code> |
| **Cost per Incident (USD)** | `$#,0.00` | <code>DIVIDE ( [Labour Cost (USD)], [Total Incidents] )</code> |
| **Cost per Resolved Incident (USD)** | `$#,0.00` | <code>DIVIDE ( [Labour Cost (USD)], [Resolved Incidents] )</code> |
| **Client Allocated Cost (USD)** | `$#,0` | <code>VAR CostPerIncident = CALCULATE ( DIVIDE ( [Labour Cost (USD)], [Total Incidents] ), REMOVEFILTERS ( DimClient ) )<br>RETURN CostPerIncident * [Total Incidents]</code> |

### 9. Time Intelligence

| Measure | Format | DAX |
|---|---|---|
| **Incidents PM** | `#,0` | <code>CALCULATE ( [Total Incidents], DATEADD ( DimDate[Date], -1, MONTH ) )</code> |
| **Incidents MoM %** | `+0.0%;-0.0%;0.0%` | <code>VAR Prev = [Incidents PM]<br>RETURN DIVIDE ( [Total Incidents] - Prev, Prev )</code> |
| **Incidents PQ** | `#,0` | <code>CALCULATE ( [Total Incidents], DATEADD ( DimDate[Date], -1, QUARTER ) )</code> |
| **Incidents QoQ %** | `+0.0%;-0.0%;0.0%` | <code>VAR Prev = [Incidents PQ]<br>RETURN DIVIDE ( [Total Incidents] - Prev, Prev )</code> |
| **Incidents PY** | `#,0` | <code>CALCULATE ( [Total Incidents], SAMEPERIODLASTYEAR ( DimDate[Date] ) )</code> |
| **Incidents YoY %** | `+0.0%;-0.0%;0.0%` | <code>VAR Prev = [Incidents PY]<br>RETURN DIVIDE ( [Total Incidents] - Prev, Prev )</code> |
| **Incidents YTD** | `#,0` | <code>TOTALYTD ( [Total Incidents], DimDate[Date] )</code> |
| **SLA Compliance MoM (pts)** | `+0.0%;-0.0%;0.0%` | <code>VAR Curr = [SLA Compliance %]<br>VAR Prev = CALCULATE ( [SLA Compliance %], DATEADD ( DimDate[Date], -1, MONTH ) )<br>RETURN IF ( NOT ISBLANK ( Curr ) && NOT ISBLANK ( Prev ), Curr - Prev )</code> |
| **SLA Compliance YoY (pts)** | `+0.0%;-0.0%;0.0%` | <code>VAR Curr = [SLA Compliance %]<br>VAR Prev = CALCULATE ( [SLA Compliance %], SAMEPERIODLASTYEAR ( DimDate[Date] ) )<br>RETURN IF ( NOT ISBLANK ( Curr ) && NOT ISBLANK ( Prev ), Curr - Prev )</code> |
| **Labour Cost YoY %** | `+0.0%;-0.0%;0.0%` | <code>VAR Prev = CALCULATE ( [Labour Cost (USD)], SAMEPERIODLASTYEAR ( DimDate[Date] ) )<br>RETURN DIVIDE ( [Labour Cost (USD)] - Prev, Prev )</code> |
| **Rolling 30D Incidents** | `#,0` | <code>VAR EndDate = MIN ( MAX ( DimDate[Date] ), [Data As Of Date] )<br>RETURN CALCULATE ( [Total Incidents], DATESINPERIOD ( DimDate[Date], EndDate, -30, DAY ) )</code> |
| **Rolling 30D Prior Incidents** | `#,0` | <code>VAR EndDate = MIN ( MAX ( DimDate[Date] ), [Data As Of Date] ) - 30<br>RETURN CALCULATE ( [Total Incidents], DATESINPERIOD ( DimDate[Date], EndDate, -30, DAY ) )</code> |
| **Rolling 30D Incidents Change %** | `+0.0%;-0.0%;0.0%` | <code>DIVIDE ( [Rolling 30D Incidents] - [Rolling 30D Prior Incidents], [Rolling 30D Prior Incidents] )</code> |
| **Rolling 30D SLA Compliance %** | `0.0%` | <code>VAR EndDate = MIN ( MAX ( DimDate[Date] ), [Data As Of Date] )<br>RETURN CALCULATE ( [SLA Compliance %], DATESINPERIOD ( DimDate[Date], EndDate, -30, DAY ) )</code> |
| **Rolling 30D Avg Resolution Hours** | `#,0.0` | <code>VAR EndDate = MIN ( MAX ( DimDate[Date] ), [Data As Of Date] )<br>RETURN CALCULATE ( [Avg Resolution Hours], DATESINPERIOD ( DimDate[Date], EndDate, -30, DAY ) )</code> |

### 10. Dynamic KPI

| Measure | Format | DAX |
|---|---|---|
| **Selected KPI** | `dynamic` | <code>SWITCH (<br>    SELECTEDVALUE ( 'KPI Selector'[KPI Selector Order], 0 ),<br>    0, [Total Incidents],<br>    1, [SLA Compliance %],<br>    2, [Open Incidents],<br>    3, [Avg Resolution Hours],<br>    4, [Reopen Rate %],<br>    5, [Utilisation %],<br>    6, [Labour Cost (USD)],<br>    7, [Client Health Score]<br>)</code> |
| **Selected KPI Name** | `text` | <code>SELECTEDVALUE ( 'KPI Selector'[KPI Selector], "Total Incidents" )</code> |
| **Selected KPI Title** | `text` | <code>[Selected KPI Name] & " by month"</code> |

### Key definitions

- **Backlog (current):** incidents with Status in New, In Progress, On Hold, Reopened. **Backlog As Of Date** is the point-in-time version: opened on/before the date and not resolved by it.
- **SLA compliance:** share of SLA records (one per incident and SLA type, after de-duplication) with `BreachFlag = No`. Breach is consistent with `Elapsed − Paused > Target` on 100% of rows.
- **Contract SLA compliance:** effective elapsed hours vs the client's contracted target for that SLA type and priority. Only rows with a matching contract count.
- **Reopen rate:** reopened incidents ÷ incidents with a resolution timestamp (opened in the period).
- **Ageing:** days from opened date to the data as-of date (15 Nov 2026).

## 6. Calculation group and field parameters

**Calculation group `Time Intelligence`** (precedence 1). It works with any measure:

| Item | Logic |
|---|---|
| Current | <code>SELECTEDMEASURE ()</code> |
| PM | <code>CALCULATE ( SELECTEDMEASURE (), DATEADD ( DimDate[Date], -1, MONTH ) )</code> |
| MoM Change | <code>VAR Curr = SELECTEDMEASURE ()<br>VAR Prev = CALCULATE ( SELECTEDMEASURE (), DATEADD ( DimDate[Date], -1, MONTH ) )<br>RETURN IF ( NOT ISBLANK ( Curr ) && NOT ISBLANK ( Prev ), Curr - Prev )</code> |
| MoM % | <code>VAR Curr = SELECTEDMEASURE ()<br>VAR Prev = CALCULATE ( SELECTEDMEASURE (), DATEADD ( DimDate[Date], -1, MONTH ) )<br>RETURN DIVIDE ( Curr - Prev, Prev )</code> (format 0.0%) |
| PQ | <code>CALCULATE ( SELECTEDMEASURE (), DATEADD ( DimDate[Date], -1, QUARTER ) )</code> |
| QoQ % | <code>VAR Curr = SELECTEDMEASURE ()<br>VAR Prev = CALCULATE ( SELECTEDMEASURE (), DATEADD ( DimDate[Date], -1, QUARTER ) )<br>RETURN DIVIDE ( Curr - Prev, Prev )</code> (format 0.0%) |
| PY | <code>CALCULATE ( SELECTEDMEASURE (), SAMEPERIODLASTYEAR ( DimDate[Date] ) )</code> |
| YoY % | <code>VAR Curr = SELECTEDMEASURE ()<br>VAR Prev = CALCULATE ( SELECTEDMEASURE (), SAMEPERIODLASTYEAR ( DimDate[Date] ) )<br>RETURN DIVIDE ( Curr - Prev, Prev )</code> (format 0.0%) |
| YTD | <code>CALCULATE ( SELECTEDMEASURE (), DATESYTD ( DimDate[Date] ) )</code> |
| Rolling 30D | <code>CALCULATE ( SELECTEDMEASURE (), DATESINPERIOD ( DimDate[Date], MAX ( DimDate[Date] ), -30, DAY ) )</code> |

**Field parameter `KPI Selector`:** Total Incidents, SLA Compliance %, Open Incidents, Avg Resolution Hours, Reopen Rate %, Utilisation %, Labour Cost (USD), Client Health Score. It drives `[Selected KPI]`, which has a dynamic format string.

**Field parameter `Dimension Selector`:** Client, Team, Service Category, Priority, Incident Category, Channel. It swaps the axis of the workload chart.

## 7. Report pages

| Page | Purpose | Main visuals |
|---|---|---|
| Executive Command Center | Overall performance | 6 KPI cards, opened vs resolved trend, SLA gauge vs 95% target, priority mix, SLA by client, backlog snapshot trend, dynamic KPI chart (field parameter) |
| Incident & SLA Intelligence | Breaches, trends, priorities, ageing | SLA cards, breaches vs compliance combo **or** service detail table (bookmarks), priority × SLA type matrix, ageing buckets, category mix, MoM/YoY matrix (calculation group) |
| Workforce & Productivity | Engineers, teams, utilisation | Engineer leaderboard with ranks (drill-through), utilisation/overtime trend, workload by field parameter, team workload, team scorecard with historical headcount |
| Client & Financial Performance | Clients, contracts, cost | Client scorecard (drill-through), labour cost vs budget, cost vs budget by region, contract SLA matrix, change outcomes |
| Engineer Detail *(hidden, drill-through)* | One engineer | Cards, trend, SLA by priority |
| Client Detail *(hidden, drill-through)* | One client | Cards, trend, SLA by service category |

Every page has date-range, ops-region, client and priority slicers, plus one page-specific slicer, and navigation buttons. Bookmarks `SLA - Trend view` and `SLA - Detail view` switch the top-left visual on page 2.

## 8. Row-level security

| Role | Rule |
|---|---|
| **Executive - All Data** — Full access to every row. | No filter |
| **Client Region Manager** — Dynamic: sees only clients in the region mapped to their login in SecurityUserRegion. | `DimClient`: <code>[Region] IN CALCULATETABLE ( VALUES ( SecurityUserRegion[Region] ), SecurityUserRegion[UserPrincipalName] = USERPRINCIPALNAME () )</code><br>`SecurityUserRegion`: <code>[UserPrincipalName] = USERPRINCIPALNAME ()</code> |
| **Operations Region Manager** — Dynamic: sees only teams and cost centres in the region mapped to their login. | `DimRegion`: <code>[Region] IN CALCULATETABLE ( VALUES ( SecurityUserRegion[Region] ), SecurityUserRegion[UserPrincipalName] = USERPRINCIPALNAME () )</code><br>`SecurityUserRegion`: <code>[UserPrincipalName] = USERPRINCIPALNAME ()</code> |
| **Test - Europe Clients** — Static test role for 'View as' validation. | `DimClient`: <code>[Region] = "Europe"</code> |
| **Test - APAC Operations** — Static test role for 'View as' validation. | `DimRegion`: <code>[Region] = "APAC"</code> |

**Set-up after publishing:** replace the sample addresses in `SecurityUserRegion` (Power Query) with real UPNs, publish, then in the Service open *Semantic model → Security* and add users or groups to the roles. **Test in Desktop:** *Modeling → View as → Test - Europe Clients*. The client slicer should show only Enterprise Client 02, 06 and 10 (Europe), as verified in Desktop, and totals should drop.

## 9. Incremental refresh

- `RangeStart` / `RangeEnd` (DateTime) parameters filter `FactIncident` on `OpenedDateTime`.
- Policy (configured and saved in Power BI Desktop, stored as `refreshPolicy` in `FactIncident.tmdl`): archive **5 years**, refresh the last **3 months** incrementally.
- Desktop shows an "unable to confirm the M query can be folded" warning. This is expected for an Excel source.
- It takes effect only after publishing to the Power BI Service (Pro, PPU or Premium/Fabric). In Desktop the parameters load 2024-01-01 → 2027-01-01, which is all data.
- Excel sources do not fold, so the Service still reads the file once per partition. For real gains, move the source to a foldable store (SQL, lakehouse, Dataverse).

## Report-level filter

All pages carry a hidden report filter `DimDate[Year] in {2024, 2025, 2026}`. It drops the calendar padding years without cutting off the December 2026 workforce and budget months.

## 10. Performance optimisation (DAX Studio)

`04_Performance/DAXStudio_Benchmark.dax` holds the benchmark queries. Procedure:

1. Open the report in Power BI Desktop, start DAX Studio and connect to the open PBIX model.
2. Turn on **Server Timings** and **Query Plan**, clear the cache, and run each query. Record Total, FE and SE time and the SE query count.
3. **Advanced → View Metrics** (VertiPaq Analyzer): check column sizes. Expected largest columns are IDs (`IncidentID`, `HistoryID`, `SLATransactionID`). Hide them, or remove them if not needed for drill-down.
4. In Desktop, **Optimize → Performance Analyzer**: record each page and copy slow visual queries into DAX Studio.

Optimisations already applied:

- Boolean flag columns (`IsBacklog`, `IsBreached`, `IsResolved`, …) give cheap storage-engine filters instead of string tests in FILTER.
- `Backlog As Of Date` filters a two-column `ALL()` table rather than the whole fact.
- `DIVIDE` everywhere, variables to avoid repeated evaluation, and no bidirectional relationships.
- High-cardinality datetime columns removed; auto date/time off; implicit measures discouraged.
- Ranking measures are guarded with `ISINSCOPE` so they don't evaluate at total level.

## 11. Testing and validation

### 11.1 Expected values (computed independently in Python from the raw workbooks)

Check these in Desktop with no slicers applied. A table visual or DAX Studio `EVALUATE ROW(...)` works.

| Check | Expected |
|---|---|
| Total Incidents | 100,000 |
| Open Incidents | 66,477 |
| Incidents Resolved (Opened Cohort) | 50,087 |
| Resolution Rate % | 50.09% |
| P1 Incidents | 25,187 |
| Critical Incident % | 49.98% |
| VIP Incidents | 49,994 |
| Unassigned Incidents | 985 |
| Avg Resolution Hours | 251.44 |
| Median Resolution Hours | 253.00 |
| Avg Reassignments | 4.00 |
| Reopened Incidents | 16,564 |
| Reopen Rate % | 33.07% |
| Avg Backlog Age (Days) | 524.70 |
| Backlog > 30 Days | 64,564 |
| Oldest Open Incident (Days) | 1,049 |
| Backlog As Of 2026-11-15 | 50,367 |
| SLA Measured | 105,413 |
| SLA Breaches | 78,350 |
| SLA Compliance % | 25.67% |
| Response SLA Compliance % | 25.53% |
| Resolution SLA Compliance % | 25.81% |
| Contract SLA Compliance % | 15.07% |
| SLA rows with contract | 51,572 |
| Active Engineers | 2,000 |
| Available Hours | 7,197,170.00 |
| Allocated Hours | 5,754,873.00 |
| Overtime Hours | 956,522.00 |
| Utilisation % | 79.96% |
| Labour Cost (USD) | 370,449,430.00 |
| Budget (USD) per month (all CCs) | 8,485,743.82 |
| Budget (USD) 36 months | 305,486,777.51 |
| Snapshot Closing Backlog (2026-11-30) | 21,444 |
| Snapshot P1/P2 Backlog (2026-11-30) | 3,205 |
| Backlog balance mismatches | 2,563 |
| Team assignment stints | 45,681 |
| Distinct months after standardisation | 24 |
| Service Requests | 40,000 |
| Total Changes | 20,000 |
| Change Success Rate % | 33.39% |
| Total Work Items | 160,000 |

### 11.2 Data-quality checks (table `DataQualityChecks`)

| Rule | Expected failed rows |
|---|---|
| missing AssignmentGroupID | 1,564 |
| missing AssignedTo | 985 |
| resolved after as-of | 454 |
| SLA duplicates | 44,587 |
| SLA client mismatch | 137,660 |
| contract duplicates | 13 |
| workforce non-month-start | 42,000 |
| SR missing completed | 4,731 |

### 11.3 Test checklist

| # | Area | Test | Result |
|---|---|---|---|
| 1 | ETL | Refresh completes without errors; `DataQualityProfile` shows Clean SLA duplicates = 0 and Workforce duplicates = 0. | ☐ |
| 2 | ETL | `DimDate` has 1,461 rows, contiguous dates, and is marked as the date table. | ☐ |
| 3 | ETL | `FactWorkforce[MonthStart]` has 24 distinct values, all on the 1st of a month. | ☐ |
| 4 | Relationships | Model view: no dashed active lines except the 3 intended inactive date relationships; no bidirectional arrows. | ☐ |
| 5 | Relationships | Table visual of DimTeam[TeamName] + [Total Incidents]: totals = 100,000 with an 'Unassigned' row = 1,564. | ☐ |
| 6 | DAX | Every value in 11.1 matches (tolerance ±0.1% for averages). | ☐ |
| 7 | DAX | `[Resolved Incidents]` by YearMonth differs from `[Incidents Resolved (Opened Cohort)]` (proves USERELATIONSHIP). | ☐ |
| 8 | DAX | Calculation group 'PY' for Nov 2026 equals `[Incidents PY]` for Nov 2026. | ☐ |
| 9 | SLA | `[SLA Met] + [SLA Breaches] = [SLA Measured]` for every client; compliance by Response/Resolution matches 11.1. | ☐ |
| 10 | SLA | Pick one incident in FactSLA: EffectiveElapsedHours = Elapsed − Paused, and IsBreached matches Effective > Target. | ☐ |
| 11 | Security | View as 'Test - Europe Clients' → only Europe clients; 'Test - APAC Operations' → only APAC teams and cost centres. | ☐ |
| 12 | Security | View as 'Client Region Manager' with *Other user* = europe.manager@example.com → same as the Europe test role. | ☐ |
| 13 | Report | Drill-through from the engineer and client tables opens the detail page filtered to the selected row; Back works. | ☐ |
| 14 | Report | Bookmark buttons toggle the trend chart and detail table on page 2; KPI slicer changes the dynamic chart and its format. | ☐ |

## 12. Assumptions and open items

- **Labour cost:** the data has no cost actuals. Cost = allocated hours × role rate + overtime × rate × 1.5. Rates (USD/h): L1 28, L2 38, L3 52, Specialist 65, Manager 75. Edit `RateCard`.
- **FX:** budgets are converted to USD with planning rates (GBP 1.27, AED 0.2723, INR 0.0118). Edit `FXRates`.
- **Client cost** is allocated by incident share (`[Client Allocated Cost (USD)]`), because workforce data has no client dimension.
- **SLA hours** are taken as reported (`ElapsedHours − PausedHours`). Business-hours SLA clocks would need event timestamps that the source doesn't have.
- **Data shape:** the source looks synthetic. Statuses are spread evenly, about 74% of SLAs breach, and the average backlog age is about 525 days. The numbers are correct for the data but would look extreme to a business audience.
- **IncidentHistory** values are not consistent with ChangedField (for example, priority values appear in 'Assigned To' rows). Only event counts and reassignment flags are used.

## 13. Deployment steps

1. Copy the `ITOC_PowerBI` folder to a short path (for example `C:\ITOC`). Windows path-length limits break deep paths.
2. Open `ITOC_Command_Center.pbip` in Power BI Desktop. If asked, enable *File → Options → Preview features → Power BI Project (.pbip) save option* and *Store reports using enhanced metadata format (PBIR)*.
3. *Transform data → Edit parameters*: set `DataFolder` to the folder that holds the three workbooks (with a trailing `\`). Refresh.
4. Run the checks in section 11. *File → Save as* `.pbix` if a single file is needed.
5. Publish, set the data source credentials or gateway, configure RLS membership, and let the first refresh create the incremental partitions.

## Appendix: report UX conventions

- **KPI cards show "No data" instead of (Blank).** Each card uses a hidden wrapper measure in display folder `98 Card display`, for example `'Card - Labour Cost (USD)' = COALESCE([Labour Cost (USD)], 0)`. Its dynamic format string shows `"No data"` when the base measure is blank and the base format otherwise. Tables and charts keep using the original measures, so no zero rows appear. The wrappers are generated by `05_Scripts/patch2_nodata_sync.py`.
- **Synced slicers.** Date, Ops region, Client and Priority are in sync groups (`sync_date`, `sync_region`, `sync_client`, `sync_priority`) across the four main pages. A selection follows the user from page to page. The page-specific slicer (KPI, SLA type, Workload by, Service tier) stays local.
- **Theme.** "ITOC Midnight" (`StaticResources/RegisteredResources/ITOC_Midnight.json`) plus one background image per page with the gradient KPI tiles. Selected slicer checkboxes are cyan (`selectionIcon`). After moving or resizing KPI cards, close Desktop and run `05_Scripts/restyle.py` to redraw the tiles.
