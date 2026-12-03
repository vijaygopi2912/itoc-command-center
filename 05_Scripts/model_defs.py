# Definitions for the ITOC semantic model: Power Query (M), tables, measures, roles.
W1 = "ITOC_01_Operational_Data.xlsx"
W2 = "ITOC_02_Reference_Data.xlsx"
W3 = "ITOC_03_Historical_Operations.xlsx"

# ---------------------------------------------------------------- parameters
PARAMETERS = [
    ("DataFolder", r'"C:\ITOC\01_Raw_Data\" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]', "Text",
     "Folder that holds the three ITOC workbooks (must end with a backslash)."),
    ("DataAsOfDate", '#date(2026, 11, 15) meta [IsParameterQuery=true, Type="Date", IsParameterQueryRequired=true]', "Date",
     "Extract date of the source data; used for ageing and data-quality checks."),
    ("RangeStart", '#datetime(2024, 1, 1, 0, 0, 0) meta [IsParameterQuery=true, Type="DateTime", IsParameterQueryRequired=true]', "DateTime",
     "Incremental refresh window start (managed by the Power BI Service after publish)."),
    ("RangeEnd", '#datetime(2027, 1, 1, 0, 0, 0) meta [IsParameterQuery=true, Type="DateTime", IsParameterQueryRequired=true]', "DateTime",
     "Incremental refresh window end (managed by the Power BI Service after publish)."),
    ("OvertimeMultiplier", '1.5 meta [IsParameterQuery=true, Type="Number", IsParameterQueryRequired=true]', "Number",
     "Overtime pay multiplier applied to the hourly rate."),
]

# ---------------------------------------------------------------- reusable functions
FUNCTIONS = {
"fnLoadSheet": """
(WorkbookFile as text, SheetName as text) as table =>
let
    // Excel.Workbook(file, useHeaders = true, delayTypes = true) - headers promoted, types applied later
    Source = Excel.Workbook(File.Contents(DataFolder & WorkbookFile), true, true),
    Sheet = Source{[Item = SheetName, Kind = "Sheet"]}[Data]
in
    Sheet
""",
"fnCleanText": """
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
""",
"fnStandardiseKey": """
(InputTable as table, Columns as list) as table =>
let
    Upper = Table.TransformColumns(InputTable, List.Transform(Columns, (c) => {c, (v) => if v = null then null else Text.Upper(Text.Trim(Text.From(v))), type nullable text}))
in
    Upper
""",
"fnRemoveDuplicateKeys": """
(InputTable as table, KeyColumns as list, optional KeepLatestBy as nullable text) as table =>
let
    // When KeepLatestBy is given, the row with the highest value of that column wins
    Sorted = if KeepLatestBy = null then InputTable else Table.Buffer(Table.Sort(InputTable, {{KeepLatestBy, Order.Descending}})),
    Deduped = Table.Distinct(Sorted, KeyColumns)
in
    Deduped
""",
"fnHoursBetween": """
(StartDT as nullable datetime, EndDT as nullable datetime) as nullable number =>
    if StartDT = null or EndDT = null or EndDT < StartDT then null
    else Number.Round(Duration.TotalHours(EndDT - StartDT), 2)
""",
"fnNearestMonthStart": """
(d as nullable date) as nullable date =>
    if d = null then null
    else if Date.Day(d) >= 15 then Date.StartOfMonth(Date.AddMonths(d, 1))
    else Date.StartOfMonth(d)
""",
"fnAgeBucket": """
(AgeDays as nullable number) as text =>
    if AgeDays = null then "Not in backlog"
    else if AgeDays <= 1 then "0-1 days"
    else if AgeDays <= 7 then "2-7 days"
    else if AgeDays <= 30 then "8-30 days"
    else if AgeDays <= 90 then "31-90 days"
    else if AgeDays <= 365 then "91-365 days"
    else "365+ days"
""",
"fnAgeBucketSort": """
(AgeDays as nullable number) as number =>
    if AgeDays = null then 99
    else if AgeDays <= 1 then 1
    else if AgeDays <= 7 then 2
    else if AgeDays <= 30 then 3
    else if AgeDays <= 90 then 4
    else if AgeDays <= 365 then 5
    else 6
""",
"fnDQProfile": """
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
""",
}

# ---------------------------------------------------------------- staging (not loaded)
RAW_SHEETS = [
    ("Raw_Incidents", W1, "Incidents"), ("Raw_IncidentHistory", W1, "IncidentHistory"),
    ("Raw_SLATransactions", W1, "SLATransactions"), ("Raw_ChangeRequests", W1, "ChangeRequests"),
    ("Raw_ServiceRequests", W1, "ServiceRequests"),
    ("Raw_Clients", W2, "Clients"), ("Raw_Employees", W2, "Employees"), ("Raw_Teams", W2, "Teams"),
    ("Raw_Services", W2, "Services"), ("Raw_Priorities", W2, "Priorities"), ("Raw_SLAContracts", W2, "SLAContracts"),
    ("Raw_BusinessCalendar", W2, "BusinessCalendar"), ("Raw_CostCentres", W2, "CostCentres"),
    ("Raw_BacklogSnapshots", W3, "BacklogSnapshots"), ("Raw_WorkforceAllocation", W3, "WorkforceAllocation"),
]

STAGING = {
"stg_Incidents": """
let
    Source = Raw_Incidents,
    Cleaned = fnCleanText(Source, {"IncidentID", "ClientID", "ServiceID", "Priority", "Status", "Category", "Channel", "AssignmentGroupID", "AssignedToEmployeeID", "VIPFlag"}),
    Keys = fnStandardiseKey(Cleaned, {"IncidentID", "ClientID", "ServiceID", "AssignmentGroupID", "AssignedToEmployeeID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"OpenedDateTime", type datetime}, {"ResolvedDateTime", type datetime}, {"ReassignmentCount", Int64.Type}}),
    NoBlankKey = Table.SelectRows(Typed, each [IncidentID] <> null),
    Deduped = fnRemoveDuplicateKeys(NoBlankKey, {"IncidentID"}, null)
in
    Deduped
""",
"stg_SLATransactions": """
let
    Source = Raw_SLATransactions,
    Cleaned = fnCleanText(Source, {"SLATransactionID", "IncidentID", "SLAType", "BreachFlag", "SLAStatus", "ClientID"}),
    Keys = fnStandardiseKey(Cleaned, {"SLATransactionID", "IncidentID", "ClientID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"StartDateTime", type datetime}, {"TargetHours", type number}, {"ElapsedHours", type number}, {"PausedHours", type number}}),
    NoBlankKey = Table.SelectRows(Typed, each [IncidentID] <> null)
in
    NoBlankKey
""",
"stg_ChangeRequests": """
let
    Source = Raw_ChangeRequests,
    Cleaned = fnCleanText(Source, {"ChangeID", "ClientID", "ServiceID", "ChangeStatus", "ChangeType", "AssignmentGroupID", "Outcome"}),
    Keys = fnStandardiseKey(Cleaned, {"ChangeID", "ClientID", "ServiceID", "AssignmentGroupID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"CreatedDateTime", type datetime}, {"PlannedDateTime", type datetime}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"ChangeID"}, null)
in
    Deduped
""",
"stg_ServiceRequests": """
let
    Source = Raw_ServiceRequests,
    Cleaned = fnCleanText(Source, {"RequestID", "ClientID", "ServiceID", "RequestType", "Priority", "Status", "AssignmentGroupID", "AssignedToEmployeeID"}),
    Keys = fnStandardiseKey(Cleaned, {"RequestID", "ClientID", "ServiceID", "AssignmentGroupID", "AssignedToEmployeeID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"CreatedDateTime", type datetime}, {"CompletedDateTime", type datetime}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"RequestID"}, null)
in
    Deduped
""",
"stg_Clients": """
let
    Source = Raw_Clients,
    Cleaned = fnCleanText(Source, {"ClientID", "ClientName", "Region", "Country", "ServiceTier", "AccountManagerID", "ClientStatus"}),
    Keys = fnStandardiseKey(Cleaned, {"ClientID", "AccountManagerID"}),
    Deduped = fnRemoveDuplicateKeys(Keys, {"ClientID"}, null)
in
    Deduped
""",
"stg_Employees": """
let
    Source = Raw_Employees,
    Cleaned = fnCleanText(Source, {"EmployeeID", "EmployeeName", "CurrentTeamID", "Role", "Location", "EmploymentStatus"}),
    Keys = fnStandardiseKey(Cleaned, {"EmployeeID", "CurrentTeamID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"HireDate", type date}, {"SkillLevel", Int64.Type}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"EmployeeID"}, null)
in
    Deduped
""",
"stg_Teams": """
let
    Source = Raw_Teams,
    Cleaned = fnCleanText(Source, {"TeamID", "TeamName", "SupportTier", "Region", "ManagerID"}),
    Keys = fnStandardiseKey(Cleaned, {"TeamID", "ManagerID"}),
    Deduped = fnRemoveDuplicateKeys(Keys, {"TeamID"}, null)
in
    Deduped
""",
"stg_Services": """
let
    Source = Raw_Services,
    Cleaned = fnCleanText(Source, {"ServiceID", "ServiceName", "ServiceCategory", "Criticality", "HostingModel", "ServiceStatus"}),
    Keys = fnStandardiseKey(Cleaned, {"ServiceID"}),
    Deduped = fnRemoveDuplicateKeys(Keys, {"ServiceID"}, null)
in
    Deduped
""",
"stg_SLAContracts": """
let
    Source = Raw_SLAContracts,
    Cleaned = fnCleanText(Source, {"ContractID", "ClientID", "SLAType", "Priority", "CoverageWindow"}),
    Keys = fnStandardiseKey(Cleaned, {"ContractID", "ClientID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"TargetHours", type number}, {"ServiceHoursPerDay", Int64.Type}, {"EffectiveStartDate", type date}, {"EffectiveEndDate", type date}}),
    // 13 duplicate Client+SLAType+Priority combinations exist: the highest ContractID is treated as the current contract
    Deduped = fnRemoveDuplicateKeys(Typed, {"ClientID", "SLAType", "Priority"}, "ContractID")
in
    Deduped
""",
"stg_CostCentres": """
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
""",
"stg_WorkforceAllocation": """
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
""",
"RateCard": """
let
    // ASSUMPTION: loaded hourly cost per role (USD). Replace with the HR rate card when available.
    Source = #table(type table [Role = text, HourlyRateUSD = number], {{"L1", 28}, {"L2", 38}, {"L3", 52}, {"Specialist", 65}, {"Manager", 75}})
in
    Source
""",
"FXRates": """
let
    // ASSUMPTION: planning FX rates to USD. Replace with treasury rates when available.
    Source = #table(type table [Currency = text, RateToUSD = number], {{"USD", 1}, {"GBP", 1.27}, {"AED", 0.2723}, {"INR", 0.0118}})
in
    Source
""",
}

# ---------------------------------------------------------------- loaded tables
# column spec: (name, dataType, extra-props dict)
S, I, D, DT, B = "string", "int64", "double", "dateTime", "boolean"

INC_PARTITION = """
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
"""

TABLES = {}

TABLES["FactIncident"] = dict(
    description="One row per incident (grain: IncidentID). Opened date is the active date relationship; resolved date is inactive.",
    m=INC_PARTITION, refresh_policy=True,
    columns=[("IncidentID", S, {}), ("ClientID", S, {"hidden": 1}), ("ServiceID", S, {"hidden": 1}), ("Priority", S, {"hidden": 1}),
             ("Status", S, {}), ("Category", S, {}), ("Channel", S, {}), ("AssignmentGroupID", S, {"hidden": 1}),
             ("AssignedToEmployeeID", S, {"hidden": 1}), ("OpenedDate", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}), ("OpenedHour", I, {}),
             ("ResolvedDate", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}), ("ResolutionHours", D, {}), ("ReassignmentCount", I, {}),
             ("IsResolved", B, {}), ("IsBacklog", B, {}), ("IsReopened", B, {}), ("IsVIP", B, {}), ("AgeDays", I, {}),
             ("AgeBucket", S, {"sortBy": "AgeBucketSort"}), ("AgeBucketSort", I, {"hidden": 1}), ("DQ_ResolvedAfterAsOf", B, {})])

TABLES["FactSLA"] = dict(
    description="One row per incident per SLA type (grain: IncidentID + SLAType) after removing duplicate SLA transactions. Client, priority, team and engineer come from the parent incident; the contract target is matched on client + SLA type + priority + effective dates.",
    m="""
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
""",
    columns=[("SLATransactionID", S, {}), ("IncidentID", S, {}), ("SLAType", S, {}), ("SLAStatus", S, {}),
             ("ClientID", S, {"hidden": 1}), ("Priority", S, {"hidden": 1}), ("TeamID", S, {"hidden": 1}), ("EmployeeID", S, {"hidden": 1}),
             ("ServiceID", S, {"hidden": 1}), ("StartDate", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}), ("TargetHours", D, {}), ("ElapsedHours", D, {}),
             ("PausedHours", D, {}), ("EffectiveElapsedHours", D, {}), ("IsBreached", B, {}), ("IsAtRisk", B, {}),
             ("SLAConsumptionPct", D, {"fmt": "0.0%"}), ("ContractID", S, {}), ("ContractTargetHours", D, {}),
             ("CoverageWindow", S, {}), ("ContractOutcome", S, {})])

TABLES["FactIncidentEvent"] = dict(
    description="One row per incident history event (grain: HistoryID).",
    m="""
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
""",
    columns=[("HistoryID", S, {}), ("IncidentID", S, {}), ("EventDate", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}), ("ChangedField", S, {}),
             ("OldValue", S, {}), ("NewValue", S, {}), ("ChangedByEmployeeID", S, {"hidden": 1}), ("EventSource", S, {}), ("IsReassignment", B, {})])

TABLES["FactChange"] = dict(
    description="One row per change request (grain: ChangeID). Created date active, planned date inactive.",
    m="""
let
    Source = stg_ChangeRequests,
    AddCreated = Table.AddColumn(Source, "CreatedDate", each Date.From([CreatedDateTime]), type date),
    AddPlanned = Table.AddColumn(AddCreated, "PlannedDate", each if [PlannedDateTime] = null then null else Date.From([PlannedDateTime]), type nullable date),
    AddLead = Table.AddColumn(AddPlanned, "LeadTimeHours", each fnHoursBetween([CreatedDateTime], [PlannedDateTime]), type nullable number),
    AddSuccess = Table.AddColumn(AddLead, "IsSuccessful", each [Outcome] = "Successful", type logical),
    Final = Table.SelectColumns(AddSuccess, {"ChangeID", "ClientID", "ServiceID", "AssignmentGroupID", "ChangeStatus", "ChangeType", "Outcome", "CreatedDate", "PlannedDate", "LeadTimeHours", "IsSuccessful"})
in
    Final
""",
    columns=[("ChangeID", S, {}), ("ClientID", S, {"hidden": 1}), ("ServiceID", S, {"hidden": 1}), ("AssignmentGroupID", S, {"hidden": 1}),
             ("ChangeStatus", S, {}), ("ChangeType", S, {}), ("Outcome", S, {}), ("CreatedDate", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}),
             ("PlannedDate", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}), ("LeadTimeHours", D, {}), ("IsSuccessful", B, {})])

TABLES["FactServiceRequest"] = dict(
    description="One row per service request (grain: RequestID). Created date active, completed date inactive.",
    m="""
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
""",
    columns=[("RequestID", S, {}), ("ClientID", S, {"hidden": 1}), ("ServiceID", S, {"hidden": 1}), ("RequestType", S, {}),
             ("RequestPriority", S, {}), ("Status", S, {}), ("AssignmentGroupID", S, {"hidden": 1}), ("AssignedToEmployeeID", S, {"hidden": 1}),
             ("CreatedDate", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}), ("CompletedDate", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}),
             ("FulfilmentHours", D, {}), ("IsCompleted", B, {})])

TABLES["FactWorkItem"] = dict(
    description="APPEND of incidents, service requests and changes into one unified work-item fact (grain: WorkItemID + WorkItemType).",
    m="""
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
""",
    columns=[("WorkItemID", S, {}), ("WorkItemType", S, {}), ("ClientID", S, {"hidden": 1}), ("ServiceID", S, {"hidden": 1}),
             ("TeamID", S, {"hidden": 1}), ("Status", S, {}), ("CreatedDate", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}),
             ("ClosedDate", DT, {"fmt": "yyyy-mm-dd"}), ("CycleTimeHours", D, {})])

TABLES["FactBacklog"] = dict(
    description="Daily backlog snapshot (grain: SnapshotDate + ClientID + AssignmentGroupID). Semi-additive: balances use the last snapshot in context.",
    m="""
let
    Source = Raw_BacklogSnapshots,
    Cleaned = fnCleanText(Source, {"ClientID", "AssignmentGroupID"}),
    Keys = fnStandardiseKey(Cleaned, {"ClientID", "AssignmentGroupID"}),
    Typed = Table.TransformColumnTypes(Keys, {{"SnapshotDate", type date}, {"OpeningBacklog", Int64.Type}, {"OpenedIncidents", Int64.Type}, {"ResolvedIncidents", Int64.Type}, {"ClosingBacklog", Int64.Type}, {"P1P2Backlog", Int64.Type}, {"Over30Days", Int64.Type}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"SnapshotDate", "ClientID", "AssignmentGroupID"}, null),
    AddCheck = Table.AddColumn(Deduped, "DQ_BalanceMismatch", each [OpeningBacklog] + [OpenedIncidents] - [ResolvedIncidents] <> [ClosingBacklog], type logical)
in
    AddCheck
""",
    columns=[("SnapshotDate", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}), ("ClientID", S, {"hidden": 1}), ("AssignmentGroupID", S, {"hidden": 1}),
             ("OpeningBacklog", I, {}), ("OpenedIncidents", I, {}), ("ResolvedIncidents", I, {}), ("ClosingBacklog", I, {}),
             ("P1P2Backlog", I, {}), ("Over30Days", I, {}), ("DQ_BalanceMismatch", B, {})])

TABLES["FactWorkforce"] = dict(
    description="Monthly workforce allocation (grain: MonthStart + EmployeeID). TeamID is the team the engineer was in that month (historical assignment). Labour cost = hours x role rate (assumption).",
    m="""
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
""",
    columns=[("MonthStart", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}), ("PeriodDateRaw", DT, {"fmt": "yyyy-mm-dd"}), ("EmployeeID", S, {"hidden": 1}),
             ("TeamID", S, {"hidden": 1}), ("CapacityStatus", S, {}), ("AvailableHours", D, {}), ("AllocatedHours", D, {}),
             ("OvertimeHours", D, {}), ("HourlyRateUSD", D, {}), ("LabourCostUSD", D, {"fmt": "$#,0"}), ("OvertimeCostUSD", D, {"fmt": "$#,0"})])

TABLES["FactBudget"] = dict(
    description="Monthly budget per cost centre (grain: MonthStart + CostCentreID), converted to USD.",
    m="""
let
    Months = List.Generate(() => #date(2024, 1, 1), each _ <= #date(2026, 12, 1), each Date.AddMonths(_, 1)),
    MonthTable = Table.TransformColumnTypes(Table.FromList(Months, Splitter.SplitByNothing(), {"MonthStart"}), {{"MonthStart", type date}}),
    CC = Table.SelectColumns(stg_CostCentres, {"CostCentreID", "MonthlyBudget", "Currency", "MonthlyBudgetUSD"}),
    Cross = Table.AddColumn(MonthTable, "CC", each CC),
    Expanded = Table.ExpandTableColumn(Cross, "CC", {"CostCentreID", "MonthlyBudget", "Currency", "MonthlyBudgetUSD"}, {"CostCentreID", "BudgetLocal", "Currency", "BudgetUSD"}),
    Typed = Table.TransformColumnTypes(Expanded, {{"CostCentreID", type text}, {"Currency", type text}, {"BudgetLocal", type number}, {"BudgetUSD", type number}})
in
    Typed
""",
    columns=[("MonthStart", DT, {"fmt": "yyyy-mm-dd", "hidden": 1}), ("CostCentreID", S, {"hidden": 1}), ("BudgetLocal", D, {"fmt": "#,0"}),
             ("Currency", S, {}), ("BudgetUSD", D, {"fmt": "$#,0"})])

TABLES["DimDate"] = dict(
    description="Date dimension 2024-01-01 to 2027-12-31, enriched with the business calendar. Marked as date table.",
    date_table=True,
    m="""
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
""",
    columns=[("Date", DT, {"fmt": "yyyy-mm-dd", "key": 1}), ("Year", I, {}), ("QuarterNo", I, {"hidden": 1}), ("Quarter", S, {}),
             ("YearQuarter", S, {"sortBy": "YearQuarterSort"}), ("YearQuarterSort", I, {"hidden": 1}), ("MonthNo", I, {"hidden": 1}),
             ("MonthName", S, {"sortBy": "MonthNo"}), ("MonthShort", S, {"sortBy": "MonthNo"}), ("YearMonth", S, {"sortBy": "YearMonthSort"}),
             ("YearMonthSort", I, {"hidden": 1}), ("MonthStart", DT, {"fmt": "yyyy-mm-dd"}), ("WeekStart", DT, {"fmt": "yyyy-mm-dd"}),
             ("DayOfWeekNo", I, {"hidden": 1}), ("DayName", S, {"sortBy": "DayOfWeekNo"}), ("IsWeekend", B, {}), ("IsBusinessDay", B, {}),
             ("IsPublicHoliday", B, {}), ("IsAfterDataAsOf", B, {}), ("MonthOffset", I, {})])

TABLES["DimClient"] = dict(
    description="Client dimension (grain: ClientID).",
    m="""
let
    Source = stg_Clients,
    AddTierSort = Table.AddColumn(Source, "TierSort", each if [ServiceTier] = "Platinum" then 1 else if [ServiceTier] = "Gold" then 2 else if [ServiceTier] = "Silver" then 3 else 9, Int64.Type)
in
    AddTierSort
""",
    columns=[("ClientID", S, {}), ("ClientName", S, {}), ("Region", S, {}), ("Country", S, {}), ("ServiceTier", S, {"sortBy": "TierSort"}),
             ("AccountManagerID", S, {}), ("ClientStatus", S, {}), ("TierSort", I, {"hidden": 1})])

TABLES["DimEmployee"] = dict(
    description="Engineer dimension (grain: EmployeeID) incl. an 'UNASSIGNED' member. CurrentTeam is an attribute only (historical teams live in DimEmployeeTeamHistory / FactWorkforce) to avoid ambiguous filter paths.",
    m="""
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
""",
    columns=[("EmployeeID", S, {}), ("EmployeeName", S, {}), ("CurrentTeamID", S, {}), ("CurrentTeamName", S, {}), ("Role", S, {}),
             ("Location", S, {}), ("HireDate", DT, {"fmt": "yyyy-mm-dd"}), ("EmploymentStatus", S, {}), ("SkillLevel", I, {}), ("TenureMonths", I, {})])

TABLES["DimEmployeeTeamHistory"] = dict(
    description="SCD Type-2 style history of engineer-to-team assignments derived from monthly WorkforceAllocation (grain: AssignmentKey = one continuous stint in a team).",
    m="""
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
""",
    columns=[("AssignmentKey", I, {}), ("EmployeeID", S, {"hidden": 1}), ("TeamID", S, {"hidden": 1}), ("ValidFrom", DT, {"fmt": "yyyy-mm-dd"}),
             ("ValidTo", DT, {"fmt": "yyyy-mm-dd"}), ("MonthsInTeam", I, {}), ("IsCurrent", B, {}), ("IsFirstAssignment", B, {})])

TABLES["DimTeam"] = dict(
    description="Assignment group / team dimension (grain: TeamID) incl. an 'UNASSIGNED' member.",
    m="""
let
    Source = stg_Teams,
    Unassigned = Table.FromRecords({[TeamID = "UNASSIGNED", TeamName = "Unassigned", SupportTier = "N/A", Region = "Unassigned", ManagerID = null]}),
    Combined = Table.Combine({Source, Unassigned}),
    Final = Table.TransformColumnTypes(Combined, {{"TeamID", type text}, {"TeamName", type text}, {"SupportTier", type text}, {"Region", type text}, {"ManagerID", type text}})
in
    Final
""",
    columns=[("TeamID", S, {}), ("TeamName", S, {}), ("SupportTier", S, {}), ("Region", S, {"hidden": 1}), ("ManagerID", S, {})])

TABLES["DimRegion"] = dict(
    description="Conformed operations region (grain: Region). Filters teams and cost centres so cost vs budget compares like-for-like.",
    m="""
let
    Regions = List.Sort(List.Distinct(List.RemoveNulls(List.Combine({stg_Teams[Region], stg_CostCentres[Region], stg_Clients[Region], {"Unassigned"}})))),
    T = Table.FromList(Regions, Splitter.SplitByNothing(), {"Region"}),
    Typed = Table.TransformColumnTypes(T, {{"Region", type text}})
in
    Typed
""",
    columns=[("Region", S, {})])

TABLES["DimService"] = dict(
    description="Business service dimension (grain: ServiceID).",
    m="""
let
    Source = stg_Services
in
    Source
""",
    columns=[("ServiceID", S, {}), ("ServiceName", S, {}), ("ServiceCategory", S, {}), ("Criticality", S, {}),
             ("HostingModel", S, {}), ("ServiceStatus", S, {})])

TABLES["DimPriority"] = dict(
    description="Incident priority dimension (grain: Priority).",
    m="""
let
    Source = Raw_Priorities,
    Cleaned = fnCleanText(Source, {"Priority", "PriorityLabel"}),
    Typed = Table.TransformColumnTypes(Cleaned, {{"PrioritySort", Int64.Type}, {"DefaultTargetHours", type number}}),
    Deduped = fnRemoveDuplicateKeys(Typed, {"Priority"}, null)
in
    Deduped
""",
    columns=[("Priority", S, {"sortBy": "PrioritySort"}), ("PrioritySort", I, {"hidden": 1}), ("DefaultTargetHours", D, {}),
             ("PriorityLabel", S, {"sortBy": "PrioritySort"})])

TABLES["DimCostCentre"] = dict(
    description="Cost centre dimension (grain: CostCentreID) with USD budget.",
    m="""
let
    Source = stg_CostCentres,
    Final = Table.SelectColumns(Source, {"CostCentreID", "CostCentreName", "Region", "Currency", "MonthlyBudget", "RateToUSD", "MonthlyBudgetUSD"})
in
    Final
""",
    columns=[("CostCentreID", S, {}), ("CostCentreName", S, {}), ("Region", S, {"hidden": 1}), ("Currency", S, {}),
             ("MonthlyBudget", D, {"fmt": "#,0"}), ("RateToUSD", D, {}), ("MonthlyBudgetUSD", D, {"fmt": "$#,0"})])

TABLES["SecurityUserRegion"] = dict(
    description="RLS mapping of user principal name to region. Replace the sample addresses with real users.",
    hidden=True,
    m="""
let
    Source = #table(type table [UserPrincipalName = text, Region = text], {
        {"europe.manager@example.com", "Europe"},
        {"namerica.manager@example.com", "North America"},
        {"apac.manager@example.com", "APAC"},
        {"mideast.manager@example.com", "Middle East"}})
in
    Source
""",
    columns=[("UserPrincipalName", S, {}), ("Region", S, {})])

TABLES["DataQualityChecks"] = dict(
    description="Rule-based data-quality checks evaluated on every refresh.",
    m="""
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
""",
    columns=[("TableName", S, {}), ("RuleName", S, {}), ("FailedRows", I, {}), ("Action", S, {}), ("Severity", S, {}), ("Status", S, {})])

TABLES["DataQualityProfile"] = dict(
    description="Row/key/null profile of key tables before (Raw) and after (Clean) transformation.",
    m="""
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
""",
    columns=[("TableName", S, {}), ("Stage", S, {}), ("RowCount", I, {}), ("DuplicateKeyRows", I, {}), ("NullKeyRows", I, {}),
             ("NullCells", I, {}), ("ColumnCount", I, {})])

# ---------------------------------------------------------------- relationships (from many -> to one)
RELATIONSHIPS = [
    ("FactIncident", "OpenedDate", "DimDate", "Date", True),
    ("FactIncident", "ResolvedDate", "DimDate", "Date", False),
    ("FactIncident", "ClientID", "DimClient", "ClientID", True),
    ("FactIncident", "ServiceID", "DimService", "ServiceID", True),
    ("FactIncident", "Priority", "DimPriority", "Priority", True),
    ("FactIncident", "AssignmentGroupID", "DimTeam", "TeamID", True),
    ("FactIncident", "AssignedToEmployeeID", "DimEmployee", "EmployeeID", True),
    ("FactSLA", "StartDate", "DimDate", "Date", True),
    ("FactSLA", "ClientID", "DimClient", "ClientID", True),
    ("FactSLA", "ServiceID", "DimService", "ServiceID", True),
    ("FactSLA", "Priority", "DimPriority", "Priority", True),
    ("FactSLA", "TeamID", "DimTeam", "TeamID", True),
    ("FactSLA", "EmployeeID", "DimEmployee", "EmployeeID", True),
    ("FactIncidentEvent", "EventDate", "DimDate", "Date", True),
    ("FactIncidentEvent", "ChangedByEmployeeID", "DimEmployee", "EmployeeID", True),
    ("FactChange", "CreatedDate", "DimDate", "Date", True),
    ("FactChange", "PlannedDate", "DimDate", "Date", False),
    ("FactChange", "ClientID", "DimClient", "ClientID", True),
    ("FactChange", "ServiceID", "DimService", "ServiceID", True),
    ("FactChange", "AssignmentGroupID", "DimTeam", "TeamID", True),
    ("FactServiceRequest", "CreatedDate", "DimDate", "Date", True),
    ("FactServiceRequest", "CompletedDate", "DimDate", "Date", False),
    ("FactServiceRequest", "ClientID", "DimClient", "ClientID", True),
    ("FactServiceRequest", "ServiceID", "DimService", "ServiceID", True),
    ("FactServiceRequest", "AssignmentGroupID", "DimTeam", "TeamID", True),
    ("FactServiceRequest", "AssignedToEmployeeID", "DimEmployee", "EmployeeID", True),
    ("FactWorkItem", "CreatedDate", "DimDate", "Date", True),
    ("FactWorkItem", "ClientID", "DimClient", "ClientID", True),
    ("FactWorkItem", "ServiceID", "DimService", "ServiceID", True),
    ("FactWorkItem", "TeamID", "DimTeam", "TeamID", True),
    ("FactBacklog", "SnapshotDate", "DimDate", "Date", True),
    ("FactBacklog", "ClientID", "DimClient", "ClientID", True),
    ("FactBacklog", "AssignmentGroupID", "DimTeam", "TeamID", True),
    ("FactWorkforce", "MonthStart", "DimDate", "Date", True),
    ("FactWorkforce", "EmployeeID", "DimEmployee", "EmployeeID", True),
    ("FactWorkforce", "TeamID", "DimTeam", "TeamID", True),
    ("FactBudget", "MonthStart", "DimDate", "Date", True),
    ("FactBudget", "CostCentreID", "DimCostCentre", "CostCentreID", True),
    ("DimTeam", "Region", "DimRegion", "Region", True),
    ("DimCostCentre", "Region", "DimRegion", "Region", True),
    ("DimEmployeeTeamHistory", "EmployeeID", "DimEmployee", "EmployeeID", True),
    ("DimEmployeeTeamHistory", "TeamID", "DimTeam", "TeamID", True),
]

# ---------------------------------------------------------------- measures
# (folder, name, dax, format)
AS_OF = "MIN ( MAX ( DimDate[Date] ), [Data As Of Date] )"
MEASURES = [
# 0 Utility
("0. Utility", "Data As Of Date", "CALCULATE ( MAX ( FactIncident[OpenedDate] ), REMOVEFILTERS () )", "dd mmm yyyy"),
("0. Utility", "Data As Of Label", '"Data as of " & FORMAT ( [Data As Of Date], "dd mmm yyyy" )', None),
("0. Utility", "SLA Target %", "0.95", "0.0%"),
("0. Utility", "Gauge Max", "1", "0%"),
# 1 Incidents
("1. Incidents", "Total Incidents", "COUNTROWS ( FactIncident )", "#,0"),
("1. Incidents", "Resolved Incidents", "CALCULATE ( COUNTROWS ( FactIncident ), USERELATIONSHIP ( FactIncident[ResolvedDate], DimDate[Date] ) )", "#,0"),
("1. Incidents", "Incidents Resolved (Opened Cohort)", "CALCULATE ( [Total Incidents], FactIncident[IsResolved] = TRUE () )", "#,0"),
("1. Incidents", "Resolution Rate %", "DIVIDE ( [Incidents Resolved (Opened Cohort)], [Total Incidents] )", "0.0%"),
("1. Incidents", "Open Incidents", "CALCULATE ( [Total Incidents], FactIncident[IsBacklog] = TRUE () )", "#,0"),
("1. Incidents", "P1 Incidents", "CALCULATE ( [Total Incidents], DimPriority[PrioritySort] = 1 )", "#,0"),
("1. Incidents", "P1/P2 Incidents", "CALCULATE ( [Total Incidents], DimPriority[PrioritySort] <= 2 )", "#,0"),
("1. Incidents", "Critical Incident %", "DIVIDE ( [P1/P2 Incidents], [Total Incidents] )", "0.0%"),
("1. Incidents", "VIP Incidents", "CALCULATE ( [Total Incidents], FactIncident[IsVIP] = TRUE () )", "#,0"),
("1. Incidents", "Unassigned Incidents", 'CALCULATE ( [Total Incidents], FactIncident[AssignedToEmployeeID] = "UNASSIGNED" )', "#,0"),
("1. Incidents", "Avg Resolution Hours", "AVERAGE ( FactIncident[ResolutionHours] )", "#,0.0"),
("1. Incidents", "Median Resolution Hours", "MEDIAN ( FactIncident[ResolutionHours] )", "#,0.0"),
("1. Incidents", "Avg Reassignments", "AVERAGE ( FactIncident[ReassignmentCount] )", "0.00"),
("1. Incidents", "Avg Daily Incidents", "DIVIDE ( [Total Incidents], DISTINCTCOUNT ( FactIncident[OpenedDate] ) )", "#,0.0"),
# 2 SLA
("2. SLA", "SLA Measured", "COUNTROWS ( FactSLA )", "#,0"),
("2. SLA", "SLA Breaches", "CALCULATE ( COUNTROWS ( FactSLA ), FactSLA[IsBreached] = TRUE () )", "#,0"),
("2. SLA", "SLA Met", "VAR Measured = [SLA Measured]\nRETURN IF ( NOT ISBLANK ( Measured ), Measured - [SLA Breaches] )", "#,0"),
("2. SLA", "SLA Compliance %", "DIVIDE ( [SLA Met], [SLA Measured] )", "0.0%"),
("2. SLA", "SLA Breach %", "DIVIDE ( [SLA Breaches], [SLA Measured] )", "0.0%"),
("2. SLA", "Response SLA Compliance %", 'CALCULATE ( [SLA Compliance %], FactSLA[SLAType] = "Response" )', "0.0%"),
("2. SLA", "Resolution SLA Compliance %", 'CALCULATE ( [SLA Compliance %], FactSLA[SLAType] = "Resolution" )', "0.0%"),
("2. SLA", "Contract SLA Breaches", 'CALCULATE ( COUNTROWS ( FactSLA ), FactSLA[ContractOutcome] = "Breached" )', "#,0"),
("2. SLA", "Contract SLA Compliance %", 'DIVIDE (\n    CALCULATE ( COUNTROWS ( FactSLA ), FactSLA[ContractOutcome] = "Met" ),\n    CALCULATE ( COUNTROWS ( FactSLA ), FactSLA[ContractOutcome] <> "No Contract" )\n)', "0.0%"),
("2. SLA", "SLA Gap to Target (pts)", "VAR Compliance = [SLA Compliance %]\nRETURN IF ( NOT ISBLANK ( Compliance ), Compliance - [SLA Target %] )", "+0.0%;-0.0%;0.0%"),
("2. SLA", "SLA At-Risk", "CALCULATE ( COUNTROWS ( FactSLA ), FactSLA[IsAtRisk] = TRUE () )", "#,0"),
("2. SLA", "Avg SLA Consumption %", "DIVIDE ( SUM ( FactSLA[EffectiveElapsedHours] ), SUM ( FactSLA[TargetHours] ) )", "0.0%"),
("2. SLA", "SLA Status Colour", 'VAR Compliance = [SLA Compliance %]\nVAR Target = [SLA Target %]\nRETURN\n    SWITCH (\n        TRUE (),\n        ISBLANK ( Compliance ), BLANK (),\n        Compliance >= Target, "#1B7F3B",\n        Compliance >= Target - 0.10, "#B7791F",\n        "#B42318"\n    )', None),
# 3 Backlog
("3. Backlog & Ageing", "Backlog As Of Date", f"VAR AsOf = {AS_OF}\nRETURN\n    CALCULATE (\n        COUNTROWS ( FactIncident ),\n        REMOVEFILTERS ( DimDate ),\n        FILTER (\n            ALL ( FactIncident[OpenedDate], FactIncident[ResolvedDate] ),\n            FactIncident[OpenedDate] <= AsOf\n                && ( ISBLANK ( FactIncident[ResolvedDate] ) || FactIncident[ResolvedDate] > AsOf )\n        )\n    )", "#,0"),
("3. Backlog & Ageing", "Avg Backlog Age (Days)", "CALCULATE ( AVERAGE ( FactIncident[AgeDays] ), FactIncident[IsBacklog] = TRUE () )", "#,0.0"),
("3. Backlog & Ageing", "Backlog > 30 Days", "CALCULATE ( [Open Incidents], FactIncident[AgeDays] > 30 )", "#,0"),
("3. Backlog & Ageing", "Backlog > 30 Days %", "DIVIDE ( [Backlog > 30 Days], [Open Incidents] )", "0.0%"),
("3. Backlog & Ageing", "Oldest Open Incident (Days)", "CALCULATE ( MAX ( FactIncident[AgeDays] ), FactIncident[IsBacklog] = TRUE () )", "#,0"),
("3. Backlog & Ageing", "Snapshot Closing Backlog", "VAR LastSnap = CALCULATE ( MAX ( FactBacklog[SnapshotDate] ) )\nRETURN CALCULATE ( SUM ( FactBacklog[ClosingBacklog] ), DimDate[Date] = LastSnap )", "#,0"),
("3. Backlog & Ageing", "Snapshot Opening Backlog", "VAR FirstSnap = CALCULATE ( MIN ( FactBacklog[SnapshotDate] ) )\nRETURN CALCULATE ( SUM ( FactBacklog[OpeningBacklog] ), DimDate[Date] = FirstSnap )", "#,0"),
("3. Backlog & Ageing", "Snapshot P1/P2 Backlog", "VAR LastSnap = CALCULATE ( MAX ( FactBacklog[SnapshotDate] ) )\nRETURN CALCULATE ( SUM ( FactBacklog[P1P2Backlog] ), DimDate[Date] = LastSnap )", "#,0"),
("3. Backlog & Ageing", "Snapshot Backlog > 30 Days", "VAR LastSnap = CALCULATE ( MAX ( FactBacklog[SnapshotDate] ) )\nRETURN CALCULATE ( SUM ( FactBacklog[Over30Days] ), DimDate[Date] = LastSnap )", "#,0"),
("3. Backlog & Ageing", "Snapshot Opened", "SUM ( FactBacklog[OpenedIncidents] )", "#,0"),
("3. Backlog & Ageing", "Snapshot Resolved", "SUM ( FactBacklog[ResolvedIncidents] )", "#,0"),
("3. Backlog & Ageing", "Net Backlog Change", "[Snapshot Opened] - [Snapshot Resolved]", "+#,0;-#,0;0"),
("3. Backlog & Ageing", "Backlog Burn Rate", "DIVIDE ( [Snapshot Resolved], [Snapshot Opened] )", "0.00"),
# 4 Reopened
("4. Reopened", "Reopened Incidents", "CALCULATE ( [Total Incidents], FactIncident[IsReopened] = TRUE () )", "#,0"),
("4. Reopened", "Reopen Rate %", "DIVIDE ( [Reopened Incidents], [Incidents Resolved (Opened Cohort)] )", "0.0%"),
("4. Reopened", "Reopened P1/P2", "CALCULATE ( [Reopened Incidents], DimPriority[PrioritySort] <= 2 )", "#,0"),
("4. Reopened", "Reopen Rate MoM (pts)", "VAR Curr = [Reopen Rate %]\nVAR Prev = CALCULATE ( [Reopen Rate %], DATEADD ( DimDate[Date], -1, MONTH ) )\nRETURN IF ( NOT ISBLANK ( Curr ) && NOT ISBLANK ( Prev ), Curr - Prev )", "+0.0%;-0.0%;0.0%"),
# 5 Engineer productivity
("5. Engineer Productivity", "Active Engineers", 'CALCULATE ( DISTINCTCOUNT ( FactIncident[AssignedToEmployeeID] ), FactIncident[AssignedToEmployeeID] <> "UNASSIGNED" )', "#,0"),
("5. Engineer Productivity", "Incidents per Engineer", "DIVIDE ( [Total Incidents], [Active Engineers] )", "#,0.0"),
("5. Engineer Productivity", "Resolved per Engineer", "DIVIDE ( [Incidents Resolved (Opened Cohort)], [Active Engineers] )", "#,0.0"),
("5. Engineer Productivity", "Engineer Productivity Score", "VAR Volume = [Resolved per Engineer]\nVAR Benchmark = CALCULATE ( [Resolved per Engineer], ALLSELECTED ( DimEmployee ) )\nVAR Quality = [SLA Compliance %]\nRETURN IF ( NOT ISBLANK ( Volume ), 100 * ( 0.5 * MIN ( DIVIDE ( Volume, Benchmark ), 2 ) / 2 + 0.5 * Quality ) )", "0.0"),
("5. Engineer Productivity", "Engineer Rank (Resolved)", "IF (\n    ISINSCOPE ( DimEmployee[EmployeeName] ),\n    RANKX ( ALLSELECTED ( DimEmployee[EmployeeName] ), [Incidents Resolved (Opened Cohort)], , DESC, DENSE )\n)", "0"),
("5. Engineer Productivity", "Engineer Rank in Team", "IF (\n    ISINSCOPE ( DimEmployee[EmployeeName] ),\n    VAR Team = SELECTEDVALUE ( DimEmployee[CurrentTeamID] )\n    RETURN\n        RANKX (\n            CALCULATETABLE ( VALUES ( DimEmployee[EmployeeName] ), ALLSELECTED ( DimEmployee ), DimEmployee[CurrentTeamID] = Team ),\n            [Incidents Resolved (Opened Cohort)], , DESC, DENSE\n        )\n)", "0"),
("5. Engineer Productivity", "Top 10 Engineers Resolved", "CALCULATE (\n    [Incidents Resolved (Opened Cohort)],\n    TOPN ( 10, ALLSELECTED ( DimEmployee[EmployeeName] ), [Incidents Resolved (Opened Cohort)], DESC )\n)", "#,0"),
("5. Engineer Productivity", "Team Rank (SLA Compliance)", "IF (\n    ISINSCOPE ( DimTeam[TeamName] ),\n    RANKX ( ALLSELECTED ( DimTeam[TeamName] ), [SLA Compliance %], , DESC, DENSE )\n)", "0"),
("5. Engineer Productivity", "Reassignment Events", "CALCULATE ( COUNTROWS ( FactIncidentEvent ), FactIncidentEvent[IsReassignment] = TRUE () )", "#,0"),
# 6 Workforce
("6. Workforce", "Available Hours", "SUM ( FactWorkforce[AvailableHours] )", "#,0"),
("6. Workforce", "Allocated Hours", "SUM ( FactWorkforce[AllocatedHours] )", "#,0"),
("6. Workforce", "Overtime Hours", "SUM ( FactWorkforce[OvertimeHours] )", "#,0"),
("6. Workforce", "Utilisation %", "DIVIDE ( [Allocated Hours], [Available Hours] )", "0.0%"),
("6. Workforce", "Utilisation incl. Overtime %", "DIVIDE ( [Allocated Hours] + [Overtime Hours], [Available Hours] )", "0.0%"),
("6. Workforce", "Overtime %", "DIVIDE ( [Overtime Hours], [Allocated Hours] )", "0.0%"),
("6. Workforce", "Idle Capacity Hours", "[Available Hours] - [Allocated Hours]", "#,0"),
("6. Workforce", "Workforce Headcount", "DISTINCTCOUNT ( FactWorkforce[EmployeeID] )", "#,0"),
("6. Workforce", "Over-Utilised Engineers", "COUNTROWS ( FILTER ( VALUES ( FactWorkforce[EmployeeID] ), [Utilisation incl. Overtime %] > 1 ) )", "#,0"),
("6. Workforce", "Team Headcount (Historical)", "VAR MinDate = MIN ( DimDate[Date] )\nVAR MaxDate = MAX ( DimDate[Date] )\nRETURN\n    CALCULATE (\n        DISTINCTCOUNT ( DimEmployeeTeamHistory[EmployeeID] ),\n        DimEmployeeTeamHistory[ValidFrom] <= MaxDate,\n        DimEmployeeTeamHistory[ValidTo] >= MinDate\n    )", "#,0"),
("6. Workforce", "Team Transfers", "VAR MinDate = MIN ( DimDate[Date] )\nVAR MaxDate = MAX ( DimDate[Date] )\nRETURN\n    CALCULATE (\n        COUNTROWS ( DimEmployeeTeamHistory ),\n        DimEmployeeTeamHistory[IsFirstAssignment] = FALSE (),\n        DimEmployeeTeamHistory[ValidFrom] >= MinDate,\n        DimEmployeeTeamHistory[ValidFrom] <= MaxDate\n    )", "#,0"),
# 7 Client
("7. Client", "Active Clients", "DISTINCTCOUNT ( FactIncident[ClientID] )", "#,0"),
("7. Client", "Client Incident Share %", "DIVIDE ( [Total Incidents], CALCULATE ( [Total Incidents], ALL ( DimClient ) ) )", "0.0%"),
("7. Client", "Client Rank (SLA Breaches)", "IF (\n    ISINSCOPE ( DimClient[ClientName] ),\n    RANKX ( ALLSELECTED ( DimClient[ClientName] ), [SLA Breaches], , DESC, DENSE )\n)", "0"),
("7. Client", "Client Health Score", "VAR Compliance = [SLA Compliance %]\nVAR Reopen = [Reopen Rate %]\nVAR Aged = [Backlog > 30 Days %]\nRETURN\n    IF (\n        NOT ISBLANK ( Compliance ),\n        ROUND ( 100 * ( 0.5 * Compliance + 0.3 * ( 1 - Reopen ) + 0.2 * ( 1 - Aged ) ), 1 )\n    )", "0.0"),
("7. Client", "Avg Contract Target Hours", "AVERAGE ( FactSLA[ContractTargetHours] )", "#,0.0"),
("7. Client", "Service Requests", "COUNTROWS ( FactServiceRequest )", "#,0"),
("7. Client", "Avg Fulfilment Hours", "AVERAGE ( FactServiceRequest[FulfilmentHours] )", "#,0.0"),
("7. Client", "Total Changes", "COUNTROWS ( FactChange )", "#,0"),
("7. Client", "Change Success Rate %", 'DIVIDE (\n    CALCULATE ( [Total Changes], FactChange[Outcome] = "Successful" ),\n    CALCULATE ( [Total Changes], FactChange[Outcome] <> "Pending" )\n)', "0.0%"),
("7. Client", "Emergency Change %", 'DIVIDE ( CALCULATE ( [Total Changes], FactChange[ChangeType] = "Emergency" ), [Total Changes] )', "0.0%"),
("7. Client", "Total Work Items", "COUNTROWS ( FactWorkItem )", "#,0"),
# 8 Financial
("8. Financial", "Labour Cost (USD)", "SUM ( FactWorkforce[LabourCostUSD] )", "$#,0"),
("8. Financial", "Overtime Cost (USD)", "SUM ( FactWorkforce[OvertimeCostUSD] )", "$#,0"),
("8. Financial", "Overtime Cost %", "DIVIDE ( [Overtime Cost (USD)], [Labour Cost (USD)] )", "0.0%"),
("8. Financial", "Budget (USD)", "SUM ( FactBudget[BudgetUSD] )", "$#,0"),
("8. Financial", "Budget Variance (USD)", "[Budget (USD)] - [Labour Cost (USD)]", "$#,0;-$#,0"),
("8. Financial", "Budget Variance %", "DIVIDE ( [Budget Variance (USD)], [Budget (USD)] )", "0.0%"),
("8. Financial", "Budget Utilisation %", "DIVIDE ( [Labour Cost (USD)], [Budget (USD)] )", "0.0%"),
("8. Financial", "Cost per Incident (USD)", "DIVIDE ( [Labour Cost (USD)], [Total Incidents] )", "$#,0.00"),
("8. Financial", "Cost per Resolved Incident (USD)", "DIVIDE ( [Labour Cost (USD)], [Resolved Incidents] )", "$#,0.00"),
("8. Financial", "Client Allocated Cost (USD)", "VAR CostPerIncident = CALCULATE ( DIVIDE ( [Labour Cost (USD)], [Total Incidents] ), REMOVEFILTERS ( DimClient ) )\nRETURN CostPerIncident * [Total Incidents]", "$#,0"),
# 9 Time intelligence
("9. Time Intelligence", "Incidents PM", "CALCULATE ( [Total Incidents], DATEADD ( DimDate[Date], -1, MONTH ) )", "#,0"),
("9. Time Intelligence", "Incidents MoM %", "VAR Prev = [Incidents PM]\nRETURN DIVIDE ( [Total Incidents] - Prev, Prev )", "+0.0%;-0.0%;0.0%"),
("9. Time Intelligence", "Incidents PQ", "CALCULATE ( [Total Incidents], DATEADD ( DimDate[Date], -1, QUARTER ) )", "#,0"),
("9. Time Intelligence", "Incidents QoQ %", "VAR Prev = [Incidents PQ]\nRETURN DIVIDE ( [Total Incidents] - Prev, Prev )", "+0.0%;-0.0%;0.0%"),
("9. Time Intelligence", "Incidents PY", "CALCULATE ( [Total Incidents], SAMEPERIODLASTYEAR ( DimDate[Date] ) )", "#,0"),
("9. Time Intelligence", "Incidents YoY %", "VAR Prev = [Incidents PY]\nRETURN DIVIDE ( [Total Incidents] - Prev, Prev )", "+0.0%;-0.0%;0.0%"),
("9. Time Intelligence", "Incidents YTD", "TOTALYTD ( [Total Incidents], DimDate[Date] )", "#,0"),
("9. Time Intelligence", "SLA Compliance MoM (pts)", "VAR Curr = [SLA Compliance %]\nVAR Prev = CALCULATE ( [SLA Compliance %], DATEADD ( DimDate[Date], -1, MONTH ) )\nRETURN IF ( NOT ISBLANK ( Curr ) && NOT ISBLANK ( Prev ), Curr - Prev )", "+0.0%;-0.0%;0.0%"),
("9. Time Intelligence", "SLA Compliance YoY (pts)", "VAR Curr = [SLA Compliance %]\nVAR Prev = CALCULATE ( [SLA Compliance %], SAMEPERIODLASTYEAR ( DimDate[Date] ) )\nRETURN IF ( NOT ISBLANK ( Curr ) && NOT ISBLANK ( Prev ), Curr - Prev )", "+0.0%;-0.0%;0.0%"),
("9. Time Intelligence", "Labour Cost YoY %", "VAR Prev = CALCULATE ( [Labour Cost (USD)], SAMEPERIODLASTYEAR ( DimDate[Date] ) )\nRETURN DIVIDE ( [Labour Cost (USD)] - Prev, Prev )", "+0.0%;-0.0%;0.0%"),
("9. Time Intelligence", "Rolling 30D Incidents", f"VAR EndDate = {AS_OF}\nRETURN CALCULATE ( [Total Incidents], DATESINPERIOD ( DimDate[Date], EndDate, -30, DAY ) )", "#,0"),
("9. Time Intelligence", "Rolling 30D Prior Incidents", f"VAR EndDate = {AS_OF} - 30\nRETURN CALCULATE ( [Total Incidents], DATESINPERIOD ( DimDate[Date], EndDate, -30, DAY ) )", "#,0"),
("9. Time Intelligence", "Rolling 30D Incidents Change %", "DIVIDE ( [Rolling 30D Incidents] - [Rolling 30D Prior Incidents], [Rolling 30D Prior Incidents] )", "+0.0%;-0.0%;0.0%"),
("9. Time Intelligence", "Rolling 30D SLA Compliance %", f"VAR EndDate = {AS_OF}\nRETURN CALCULATE ( [SLA Compliance %], DATESINPERIOD ( DimDate[Date], EndDate, -30, DAY ) )", "0.0%"),
("9. Time Intelligence", "Rolling 30D Avg Resolution Hours", f"VAR EndDate = {AS_OF}\nRETURN CALCULATE ( [Avg Resolution Hours], DATESINPERIOD ( DimDate[Date], EndDate, -30, DAY ) )", "#,0.0"),
# 10 Dynamic
("10. Dynamic KPI", "Selected KPI", "SWITCH (\n    SELECTEDVALUE ( 'KPI Selector'[KPI Selector Order], 0 ),\n    0, [Total Incidents],\n    1, [SLA Compliance %],\n    2, [Open Incidents],\n    3, [Avg Resolution Hours],\n    4, [Reopen Rate %],\n    5, [Utilisation %],\n    6, [Labour Cost (USD)],\n    7, [Client Health Score]\n)", "FSD:SWITCH ( SELECTEDVALUE ( 'KPI Selector'[KPI Selector Order], 0 ), 1, \"0.0%\", 4, \"0.0%\", 5, \"0.0%\", 3, \"#,0.0\", 7, \"0.0\", 6, \"$#,0\", \"#,0\" )"),
("10. Dynamic KPI", "Selected KPI Name", "SELECTEDVALUE ( 'KPI Selector'[KPI Selector], \"Total Incidents\" )", None),
("10. Dynamic KPI", "Selected KPI Title", "[Selected KPI Name] & \" by month\"", None),
]

KPI_PARAM = [("Total Incidents", 0), ("SLA Compliance %", 1), ("Open Incidents", 2), ("Avg Resolution Hours", 3),
             ("Reopen Rate %", 4), ("Utilisation %", 5), ("Labour Cost (USD)", 6), ("Client Health Score", 7)]
DIM_PARAM = [("Client", "DimClient", "ClientName"), ("Team", "DimTeam", "TeamName"), ("Service Category", "DimService", "ServiceCategory"),
             ("Priority", "DimPriority", "Priority"), ("Incident Category", "FactIncident", "Category"), ("Channel", "FactIncident", "Channel")]

PCT = '"0.0%"'
CALC_ITEMS = [
    ("Current", "SELECTEDMEASURE ()", None),
    ("PM", "CALCULATE ( SELECTEDMEASURE (), DATEADD ( DimDate[Date], -1, MONTH ) )", None),
    ("MoM Change","VAR Curr = SELECTEDMEASURE ()\nVAR Prev = CALCULATE ( SELECTEDMEASURE (), DATEADD ( DimDate[Date], -1, MONTH ) )\nRETURN IF ( NOT ISBLANK ( Curr ) && NOT ISBLANK ( Prev ), Curr - Prev )", None),
    ("MoM %", "VAR Curr = SELECTEDMEASURE ()\nVAR Prev = CALCULATE ( SELECTEDMEASURE (), DATEADD ( DimDate[Date], -1, MONTH ) )\nRETURN DIVIDE ( Curr - Prev, Prev )", PCT),
    ("PQ", "CALCULATE ( SELECTEDMEASURE (), DATEADD ( DimDate[Date], -1, QUARTER ) )", None),
    ("QoQ %", "VAR Curr = SELECTEDMEASURE ()\nVAR Prev = CALCULATE ( SELECTEDMEASURE (), DATEADD ( DimDate[Date], -1, QUARTER ) )\nRETURN DIVIDE ( Curr - Prev, Prev )", PCT),
    ("PY", "CALCULATE ( SELECTEDMEASURE (), SAMEPERIODLASTYEAR ( DimDate[Date] ) )", None),
    ("YoY %", "VAR Curr = SELECTEDMEASURE ()\nVAR Prev = CALCULATE ( SELECTEDMEASURE (), SAMEPERIODLASTYEAR ( DimDate[Date] ) )\nRETURN DIVIDE ( Curr - Prev, Prev )", PCT),
    ("YTD", "CALCULATE ( SELECTEDMEASURE (), DATESYTD ( DimDate[Date] ) )", None),
    ("Rolling 30D", "CALCULATE ( SELECTEDMEASURE (), DATESINPERIOD ( DimDate[Date], MAX ( DimDate[Date] ), -30, DAY ) )", None),
]

UPN_FILTER = "CALCULATETABLE ( VALUES ( SecurityUserRegion[Region] ), SecurityUserRegion[UserPrincipalName] = USERPRINCIPALNAME () )"
ROLES = [
    ("Executive - All Data", "Full access to every row.", []),
    ("Client Region Manager", "Dynamic: sees only clients in the region mapped to their login in SecurityUserRegion.",
     [("DimClient", f"[Region] IN {UPN_FILTER}"), ("SecurityUserRegion", "[UserPrincipalName] = USERPRINCIPALNAME ()")]),
    ("Operations Region Manager", "Dynamic: sees only teams and cost centres in the region mapped to their login.",
     [("DimRegion", f"[Region] IN {UPN_FILTER}"), ("SecurityUserRegion", "[UserPrincipalName] = USERPRINCIPALNAME ()")]),
    ("Test - Europe Clients", "Static test role for 'View as' validation.", [("DimClient", '[Region] = "Europe"')]),
    ("Test - APAC Operations", "Static test role for 'View as' validation.", [("DimRegion", '[Region] = "APAC"')]),
]
