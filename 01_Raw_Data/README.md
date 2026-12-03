# Raw data (not included in the repository)

Put the three source workbooks in this folder before refreshing the report:

| File | Contents |
|---|---|
| `ITOC_01_Operational_Data.xlsx` | Incidents, incident history, SLA transactions, change requests, service requests, backlog snapshots |
| `ITOC_02_Reference_Data.xlsx` | Clients, employees, team assignments, services, priorities, regions, cost centres, contracts |
| `ITOC_03_Historical_Operations.xlsx` | Workforce and capacity history, budgets |

The model reads them from the `DataFolder` parameter, which defaults to `C:\ITOC\01_Raw_Data\`.
If you clone the repository somewhere else, change it under *Transform data → Manage Parameters*.
