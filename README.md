# ITOC Command Center: Power BI

An enterprise **IT Operations Command Center** built end to end in Power BI. It covers incidents, SLAs, backlog, workforce productivity and client financials, all in a dark "command-center" design.

![Executive Command Center](03_Documentation/screenshots/01_executive.jpg)

## Highlights

| Area | What's inside |
|---|---|
| **Power Query (ETL)** | Imports from 3 workbooks, then cleans, dedupes, standardises keys, merges and appends. Reusable M functions (`fnLoadSheet`, `fnStandardiseKey`, `fnRemoveDuplicateKeys`, ...). Data-quality check and profile tables. |
| **Data model** | Star schema in TMDL: 9 fact tables, 9 dimensions, SCD2 team-assignment history, a business-calendar date table with role-playing dates (opened / resolved), 42 relationships with no ambiguous paths. |
| **DAX** | 130+ measures: incident volume, SLA response / resolution / contract compliance, backlog and ageing, reopen rate, productivity, utilisation, overtime, labour cost vs budget, MoM / QoQ / YoY, rolling 30-day, a dynamic KPI and rankings. |
| **Report** | 4 pages plus 2 drill-through pages, bookmarks (trend / detail toggle), field parameters, a calculation group for time intelligence, synced slicers, "No data" KPI cards. |
| **Security & scale** | Row-level security (5 roles, including dynamic `USERPRINCIPALNAME()` roles) and incremental refresh (archive 5 years, refresh 3 months). |
| **Design** | Custom "ITOC Midnight" theme: gradient KPI tiles, glass panels, vivid data palette, highlighted navigation. |
| **Quality** | Technical documentation, test checklist, DAX Studio benchmark queries. |

## Screenshots

| Incident & SLA Intelligence | Workforce & Productivity |
|---|---|
| ![Incident & SLA](03_Documentation/screenshots/02_incident_sla.jpg) | ![Workforce](03_Documentation/screenshots/03_workforce.jpg) |

**Client & Financial Performance**

![Client & Financial](03_Documentation/screenshots/04_client_financial.jpg)

## Repository layout

| Folder | Contents |
|---|---|
| `01_Raw_Data/` | Where the three source workbooks go. **The data is not in this repository**; see [`01_Raw_Data/README.md`](01_Raw_Data/README.md). |
| `02_PowerBI_Project/` | The Power BI project (PBIP). **Open `ITOC_Command_Center.pbip`.** It needs its `.Report` and `.SemanticModel` folders beside it. |
| `03_Documentation/` | [Technical documentation](03_Documentation/ITOC_Technical_Documentation.md): ETL, data model, measures, security, incremental refresh, testing. Also holds the screenshots. |
| `04_Performance/` | DAX Studio benchmark and validation queries. |
| `05_Scripts/` | Python scripts used to build and style the project. `restyle.py` redraws the KPI tiles after cards are moved (close Desktop first). |

## Quick start
1. Requires Power BI Desktop (December 2024 or later, for PBIR / TMDL support).
2. Put the three workbooks in `01_Raw_Data/`.
3. Open `02_PowerBI_Project/ITOC_Command_Center.pbip`. If the repository isn't at `C:\ITOC`, set the `DataFolder` parameter under *Transform data → Manage Parameters*, with a trailing `\`.
4. Click **Refresh**.

## Notes
- After moving the folder, check *right-click FactIncident → Incremental refresh*. Desktop can drop the policy when it re-validates parameters. If it's off, turn it back on (archive 5 years, refresh 3 months) and save.
- Scripts in `05_Scripts/` assume `C:\ITOC`. Update the `R = ...` line at the top of each script if you relocate.
- The files in `02_PowerBI_Project/` were last saved by Power BI Desktop and are the master copy. The `gen_*.py` scripts built the first version and are kept for reference; re-running them would overwrite later fixes.
- To share as a single file: open the `.pbip`, then *File → Save as → .pbix*.
