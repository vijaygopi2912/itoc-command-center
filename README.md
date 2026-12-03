# ITOC Command Center: Power BI project

Everything for this project lives in this one folder.

| Folder | Contents |
|---|---|
| `01_Raw_Data\` | The three source workbooks (Operational, Reference, Historical). The model reads them from here. **The workbooks are not in the GitHub repository**; see `01_Raw_Data/README.md`. |
| `02_PowerBI_Project\` | The Power BI project. **Open `ITOC_Command_Center.pbip`.** It needs its two sub-folders (`.Report` and `.SemanticModel`) beside it. |
| `03_Documentation\` | Technical documentation: ETL, data model, measures, security, incremental refresh, testing. |
| `04_Performance\` | DAX Studio benchmark and validation queries. |
| `05_Scripts\` | Python scripts used to build and style the project. `restyle.py` redraws the KPI tiles after cards are moved. Close Desktop first. |

## Quick start
1. Open `02_PowerBI_Project\ITOC_Command_Center.pbip` in Power BI Desktop.
2. Click **Refresh**. Data loads from `C:\ITOC\01_Raw_Data\`.

## If the folder moves
Open *Transform data → Manage Parameters* and set `DataFolder` to the new `01_Raw_Data\` path, with a trailing `\`. Then refresh.
After a move, check *right-click FactIncident → Incremental refresh*. Desktop can drop the policy when it re-validates the parameters. If it's off, turn it back on: archive 5 years, refresh 3 months, then save.
Scripts in `05_Scripts\` also assume `C:\ITOC`. Update the `R = ...` line at the top of each script if you relocate.

## Notes
- The files in `02_PowerBI_Project\` were last saved by Power BI Desktop and are the master copy. The generator scripts (`gen_*.py`) built the first version and are kept for reference only. Re-running them would overwrite later fixes.
- To share as a single file: open the `.pbip`, then *File → Save as → .pbix*.
