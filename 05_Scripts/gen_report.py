import os, sys, json, shutil
OUT = sys.argv[1]
PROJ = "ITOC_Command_Center"
LP = "\\\\?\\"
RPT = os.path.join(OUT, f"{PROJ}.Report")
DEF = os.path.join(RPT, "definition")
SCH = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition"

def write(path, obj):
    path = LP + os.path.abspath(path)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(obj if isinstance(obj, str) else json.dumps(obj, indent=2, ensure_ascii=False))

if os.path.exists(RPT):
    shutil.rmtree(LP + os.path.abspath(RPT))

# ---------------------------------------------------------------- helpers
def lit(v):
    return {"expr": {"Literal": {"Value": v}}}
def s(v): return lit("'" + v.replace("'", "''") + "'")
def b(v): return lit("true" if v else "false")
def n(v): return lit(f"{v}D")
def color(hexv): return {"solid": {"color": s(hexv)}}

M_ = "_Measures"
def M(prop, ent=M_): return ("m", ent, prop)
def C(ent, prop): return ("c", ent, prop)

def field(f):
    kind, ent, prop = f
    key = "Measure" if kind == "m" else "Column"
    return {key: {"Expression": {"SourceRef": {"Entity": ent}}, "Property": prop}}

def proj(f):
    return {"field": field(f), "queryRef": f"{f[1]}.{f[2]}", "nativeQueryRef": f[2]}

THEME = {"name": "CY24SU10",
         "dataColors": ["#1F4E79", "#2E86AB", "#F18F01", "#C73E1D", "#3B8B5A", "#7A5195", "#5C6B73", "#E9C46A", "#264653", "#A23B72"],
         "background": "#FFFFFF", "foreground": "#1F2933", "tableAccent": "#1F4E79", "good": "#1B7F3B", "neutral": "#B7791F", "bad": "#B42318",
         "textClasses": {"title": {"fontFace": "Segoe UI Semibold", "fontSize": 12, "color": "#1F2933"},
                         "label": {"fontFace": "Segoe UI", "fontSize": 10, "color": "#3E4C59"},
                         "callout": {"fontFace": "Segoe UI Semibold", "fontSize": 24, "color": "#1F4E79"}}}

class Page:
    def __init__(self, name, display, drill_field=None):
        self.name, self.display, self.visuals, self.drill = name, display, [], drill_field
        self.z = 0

    def add(self, vname, vtype, x, y, w, h, roles=None, title=None, objects=None, vco=None, sort=None, hidden=False,
            filters=None, how=None):
        self.z += 1
        visual = {"visualType": vtype}
        if roles:
            visual["query"] = {"queryState": {r: {"projections": [proj(f) for f in fs]} for r, fs in roles.items()}}
            if sort:
                f, d = sort
                visual["query"]["sortDefinition"] = {"sort": [{"field": field(f), "direction": d}], "isDefaultSort": False}
        if objects:
            visual["objects"] = objects
        v = dict(vco or {})
        if title:
            v["title"] = [{"properties": {"show": b(True), "text": s(title)}}]
        if v:
            visual["visualContainerObjects"] = v
        if vtype not in ("textbox", "actionButton", "slicer"):
            visual["drillFilterOtherVisuals"] = True
        cont = {"$schema": f"{SCH}/visualContainer/1.0.0/schema.json", "name": vname,
                "position": {"x": x, "y": y, "z": self.z * 1000, "width": w, "height": h, "tabOrder": self.z * 1000},
                "visual": visual}
        if how: cont["howCreated"] = how
        if hidden: cont["isHidden"] = True
        if filters: cont["filterConfig"] = {"filters": filters}
        self.visuals.append(cont)
        return cont

    # convenience builders
    def text(self, vname, x, y, w, h, txt, size=18, bold=True, colour="#1F2933"):
        style = {"fontSize": f"{size}pt", "color": colour}
        if bold: style["fontWeight"] = "bold"
        self.add(vname, "textbox", x, y, w, h, objects={"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": txt, "textStyle": style}]}]}}]})

    def card(self, vname, x, y, w, h, measure):
        self.add(vname, "card", x, y, w, h, roles={"Values": [M(measure)]},
                 objects={"labels": [{"properties": {"fontSize": n(20), "color": color("#1F4E79")}}],
                          "categoryLabels": [{"properties": {"show": b(True), "fontSize": n(9)}}]},
                 vco={"background": [{"properties": {"show": b(True), "color": color("#FFFFFF")}}],
                      "border": [{"properties": {"show": b(True), "color": color("#D9E2EC"), "radius": n(6)}}]})

    def slicer(self, vname, x, y, w, h, col, title, mode="Dropdown"):
        self.add(vname, "slicer", x, y, w, h, roles={"Values": [col]}, title=title,
                 objects={"data": [{"properties": {"mode": s(mode)}}],
                          "header": [{"properties": {"show": b(False)}}]})

    def button(self, vname, x, y, w, h, label, link_type, target=None, fill="#1F4E79", fontc="#FFFFFF"):
        link = {"show": b(True), "type": s(link_type)}
        if link_type == "PageNavigation": link["navigationSection"] = s(target)
        if link_type == "Bookmark": link["bookmark"] = s(target)
        self.add(vname, "actionButton", x, y, w, h, how="InsertVisualButton",
                 objects={"icon": [{"properties": {"shapeType": s("blank")}, "selector": {"id": "default"}}],
                          "text": [{"properties": {"show": b(True), "text": s(label), "fontColor": color(fontc), "fontSize": n(10)}, "selector": {"id": "default"}}],
                          "fill": [{"properties": {"show": b(True), "fillColor": color(fill), "transparency": n(0)}, "selector": {"id": "default"}}]},
                 vco={"visualLink": [{"properties": link}]})

PAGES = [("p1_exec", "Executive Command Center"), ("p2_sla", "Incident & SLA Intelligence"),
         ("p3_workforce", "Workforce & Productivity"), ("p4_client", "Client & Financial Performance")]
YM = C("DimDate", "YearMonth")
YM_SORT = (YM, "Ascending")
CARD_X = [16 + i * 209 for i in range(6)]
CW = 201

def header(p, title, page_slicer=None):
    p.text("hdr_title", 16, 6, 330, 44, title, size=18)
    for i, (pid, label) in enumerate(PAGES):
        active = pid == p.name
        p.button(f"nav_{i}", 560 + i * 176, 12, 168, 32, label.split(" &")[0].replace(" Command Center", "").replace(" Performance", ""),
                 "PageNavigation", pid, fill="#1F4E79" if active else "#E4EBF2", fontc="#FFFFFF" if active else "#1F4E79")
    p.slicer("slc_date", 16, 58, 300, 58, C("DimDate", "Date"), "Date range", mode="Between")
    p.slicer("slc_region", 324, 58, 220, 58, C("DimRegion", "Region"), "Ops region")
    p.slicer("slc_client", 552, 58, 220, 58, C("DimClient", "ClientName"), "Client")
    p.slicer("slc_priority", 780, 58, 220, 58, C("DimPriority", "Priority"), "Priority")
    if page_slicer:
        col, t = page_slicer
        p.slicer("slc_page", 1008, 58, 256, 58, col, t)

def cards(p, measures):
    for i, m in enumerate(measures):
        p.card(f"card_{i+1}", CARD_X[i], 124, CW, 92, m)

R1, R1H, R2, R2H = 224, 236, 468, 244
pages = []

# ---------------------------------------------------------------- Page 1
p = Page("p1_exec", "Executive Command Center")
header(p, "Executive Command Center", (C("KPI Selector", "KPI Selector"), "KPI (dynamic chart)"))
cards(p, ["Total Incidents", "Open Incidents", "SLA Compliance %", "Avg Resolution Hours", "Reopen Rate %", "Labour Cost (USD)"])
p.add("v_trend", "lineChart", 16, R1, 620, R1H, roles={"Category": [YM], "Y": [M("Total Incidents"), M("Resolved Incidents")]},
      title="Incidents opened vs resolved", sort=YM_SORT)
p.add("v_gauge", "gauge", 644, R1, 300, R1H, roles={"Y": [M("SLA Compliance %")], "MaxValue": [M("Gauge Max")], "TargetValue": [M("SLA Target %")]},
      title="SLA compliance vs 95% target")
p.add("v_prio", "donutChart", 952, R1, 312, R1H, roles={"Category": [C("DimPriority", "Priority")], "Y": [M("Total Incidents")]},
      title="Incidents by priority")
p.add("v_client_sla", "clusteredBarChart", 16, R2, 410, R2H, roles={"Category": [C("DimClient", "ClientName")], "Y": [M("SLA Compliance %")]},
      title="SLA compliance by client", sort=(M("SLA Compliance %"), "Ascending"))
p.add("v_backlog", "lineChart", 434, R2, 410, R2H, roles={"Category": [YM], "Y": [M("Snapshot Closing Backlog"), M("Snapshot P1/P2 Backlog")]},
      title="Backlog trend (month-end snapshot)", sort=YM_SORT)
p.add("v_dynamic", "clusteredColumnChart", 852, R2, 412, R2H, roles={"Category": [YM], "Y": [M("Selected KPI")]},
      title="Selected KPI by month (use KPI slicer)", sort=YM_SORT)
pages.append(p)

# ---------------------------------------------------------------- Page 2
p = Page("p2_sla", "Incident & SLA Intelligence")
header(p, "Incident & SLA Intelligence", (C("FactSLA", "SLAType"), "SLA type"))
p.button("bm_btn_chart", 356, 14, 96, 28, "Trend view", "Bookmark", "bm_trend")
p.button("bm_btn_table", 456, 14, 96, 28, "Detail view", "Bookmark", "bm_detail", fill="#E4EBF2", fontc="#1F4E79")
cards(p, ["SLA Breaches", "SLA Breach %", "Response SLA Compliance %", "Resolution SLA Compliance %", "Contract SLA Compliance %", "SLA At-Risk"])
p.add("v_sla_combo", "lineClusteredColumnComboChart", 16, R1, 620, R1H,
      roles={"Category": [YM], "Y": [M("SLA Breaches")], "Y2": [M("SLA Compliance %")]}, title="SLA breaches vs compliance", sort=YM_SORT)
p.add("v_sla_table", "tableEx", 16, R1, 620, R1H,
      roles={"Values": [C("DimService", "ServiceName"), M("SLA Breaches"), M("SLA Breach %"), M("Avg Resolution Hours"), M("Open Incidents")]},
      title="Services by SLA breaches (detail view)", sort=(M("SLA Breaches"), "Descending"), hidden=True)
p.add("v_sla_matrix", "pivotTable", 644, R1, 620, R1H,
      roles={"Rows": [C("DimPriority", "Priority")], "Columns": [C("FactSLA", "SLAType")], "Values": [M("SLA Compliance %"), M("SLA Breaches")]},
      title="SLA compliance by priority and SLA type")
p.add("v_ageing", "clusteredColumnChart", 16, R2, 410, R2H, roles={"Category": [C("FactIncident", "AgeBucket")], "Y": [M("Open Incidents")]},
      title="Open backlog ageing", sort=(C("FactIncident", "AgeBucket"), "Ascending"))
p.add("v_category", "clusteredBarChart", 434, R2, 410, R2H, roles={"Category": [C("FactIncident", "Category")], "Y": [M("Total Incidents")],
      "Tooltips": [M("Avg Resolution Hours")]}, title="Incidents by category", sort=(M("Total Incidents"), "Descending"))
ti_filter = {"name": "f_ti_items", "field": field(C("Time Intelligence", "Time Calculation")), "type": "Categorical",
             "filter": {"Version": 2, "From": [{"Name": "t", "Entity": "Time Intelligence", "Type": 0}],
                        "Where": [{"Condition": {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "t"}}, "Property": "Time Calculation"}}],
                                                         "Values": [[{"Literal": {"Value": f"'{v}'"}}] for v in ["Current", "PM", "MoM %", "PY", "YoY %"]]}}}]}}
p.add("v_ti_matrix", "pivotTable", 852, R2, 412, R2H,
      roles={"Rows": [C("DimPriority", "Priority")], "Columns": [C("Time Intelligence", "Time Calculation")], "Values": [M("Total Incidents")]},
      title="Incidents: MoM / YoY (calculation group)", filters=[ti_filter])
pages.append(p)

# ---------------------------------------------------------------- Page 3
p = Page("p3_workforce", "Workforce & Productivity")
header(p, "Workforce & Productivity", (C("Dimension Selector", "Dimension Selector"), "Workload by (field parameter)"))
cards(p, ["Active Engineers", "Incidents per Engineer", "Resolved per Engineer", "Utilisation %", "Overtime Hours", "Over-Utilised Engineers"])
p.add("v_engineers", "tableEx", 16, R1, 740, R1H,
      roles={"Values": [C("DimEmployee", "EmployeeName"), C("DimEmployee", "CurrentTeamName"), C("DimEmployee", "Role"),
                        M("Incidents Resolved (Opened Cohort)"), M("SLA Compliance %"), M("Avg Resolution Hours"),
                        M("Engineer Productivity Score"), M("Engineer Rank (Resolved)"), M("Engineer Rank in Team")]},
      title="Engineer leaderboard (right-click > Drill through for detail)", sort=(M("Incidents Resolved (Opened Cohort)"), "Descending"))
p.add("v_util", "lineChart", 764, R1, 500, R1H, roles={"Category": [YM], "Y": [M("Utilisation %"), M("Overtime %")]},
      title="Utilisation and overtime trend", sort=YM_SORT)
p.add("v_fieldparam", "clusteredColumnChart", 16, R2, 410, R2H,
      roles={"Category": [C("Dimension Selector", "Dimension Selector")], "Y": [M("Total Incidents")]},
      title="Workload by selected dimension", sort=(M("Total Incidents"), "Descending"))
p.add("v_teams", "clusteredBarChart", 434, R2, 410, R2H, roles={"Category": [C("DimTeam", "TeamName")], "Y": [M("Total Incidents")]},
      title="Team workload (incidents)", sort=(M("Total Incidents"), "Descending"))
p.add("v_team_matrix", "pivotTable", 852, R2, 412, R2H,
      roles={"Rows": [C("DimTeam", "TeamName")], "Values": [M("Team Headcount (Historical)"), M("Utilisation %"), M("SLA Compliance %"), M("Team Rank (SLA Compliance)")]},
      title="Team scorecard (historical headcount)")
pages.append(p)

# ---------------------------------------------------------------- Page 4
p = Page("p4_client", "Client & Financial Performance")
header(p, "Client & Financial Performance", (C("DimClient", "ServiceTier"), "Service tier"))
cards(p, ["Active Clients", "Labour Cost (USD)", "Budget (USD)", "Budget Variance (USD)", "Cost per Incident (USD)", "Change Success Rate %"])
p.add("v_clients", "tableEx", 16, R1, 740, R1H,
      roles={"Values": [C("DimClient", "ClientName"), C("DimClient", "ServiceTier"), M("Total Incidents"), M("SLA Compliance %"),
                        M("Contract SLA Compliance %"), M("Reopen Rate %"), M("Client Health Score"), M("Client Rank (SLA Breaches)"),
                        M("Client Allocated Cost (USD)")]},
      title="Client scorecard (right-click > Drill through for detail)", sort=(M("Client Health Score"), "Descending"))
p.add("v_cost_budget", "lineClusteredColumnComboChart", 764, R1, 500, R1H,
      roles={"Category": [YM], "Y": [M("Labour Cost (USD)")], "Y2": [M("Budget (USD)")]}, title="Labour cost vs budget", sort=YM_SORT)
p.add("v_region_cost", "clusteredColumnChart", 16, R2, 410, R2H,
      roles={"Category": [C("DimRegion", "Region")], "Y": [M("Labour Cost (USD)"), M("Budget (USD)")]}, title="Cost vs budget by region")
p.add("v_contract", "pivotTable", 434, R2, 410, R2H,
      roles={"Rows": [C("DimClient", "ClientName")], "Columns": [C("DimPriority", "Priority")], "Values": [M("Contract SLA Compliance %")]},
      title="Contract SLA compliance by client and priority")
p.add("v_changes", "donutChart", 852, R2, 412, R2H, roles={"Category": [C("FactChange", "Outcome")], "Y": [M("Total Changes")]},
      title="Change outcomes")
pages.append(p)

# ---------------------------------------------------------------- Drill-through pages
def drill_page(pid, display, ent, col, cardlist, matrix_rows):
    p = Page(pid, display, drill_field=C(ent, col))
    p.text("hdr_title", 16, 6, 700, 44, display, size=18)
    p.button("btn_back", 1136, 12, 128, 32, "< Back", "Back")
    for i, m in enumerate(cardlist):
        p.card(f"card_{i+1}", CARD_X[i], 124, CW, 92, m)
    p.add("v_trend", "lineChart", 16, 224, 620, 488, roles={"Category": [YM], "Y": [M("Total Incidents"), M("Resolved Incidents")]},
          title="Incident trend", sort=YM_SORT)
    p.add("v_matrix", "pivotTable", 644, 224, 620, 488,
          roles={"Rows": [matrix_rows], "Columns": [C("FactSLA", "SLAType")], "Values": [M("SLA Compliance %"), M("SLA Breaches"), M("Avg SLA Consumption %")]},
          title="SLA detail")
    return p

pages.append(drill_page("p5_engineer", "Engineer Detail (drill-through)", "DimEmployee", "EmployeeName",
                        ["Incidents Resolved (Opened Cohort)", "SLA Compliance %", "Avg Resolution Hours", "Reopen Rate %", "Utilisation %", "Labour Cost (USD)"],
                        C("DimPriority", "Priority")))
pages.append(drill_page("p6_client", "Client Detail (drill-through)", "DimClient", "ClientName",
                        ["Total Incidents", "SLA Compliance %", "Contract SLA Compliance %", "Open Incidents", "Client Health Score", "Client Allocated Cost (USD)"],
                        C("DimService", "ServiceCategory")))

# ---------------------------------------------------------------- write report
write(os.path.join(RPT, "definition.pbir"), {
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/1.0.0/schema.json",
    "version": "4.0", "datasetReference": {"byPath": {"path": f"../{PROJ}.SemanticModel"}}})
write(os.path.join(RPT, ".platform"), {
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
    "metadata": {"type": "Report", "displayName": PROJ}, "config": {"version": "2.0", "logicalId": "8a3c6f1e-5b7d-4e2a-9c10-2f4d6b8e0a13"}})
write(os.path.join(RPT, "StaticResources", "SharedResources", "BaseThemes", "CY24SU10.json"), THEME)
write(os.path.join(DEF, "version.json"), {"$schema": f"{SCH}/versionMetadata/1.0.0/schema.json", "version": "2.0.0"})
write(os.path.join(DEF, "report.json"), {
    "$schema": f"{SCH}/report/1.0.0/schema.json",
    "themeCollection": {"baseTheme": {"name": "CY24SU10", "reportVersionAtImport": "5.59", "type": "SharedResources"}},
    "layoutOptimization": "None",
    "resourcePackages": [{"name": "SharedResources", "type": "SharedResources",
                          "items": [{"name": "CY24SU10", "path": "BaseThemes/CY24SU10.json", "type": "BaseTheme"}]}],
    "settings": {"useStylableVisualContainerHeader": True, "defaultDrillFilterOtherVisuals": True, "allowChangeFilterTypes": True,
                 "useEnhancedTooltips": True}})
write(os.path.join(DEF, "pages", "pages.json"), {"$schema": f"{SCH}/pagesMetadata/1.0.0/schema.json",
                                                "pageOrder": [p.name for p in pages], "activePageName": pages[0].name})
for p in pages:
    page = {"$schema": f"{SCH}/page/1.0.0/schema.json", "name": p.name, "displayName": p.display, "displayOption": "FitToPage",
            "height": 720, "width": 1280,
            "objects": {"background": [{"properties": {"color": color("#F3F6F9"), "transparency": n(0)}}]}}
    if p.drill:
        fname = f"dt_{p.name}"
        page["filterConfig"] = {"filters": [{"name": fname, "field": field(p.drill), "type": "Categorical", "howCreated": "Drillthrough"}]}
        page["pageBinding"] = {"name": f"pb_{p.name}", "type": "Drillthrough",
                               "parameters": [{"name": f"param_{p.name}", "boundFilter": fname, "fieldExpr": field(p.drill)}]}
        page["visibility"] = "HiddenInViewMode"
    write(os.path.join(DEF, "pages", p.name, "page.json"), page)
    for v in p.visuals:
        write(os.path.join(DEF, "pages", p.name, "visuals", v["name"], "visual.json"), v)

# ---------------------------------------------------------------- bookmarks (page 2: trend vs detail view)
def bookmark(name, display, show, hide):
    vcs = {v: {"singleVisual": {"visualType": t}} for v, t in show}
    vcs.update({v: {"singleVisual": {"visualType": t, "display": {"mode": "hidden"}}} for v, t in hide})
    return {"$schema": f"{SCH}/bookmark/1.0.0/schema.json", "displayName": display, "name": name,
            "options": {"targetVisualNames": [v for v, _ in show + hide], "suppressData": True, "suppressActiveSection": True},
            "explorationState": {"version": "1.3", "activeSection": "p2_sla", "sections": {"p2_sla": {"visualContainers": vcs}}}}
combo = ("v_sla_combo", "lineClusteredColumnComboChart"); tbl = ("v_sla_table", "tableEx")
write(os.path.join(DEF, "bookmarks", "bookmarks.json"), {"$schema": f"{SCH}/bookmarksMetadata/1.0.0/schema.json",
                                                        "items": [{"name": "bm_trend"}, {"name": "bm_detail"}]})
write(os.path.join(DEF, "bookmarks", "bm_trend.bookmark.json"), bookmark("bm_trend", "SLA - Trend view", [combo], [tbl]))
write(os.path.join(DEF, "bookmarks", "bm_detail.bookmark.json"), bookmark("bm_detail", "SLA - Detail view", [tbl], [combo]))

print("pages:", len(pages), "visuals:", sum(len(p.visuals) for p in pages))
