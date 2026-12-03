import json, os, glob, re
R = "C:/ITOC/02_PowerBI_Project"
RPT = f"{R}/ITOC_Command_Center.Report/definition"
SM = f"{R}/ITOC_Command_Center.SemanticModel/definition"

def lit(v): return {"expr": {"Literal": {"Value": v}}}
def col(e, p): return {"Column": {"Expression": {"SourceRef": {"Entity": e}}, "Property": p}}
def load(p): return json.load(open(p, encoding="utf-8"))
def save(p, d): open(p, "w", encoding="utf-8", newline="\n").write(json.dumps(d, indent=2, ensure_ascii=False))

# 1. Resolved Incidents: exclude unresolved rows (they map to the blank date member)
p = f"{SM}/tables/_Measures.tmdl"
s = open(p, encoding="utf-8").read()
old = "measure 'Resolved Incidents' = CALCULATE ( COUNTROWS ( FactIncident ), USERELATIONSHIP ( FactIncident[ResolvedDate], DimDate[Date] ) )"
new = "measure 'Resolved Incidents' = CALCULATE ( COUNTROWS ( FactIncident ), USERELATIONSHIP ( FactIncident[ResolvedDate], DimDate[Date] ), NOT ISBLANK ( FactIncident[ResolvedDate] ) )"
assert old in s; s = s.replace(old, new)
open(p, "w", encoding="utf-8", newline="\n").write(s)

# 2. Report-level filter: hide dates after the data as-of date
p = f"{RPT}/report.json"; d = load(p)
d["filterConfig"] = {"filters": [{
    "name": "f_report_asof", "field": col("DimDate", "IsAfterDataAsOf"), "type": "Categorical",
    "filter": {"Version": 2, "From": [{"Name": "d", "Entity": "DimDate", "Type": 0}],
               "Where": [{"Condition": {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "d"}}, "Property": "IsAfterDataAsOf"}}],
                                               "Values": [[{"Literal": {"Value": "false"}}]]}}}]},
    "isHiddenInViewMode": True}]}
save(p, d)

# 3. Buttons: 'show' as a state-less entry, values under the default state selector
n = 0
for vp in glob.glob(f"{RPT}/pages/*/visuals/*/visual.json"):
    v = load(vp)
    if v["visual"].get("visualType") != "actionButton": continue
    o = v["visual"]["objects"]
    for key in ("text", "fill"):
        entries = o.get(key, [])
        if not entries or len(entries) > 1: continue
        props = dict(entries[0]["properties"])
        show = props.pop("show", lit("true"))
        o[key] = [{"properties": {"show": show}}, {"properties": props, "selector": {"id": "default"}}]
    save(vp, v); n += 1
print("buttons patched:", n)

# 4. Time-intelligence matrix: months on rows so PM / PY are meaningful
vp = f"{RPT}/pages/p2_sla/visuals/v_ti_matrix/visual.json"; v = load(vp)
v["visual"]["query"]["queryState"]["Rows"] = {"projections": [{"field": col("DimDate", "YearMonth"), "queryRef": "DimDate.YearMonth", "nativeQueryRef": "YearMonth", "active": True}]}
v["visual"]["query"]["sortDefinition"] = {"sort": [{"field": col("DimDate", "YearMonth"), "direction": "Descending"}], "isDefaultSort": False}
v["visual"]["visualContainerObjects"]["title"][0]["properties"]["text"] = lit("'Incidents by month: MoM / YoY (calculation group)'")
save(vp, v)

# 5. Engineer leaderboard: exclude the Unassigned member
vp = f"{RPT}/pages/p3_workforce/visuals/v_engineers/visual.json"; v = load(vp)
v["filterConfig"] = {"filters": [{
    "name": "f_no_unassigned", "field": col("DimEmployee", "EmployeeID"), "type": "Categorical",
    "filter": {"Version": 2, "From": [{"Name": "e", "Entity": "DimEmployee", "Type": 0}],
               "Where": [{"Condition": {"Not": {"Expression": {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "e"}}, "Property": "EmployeeID"}}],
                                                                       "Values": [[{"Literal": {"Value": "'UNASSIGNED'"}}]]}}}}}]}}]}
save(vp, v)
print("patched")
