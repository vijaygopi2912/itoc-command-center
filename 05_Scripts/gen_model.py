import os, sys, json, uuid, re, shutil
sys.path.insert(0, os.path.dirname(__file__))
from model_defs import *

OUT = sys.argv[1]
PROJ = "ITOC_Command_Center"
SM = os.path.join(OUT, f"{PROJ}.SemanticModel")
DEF = os.path.join(SM, "definition")
NS = uuid.UUID("6f1c2b9e-3c1d-4a8b-9a51-0c2d7e1f4a10")
T = "\t"
LP = "\\\\?\\"

def tag(*parts):
    return str(uuid.uuid5(NS, "|".join(parts)))

def q(name):
    return name if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", name) else "'" + name.replace("'", "''") + "'"

def block(text, depth):
    lines = text.strip("\n").split("\n")
    return "\n".join((T * depth + l) if l.strip() else "" for l in lines)

def write(path, content):
    path = LP + os.path.abspath(path)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(content)

if os.path.exists(SM):
    shutil.rmtree(LP + os.path.abspath(SM))

# ---------- project scaffolding
write(os.path.join(OUT, f"{PROJ}.pbip"), json.dumps({
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
    "version": "1.0",
    "artifacts": [{"report": {"path": f"{PROJ}.Report"}}],
    "settings": {"enableAutoRecovery": True}}, indent=2))
write(os.path.join(SM, "definition.pbism"), json.dumps({
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json",
    "version": "4.0", "settings": {}}, indent=2))
write(os.path.join(SM, ".platform"), json.dumps({
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
    "metadata": {"type": "SemanticModel", "displayName": PROJ},
    "config": {"version": "2.0", "logicalId": tag("sm-logical")}}, indent=2))

write(os.path.join(DEF, "database.tmdl"), "database\n\tcompatibilityLevel: 1601\n\n")

all_tables = list(TABLES.keys()) + ["_Measures", "Time Intelligence", "KPI Selector", "Dimension Selector"]
model = ["model Model", "\tculture: en-US", "\tdefaultPowerBIDataSourceVersion: powerBI_V3", "\tdiscourageImplicitMeasures",
         "\tsourceQueryCulture: en-US", "\tdataAccessOptions", "\t\tlegacyRedirects", "\t\treturnErrorValuesAsNull", "",
         "\tannotation __PBI_TimeIntelligenceEnabled = 0", ""]
for t in all_tables:
    model.append(f"ref table {q(t)}")
model.append("")
write(os.path.join(DEF, "model.tmdl"), "\n".join(model) + "\n")

# ---------- expressions: parameters, functions, staging
ex = []
for name, expr, rtype, desc in PARAMETERS:
    ex.append(f"/// {desc}\nexpression {q(name)} = {expr}\n\tlineageTag: {tag('expr', name)}\n\n\tannotation PBI_ResultType = {rtype}\n")
for name, body in FUNCTIONS.items():
    ex.append(f"expression {q(name)} =\n{block(body, 2)}\n\tlineageTag: {tag('expr', name)}\n\n\tannotation PBI_ResultType = Function\n")
for name, wb, sheet in RAW_SHEETS:
    body = f'let\n    Source = fnLoadSheet("{wb}", "{sheet}")\nin\n    Source'
    ex.append(f"expression {q(name)} =\n{block(body, 2)}\n\tlineageTag: {tag('expr', name)}\n\n\tannotation PBI_ResultType = Table\n")
for name, body in STAGING.items():
    ex.append(f"expression {q(name)} =\n{block(body, 2)}\n\tlineageTag: {tag('expr', name)}\n\n\tannotation PBI_ResultType = Table\n")
write(os.path.join(DEF, "expressions.tmdl"), "\n".join(ex))

# ---------- tables
def column_tmdl(tname, c):
    name, dt, p = c
    out = [f"\tcolumn {q(name)}", f"\t\tdataType: {dt}"]
    if p.get("fmt"): out.append(f"\t\tformatString: {p['fmt']}")
    if p.get("hidden"): out.append("\t\tisHidden")
    if p.get("key"): out.append("\t\tisKey")
    out += [f"\t\tlineageTag: {tag('col', tname, name)}", "\t\tsummarizeBy: none", f"\t\tsourceColumn: {name}"]
    if p.get("sortBy"): out.append(f"\t\tsortByColumn: {q(p['sortBy'])}")
    out += ["", "\t\tannotation SummarizationSetBy = Automatic", ""]
    return "\n".join(out)

for tname, t in TABLES.items():
    out = [f"/// {t['description']}", f"table {q(tname)}"]
    if t.get("hidden"): out.append("\tisHidden")
    if t.get("date_table"): out.append("\tdataCategory: Time")
    out += [f"\tlineageTag: {tag('table', tname)}", ""]
    for c in t["columns"]:
        out.append(column_tmdl(tname, c))
    if t.get("refresh_policy"):
        out += ["\trefreshPolicy", "\t\tpolicyType: basic", "\t\trollingWindowGranularity: year", "\t\trollingWindowPeriods: 5",
                "\t\tincrementalGranularity: month", "\t\tincrementalPeriods: 3", "\t\tsourceExpression =", block(t["m"], 4), ""]
    out += [f"\tpartition {q(tname)} = m", "\t\tmode: import", "\t\tsource =", block(t["m"], 4), "",
            "\tannotation PBI_ResultType = Table", ""]
    if t.get("date_table"):
        pass
    write(os.path.join(DEF, "tables", f"{tname}.tmdl"), "\n".join(out))

# ---------- measures table
out = ["/// Home table for all measures.", "table _Measures", f"\tlineageTag: {tag('table', '_Measures')}", ""]
for folder, name, dax, fmt in MEASURES:
    if "\n" in dax:
        out.append(f"\tmeasure {q(name)} =\n{block(dax, 3)}")
    else:
        out.append(f"\tmeasure {q(name)} = {dax}")
    if fmt and not fmt.startswith("FSD:"):
        out.append(f"\t\tformatString: {fmt}")
    out += [f"\t\tdisplayFolder: {folder}", f"\t\tlineageTag: {tag('measure', name)}"]
    if fmt and fmt.startswith("FSD:"):
        out += ["", "\t\tformatStringDefinition =", block(fmt[4:], 4)]
    out.append("")
out += ["\tcolumn Dummy", "\t\tdataType: string", "\t\tisHidden", f"\t\tlineageTag: {tag('col', '_Measures', 'Dummy')}",
        "\t\tsummarizeBy: none", "\t\tsourceColumn: Dummy", "",
        "\tpartition _Measures = m", "\t\tmode: import", "\t\tsource =",
        block('let\n    Source = #table(type table [Dummy = text], {})\nin\n    Source', 4), "",
        "\tannotation PBI_ResultType = Table", ""]
write(os.path.join(DEF, "tables", "_Measures.tmdl"), "\n".join(out))

# ---------- calculation group
out = ["/// Calculation group: applies MoM / QoQ / YoY / YTD / rolling logic to any measure.", "table 'Time Intelligence'",
       f"\tlineageTag: {tag('table', 'TI')}", "", "\tcalculationGroup", "\t\tprecedence: 1", ""]
for i, (name, dax, fsd) in enumerate(CALC_ITEMS):
    if "\n" in dax:
        out.append(f"\t\tcalculationItem {q(name)} =\n{block(dax, 4)}")
    else:
        out.append(f"\t\tcalculationItem {q(name)} = {dax}")
    out.append(f"\t\t\tordinal: {i}")
    if fsd:
        out += ["", "\t\t\tformatStringDefinition =", block(fsd, 5)]
    out.append("")
out += ["\tcolumn 'Time Calculation'", "\t\tdataType: string", f"\t\tlineageTag: {tag('col', 'TI', 'name')}", "\t\tsummarizeBy: none",
        "\t\tsourceColumn: Name", "\t\tsortByColumn: Ordinal", "", "\t\tannotation SummarizationSetBy = Automatic", "",
        "\tcolumn Ordinal", "\t\tdataType: int64", "\t\tformatString: 0", "\t\tisHidden", f"\t\tlineageTag: {tag('col', 'TI', 'ord')}",
        "\t\tsummarizeBy: sum", "\t\tsourceColumn: Ordinal", "", "\t\tannotation SummarizationSetBy = Automatic", "",
        "\tpartition 'Time Intelligence' = calculationGroup", ""]
write(os.path.join(DEF, "tables", "Time Intelligence.tmdl"), "\n".join(out))

# ---------- field parameters
def field_param(tname, rows):
    out = [f"/// Field parameter", f"table {q(tname)}", f"\tlineageTag: {tag('table', tname)}", "",
           f"\tcolumn {q(tname)}", "\t\tdataType: string", f"\t\tlineageTag: {tag('col', tname, 'v1')}", "\t\tsummarizeBy: none",
           "\t\tsourceColumn: [Value1]", f"\t\tsortByColumn: {q(tname + ' Order')}", "", "\t\trelatedColumnDetails",
           f"\t\t\tgroupByColumn: {q(tname + ' Fields')}", "", "\t\tannotation SummarizationSetBy = Automatic", "",
           f"\tcolumn {q(tname + ' Fields')}", "\t\tdataType: string", "\t\tisHidden", f"\t\tlineageTag: {tag('col', tname, 'v2')}",
           "\t\tsummarizeBy: none", "\t\tsourceColumn: [Value2]", f"\t\tsortByColumn: {q(tname + ' Order')}", "",
           "\t\textendedProperty ParameterMetadata =", block('{\n  "version": 3,\n  "kind": 2\n}', 4), "",
           "\t\tannotation SummarizationSetBy = Automatic", "",
           f"\tcolumn {q(tname + ' Order')}", "\t\tdataType: int64", "\t\tformatString: 0", "\t\tisHidden",
           f"\t\tlineageTag: {tag('col', tname, 'v3')}", "\t\tsummarizeBy: sum", "\t\tsourceColumn: [Value3]", "",
           "\t\tannotation SummarizationSetBy = Automatic", "",
           f"\tpartition {q(tname)} = calculated", "\t\tmode: import", "\t\tsource =", block("{\n" + ",\n".join(rows) + "\n}", 4), ""]
    write(os.path.join(DEF, "tables", f"{tname}.tmdl"), "\n".join(out))

field_param("KPI Selector", [f'    ("{n}", NAMEOF(\'_Measures\'[{n}]), {o})' for n, o in KPI_PARAM])
field_param("Dimension Selector", [f'    ("{n}", NAMEOF(\'{t}\'[{c}]), {i})' for i, (n, t, c) in enumerate(DIM_PARAM)])

# ---------- relationships
out = []
for ft, fc, tt, tc, active in RELATIONSHIPS:
    out.append(f"relationship {tag('rel', ft, fc, tt, tc)}")
    if not active:
        out.append("\tisActive: false")
    out += [f"\tfromColumn: {q(ft)}.{q(fc)}", f"\ttoColumn: {q(tt)}.{q(tc)}", ""]
write(os.path.join(DEF, "relationships.tmdl"), "\n".join(out))

# ---------- roles
for name, desc, perms in ROLES:
    out = [f"/// {desc}", f"role {q(name)}", "\tmodelPermission: read", ""]
    for tbl, expr in perms:
        out += [f"\ttablePermission {q(tbl)} = {expr}", ""]
    write(os.path.join(DEF, "roles", f"{name}.tmdl"), "\n".join(out))

print("tables:", len(all_tables), "measures:", len(MEASURES), "relationships:", len(RELATIONSHIPS), "roles:", len(ROLES))
