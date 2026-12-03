"""Patch 2: 'No data' instead of (Blank) on KPI cards, and slicers synced across pages.

- For every measure used on a KPI card, adds a hidden wrapper measure
  'Card - <name>' = COALESCE([<name>], 0) whose dynamic format string shows
  "No data" when the base measure is blank (otherwise the base format).
  Matrices/charts keep using the original measures, so no zero-rows appear.
- Points each card at its wrapper (displayName keeps the original label).
- Puts Date / Ops region / Client / Priority slicers on the four main pages
  into sync groups so a selection follows the user from page to page.
Re-runnable.
"""
import json, glob, os, re, uuid

R = "C:/ITOC/02_PowerBI_Project"
PAGES = f"{R}/ITOC_Command_Center.Report/definition/pages"
MT = f"{R}/ITOC_Command_Center.SemanticModel/definition/tables/_Measures.tmdl"
PREFIX = "Card - "
SYNC = {"slc_date", "slc_region", "slc_client", "slc_priority"}

def load(p): return json.load(open(p, encoding="utf-8"))
def save(p, d): open(p, "w", encoding="utf-8", newline="\n").write(json.dumps(d, indent=2, ensure_ascii=False))

src = open(MT, encoding="utf-8").read()

def measure_block(name):
    q = "'" + name.replace("'", "''") + "'" if not re.fullmatch(r"[A-Za-z_]\w*", name) else name
    m = re.search(r"^\tmeasure " + re.escape(q) + r" =.*?(?=^\t(?:measure|column|partition) )", src, re.S | re.M)
    return m.group(0) if m else None

cards, needed = [], {}
for f in glob.glob(f"{PAGES}/*/visuals/*/visual.json"):
    v = load(f)
    if v["visual"]["visualType"] != "card" or v["name"] == "sel_name":
        continue
    pr = v["visual"]["query"]["queryState"]["Values"]["projections"][0]
    base = pr.get("displayName") or pr["field"]["Measure"]["Property"]
    if base.startswith(PREFIX):
        base = base[len(PREFIX):]
    cards.append((f, v, pr, base))
    needed[base] = None

add, skipped = [], []
for base in needed:
    if f"measure '{PREFIX}{base}'" in src:
        continue
    blk = measure_block(base)
    if blk is None or "formatStringDefinition" in blk:
        skipped.append(base); continue
    fm = re.search(r"^\t\tformatString: (.+)$", blk, re.M)
    fmt = fm.group(1).strip() if fm else "General"
    ref = "[" + base.replace("]", "]]") + "]"
    fsd = 'IF ( ISBLANK ( ' + ref + ' ), """No data""", "' + fmt.replace('"', '""') + '" )'
    add.append(f"\tmeasure '{PREFIX}{base}' = COALESCE ( {ref}, 0 )\n"
               f"\t\tisHidden\n\t\tdisplayFolder: 98 Card display\n\t\tlineageTag: {uuid.uuid4()}\n\n"
               f"\t\tformatStringDefinition =\n\t\t\t\t{fsd}\n\n")
if add:
    i = src.index("\tcolumn Dummy")
    src = src[:i] + "".join(add) + src[i:]
    open(MT, "w", encoding="utf-8", newline="\n").write(src)

n = 0
for f, v, pr, base in cards:
    if base in skipped:
        continue
    w = PREFIX + base
    pr["field"]["Measure"]["Property"] = w
    pr["queryRef"] = f"_Measures.{w}"
    pr["nativeQueryRef"] = w
    pr["displayName"] = base
    save(f, v); n += 1

s = 0
for pg in ("p1_exec", "p2_sla", "p3_workforce", "p4_client"):
    for name in SYNC:
        f = f"{PAGES}/{pg}/visuals/{name}/visual.json"
        if not os.path.exists(f):
            continue
        v = load(f)
        v["visual"]["syncGroup"] = {"groupName": name.replace("slc_", "sync_"), "fieldChanges": True, "filterChanges": True}
        save(f, v); s += 1

print(f"wrappers added: {len(add)}, cards repointed: {n}, skipped (dynamic format): {skipped}, slicers synced: {s}")
