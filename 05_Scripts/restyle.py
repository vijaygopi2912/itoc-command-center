"""ITOC Midnight: dark command-center styling for the PBIR report.

- Writes a custom theme (StaticResources/RegisteredResources/ITOC_Midnight.json)
- Renders one background PNG per page (glow canvas, header bar, slicer rail,
  gradient KPI tiles placed exactly behind the card visuals)
- Restyles header text, KPI cards, navigation / bookmark buttons
Re-runnable: it rebuilds everything from the current visual positions.
"""
import json, glob, os, math
import numpy as np
from PIL import Image, ImageDraw, ImageFilter

R = "C:/ITOC/02_PowerBI_Project/ITOC_Command_Center.Report"
DEF = f"{R}/definition"
RES = f"{R}/StaticResources/RegisteredResources"
os.makedirs(RES, exist_ok=True)
THEME = "ITOC_Midnight.json"

def load(p): return json.load(open(p, encoding="utf-8"))
def save(p, d): open(p, "w", encoding="utf-8", newline="\n").write(json.dumps(d, indent=2, ensure_ascii=False))
def lit(v): return {"expr": {"Literal": {"Value": v}}}
def col(h): return {"solid": {"color": lit(f"'{h}'")}}
def num(n): return lit(f"{n}D")
def s(t): return lit(f"'{t}'")
TRUE, FALSE = lit("true"), lit("false")

# ------------------------------------------------------------------ palette
BG0, BG1 = "#060A14", "#0B1222"
PANEL, BORDER, GRID = "#0F172A", "#1E2B45", "#1A2540"
TXT, TXT2, TXT3, ACCENT = "#E2E8F0", "#94A3B8", "#64748B", "#22D3EE"
DATA = ["#38BDF8", "#A78BFA", "#F472B6", "#FBBF24", "#34D399", "#818CF8",
        "#FB7185", "#2DD4BF", "#F97316", "#C084FC", "#60A5FA", "#A3E635"]
TILES = [("#3B82F6", "#1E3A8A"), ("#A855F7", "#581C87"), ("#FB7185", "#9F1239"),
         ("#F59E0B", "#9A3412"), ("#2DD4BF", "#115E59"), ("#38BDF8", "#3730A3")]
SUBTITLE = {
    "p1_exec": "Real-time health of incidents, SLA and backlog across the estate",
    "p2_sla": "Service-level performance, ageing and time intelligence",
    "p3_workforce": "Capacity, utilisation and engineer productivity",
    "p4_client": "Client experience, cost-to-serve and budget variance",
    "p5_engineer": "Drill-through: individual engineer performance",
    "p6_client": "Drill-through: individual client performance",
}

# ------------------------------------------------------------------ theme
def sc(h): return {"solid": {"color": h}}
table_common = {
    "grid": [{"gridVertical": False, "gridHorizontal": True, "gridHorizontalColor": sc(GRID),
              "outlineColor": sc(GRID), "rowPadding": 4, "textSize": 9}],
    "columnHeaders": [{"fontColor": sc("#7DD3FC"), "backColor": sc("#121C33"), "fontFamily": "Segoe UI Semibold"}],
    "values": [{"fontColorPrimary": sc("#CBD5E1"), "backColorPrimary": sc(PANEL),
                "fontColorSecondary": sc("#CBD5E1"), "backColorSecondary": sc("#111B30")}],
    "total": [{"fontColor": sc("#F8FAFC"), "backColor": sc("#1A2540"), "fontFamily": "Segoe UI Semibold"}],
}
pivot = dict(table_common)
pivot.update({"rowHeaders": [{"fontColor": sc("#CBD5E1"), "backColor": sc(PANEL)}],
              "subTotals": [{"fontColor": sc("#F8FAFC"), "backColor": sc("#16203A")}]})
no_chrome = {"background": [{"show": False}], "border": [{"show": False}], "dropShadow": [{"show": False}]}
theme = {
    "name": "ITOC Midnight",
    "dataColors": DATA,
    "foreground": TXT, "foregroundNeutralSecondary": TXT2, "foregroundNeutralTertiary": TXT3,
    "background": PANEL, "backgroundLight": "#1E293B", "backgroundNeutral": "#334155",
    "tableAccent": ACCENT, "good": "#34D399", "neutral": "#FBBF24", "bad": "#F87171",
    "maximum": "#22D3EE", "center": "#6366F1", "minimum": "#1E1B4B",
    "hyperlink": "#38BDF8", "visitedHyperlink": "#A78BFA",
    "textClasses": {
        "callout": {"fontSize": 22, "fontFace": "Segoe UI Semibold", "color": "#F8FAFC"},
        "title": {"fontSize": 11, "fontFace": "Segoe UI Semibold", "color": TXT},
        "header": {"fontSize": 10, "fontFace": "Segoe UI Semibold", "color": TXT},
        "label": {"fontSize": 9, "fontFace": "Segoe UI", "color": TXT2},
    },
    "visualStyles": {
        "*": {"*": {
            "background": [{"show": True, "color": sc(PANEL), "transparency": 12}],
            "border": [{"show": True, "color": sc(BORDER), "radius": 14}],
            "dropShadow": [{"show": True, "color": sc("#000000"), "position": "Outer", "preset": "Custom",
                            "shadowBlur": 16, "shadowDistance": 4, "angle": 90, "transparency": 50}],
            "title": [{"show": True, "fontColor": sc(TXT), "fontSize": 11, "fontFamily": "Segoe UI Semibold"}],
            "visualHeader": [{"background": sc(PANEL), "border": sc(BORDER), "foreground": sc(TXT2)}],
            "visualTooltip": [{"background": sc("#111827"), "titleFontColor": sc(TXT2), "valueFontColor": sc("#F8FAFC")}],
            "categoryAxis": [{"labelColor": sc("#8B9BB4"), "titleColor": sc("#8B9BB4"), "showAxisTitle": False,
                              "gridlineShow": False, "fontSize": 9}],
            "valueAxis": [{"labelColor": sc("#8B9BB4"), "titleColor": sc("#8B9BB4"), "showAxisTitle": False,
                           "gridlineColor": sc(GRID), "gridlineStyle": "dotted", "fontSize": 9}],
            "legend": [{"labelColor": sc("#CBD5E1"), "position": "TopRight", "fontSize": 9}],
            "labels": [{"color": sc(TXT), "fontSize": 9}],
        }},
        "page": {"*": {"background": [{"color": sc(BG0), "transparency": 0}],
                       "outspace": [{"color": sc("#04070D"), "transparency": 0}],
                       "outspacePane": [{"backgroundColor": sc("#0B1222"), "foregroundColor": sc(TXT), "transparency": 0,
                                         "border": True, "borderColor": sc(BORDER), "checkboxAndApplyColor": sc(ACCENT),
                                         "inputBoxColor": sc("#111A2E"), "fontFamily": "Segoe UI"}],
                       "filterCard": [{"$id": "Applied", "backgroundColor": sc("#13203A"), "foregroundColor": sc(TXT),
                                       "inputBoxColor": sc("#111A2E"), "border": True, "borderColor": sc("#26334D"), "transparency": 0},
                                      {"$id": "Available", "backgroundColor": sc("#0F172A"), "foregroundColor": sc(TXT),
                                       "inputBoxColor": sc("#111A2E"), "border": True, "borderColor": sc("#26334D"), "transparency": 0}]}},
        "card": {"*": dict(no_chrome, labels=[{"color": sc("#FFFFFF"), "fontSize": 22, "fontFamily": "Segoe UI Semibold"}],
                           categoryLabels=[{"show": True, "color": sc("#E0E7FF"), "fontSize": 9}])},
        "slicer": {"*": dict(no_chrome,
                             header=[{"fontColor": sc("#7DD3FC"), "textSize": 8, "fontFamily": "Segoe UI Semibold"}],
                             items=[{"fontColor": sc(TXT), "background": sc("#111A2E"), "outlineColor": sc("#26334D"), "textSize": 9}],
                             date=[{"fontColor": sc(TXT), "background": sc("#111A2E")}],
                             numericInputStyle=[{"fontColor": sc(TXT), "background": sc("#111A2E")}],
                             slider=[{"color": sc(ACCENT)}],
                             selectionIcon=[{"color": sc(ACCENT)}])},
        "textbox": {"*": dict(no_chrome)},
        "actionButton": {"*": dict(no_chrome)},
        "tableEx": {"*": table_common},
        "pivotTable": {"*": pivot},
        "lineChart": {"*": {"lineStyles": [{"strokeWidth": 3, "lineChartType": "smooth", "showMarker": True, "markerSize": 4}]}},
        "gauge": {"*": {"dataPoint": [{"fill": sc("#22D3EE"), "target": sc("#F472B6")}],
                        "calloutValue": [{"color": sc("#F8FAFC")}]}},
    },
}
save(f"{RES}/{THEME}", theme)

# ------------------------------------------------------------------ backgrounds
S = 2
W, H = 1280 * S, 720 * S

def rgb(h): return tuple(int(h[i:i + 2], 16) for i in (1, 3, 5))

def glow_layer(cx, cy, r, color, a):
    y, x = np.mgrid[0:H, 0:W]
    d = np.exp(-(((x - cx) ** 2 + (y - cy) ** 2) / (2 * r * r)))
    return d[..., None] * np.array(rgb(color)) * a, d * a

def rounded_mask(w, h, r):
    m = Image.new("L", (w, h), 0)
    ImageDraw.Draw(m).rounded_rectangle([0, 0, w - 1, h - 1], r, fill=255)
    return m

def diag_gradient(w, h, c0, c1):
    y, x = np.mgrid[0:h, 0:w]
    t = ((x / max(w - 1, 1)) * 0.65 + (y / max(h - 1, 1)) * 0.35)[..., None]
    a, b = np.array(rgb(c0)), np.array(rgb(c1))
    return Image.fromarray((a * (1 - t) + b * t).astype("uint8"), "RGB")

def base_canvas():
    y = np.linspace(0, 1, H)[:, None, None]
    img = np.array(rgb(BG0)) * (1 - y) + np.array(rgb(BG1)) * y
    img = np.broadcast_to(img, (H, W, 3)).astype(float).copy()
    for cx, cy, r, c, a in [(0.10, 0.02, 0.32, "#4F46E5", 0.55), (0.98, 0.40, 0.28, "#0891B2", 0.35),
                            (0.55, 1.05, 0.30, "#A21CAF", 0.28), (0.40, 0.45, 0.35, "#1E3A8A", 0.20)]:
        g, m = glow_layer(cx * W, cy * H, r * W, c, a)
        img = img * (1 - 0.5 * m[..., None]) + g * 0.6  # soft additive tint
    img = np.clip(img, 0, 255).astype("uint8")
    im = Image.fromarray(img, "RGB").convert("RGBA")
    # subtle dot grid
    dots = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    dd = ImageDraw.Draw(dots)
    step = 22 * S
    for yy in range(step // 2, H, step):
        for xx in range(step // 2, W, step):
            dd.ellipse([xx - 1, yy - 1, xx + 1, yy + 1], fill=(148, 163, 184, 18))
    return Image.alpha_composite(im, dots)

def glass(im, box, radius=12, fill=(13, 21, 38, 205), outline=(30, 43, 69, 255)):
    lay = Image.new("RGBA", im.size, (0, 0, 0, 0))
    ImageDraw.Draw(lay).rounded_rectangle([v * S for v in box], radius * S, fill=fill, outline=outline, width=S)
    return Image.alpha_composite(im, lay)

def header(im):
    lay = Image.new("RGBA", im.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    d.rectangle([0, 0, W, 52 * S], fill=(8, 13, 26, 190))
    im = Image.alpha_composite(im, lay)
    # gradient hairline under the header
    line = np.zeros((2 * S, W, 4), dtype="uint8")
    stops = [rgb("#22D3EE"), rgb("#6366F1"), rgb("#EC4899")]
    for x in range(W):
        t = x / (W - 1) * 2
        i = min(int(t), 1); f = t - i
        c = [stops[i][k] * (1 - f) + stops[i + 1][k] * f for k in range(3)]
        line[:, x, :3] = c; line[:, x, 3] = 230
    im.alpha_composite(Image.fromarray(line, "RGBA"), (0, 52 * S))
    # accent bar left of the title
    lay = Image.new("RGBA", im.size, (0, 0, 0, 0))
    ImageDraw.Draw(lay).rounded_rectangle([8 * S, 12 * S, 11 * S, 42 * S], 2 * S, fill=rgb("#22D3EE") + (255,))
    return Image.alpha_composite(im, lay)

def tile(im, box, c0, c1):
    x, y, w, h = [int(v * S) for v in box]
    r = 14 * S
    # coloured glow beneath the tile
    g = Image.new("RGBA", im.size, (0, 0, 0, 0))
    ImageDraw.Draw(g).rounded_rectangle([x + 10 * S, y + 10 * S, x + w - 10 * S, y + h + 4 * S], r, fill=rgb(c0) + (150,))
    im = Image.alpha_composite(im, g.filter(ImageFilter.GaussianBlur(14 * S)))
    body = diag_gradient(w, h, c0, c1).convert("RGBA")
    deco = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    dd = ImageDraw.Draw(deco)
    dd.ellipse([w - 0.42 * w, -0.55 * h, w + 0.25 * w, 0.75 * h], fill=(255, 255, 255, 26))
    dd.ellipse([w - 0.22 * w, 0.35 * h, w + 0.20 * w, 1.45 * h], fill=(255, 255, 255, 18))
    # top sheen
    sheen = np.zeros((h, w, 4), dtype="uint8"); sheen[..., :3] = 255
    sheen[..., 3] = (np.clip(1 - np.linspace(0, 1, h) / 0.5, 0, 1) * 34)[:, None].astype("uint8")
    body = Image.alpha_composite(Image.alpha_composite(body, deco), Image.fromarray(sheen, "RGBA"))
    ImageDraw.Draw(body).rounded_rectangle([0, 0, w - 1, h - 1], r, outline=(255, 255, 255, 70), width=S)
    im.paste(body, (x, y), rounded_mask(w, h, r))
    return im

BASE = base_canvas()

# ------------------------------------------------------------------ restyle visuals
def button_style(v, active, kind="nav"):
    o = v["visual"].setdefault("objects", {})
    if kind == "nav":
        fill, txt, line = ("#6366F1", "#FFFFFF", "#818CF8") if active else ("#111A2E", "#CBD5E1", "#26334D")
        hover = "#4F46E5" if active else "#1A2540"
    elif kind == "on":  # active state of a bookmark toggle
        fill, txt, line, hover = "#0891B2", "#FFFFFF", "#22D3EE", "#0E7490"
    else:  # inactive bookmark toggle / back
        fill, txt, line, hover = "#0E1A2B", "#7DD3FC", "#1E3A4F", "#13283D"
    text_props = next((e["properties"] for e in o.get("text", []) if e.get("selector", {}).get("id") == "default"), {})
    label = text_props.get("text", s(""))
    o["text"] = [{"properties": {"show": TRUE}},
                 {"properties": {"text": label, "fontColor": col(txt), "fontSize": num(10), "fontFamily": s("Segoe UI Semibold")},
                  "selector": {"id": "default"}},
                 {"properties": {"fontColor": col("#FFFFFF")}, "selector": {"id": "hover"}}]
    o["fill"] = [{"properties": {"show": TRUE}},
                 {"properties": {"fillColor": col(fill), "transparency": num(0)}, "selector": {"id": "default"}},
                 {"properties": {"fillColor": col(hover), "transparency": num(0)}, "selector": {"id": "hover"}}]
    o["outline"] = [{"properties": {"show": TRUE}},
                    {"properties": {"lineColor": col(line), "weight": num(1), "transparency": num(0), "roundEdge": num(8)},
                     "selector": {"id": "default"}}]
    o.setdefault("icon", [{"properties": {"shapeType": s("blank")}, "selector": {"id": "default"}}])

def strip_container(v):
    vco = v["visual"].get("visualContainerObjects", {})
    for k in ("background", "border", "dropShadow"):
        vco.pop(k, None)

images = []
for pdir in sorted(glob.glob(f"{DEF}/pages/*/")):
    pname = os.path.basename(os.path.normpath(pdir))
    pj = f"{pdir}page.json"
    page = load(pj)
    im = header(BASE.copy())
    vis = {}
    for vp in glob.glob(f"{pdir}visuals/*/visual.json"):
        v = load(vp); vis[vp] = v
    if any(v["visual"]["visualType"] == "slicer" or v["name"] == "sel_name" for v in vis.values()):
        im = glass(im, (8, 56, 1272, 120))
    cards = sorted([v for v in vis.values() if v["visual"]["visualType"] == "card"], key=lambda v: v["position"]["x"])
    cards = [v for v in cards if v["name"] != "sel_name"]
    for i, v in enumerate(cards):
        p = v["position"]
        im = tile(im, (p["x"], p["y"], p["width"], p["height"]), *TILES[i % len(TILES)])
    img_name = f"ITOC_bg_{pname}.png"
    im.convert("RGB").save(f"{RES}/{img_name}", optimize=True)
    images.append(img_name)

    for vp, v in vis.items():
        t = v["visual"]["visualType"]
        strip_container(v)
        if t == "card" and v["name"] == "sel_name":
            o = v["visual"].setdefault("objects", {})
            o["labels"] = [{"properties": {"fontSize": num(16), "color": col("#F8FAFC"), "fontFamily": s("Segoe UI Semibold")}}]
            o["categoryLabels"] = [{"properties": {"show": TRUE, "fontSize": num(9), "color": col("#7DD3FC")}}]
            v["visual"]["visualContainerObjects"] = {"background": [{"properties": {"show": FALSE}}],
                                                     "border": [{"properties": {"show": FALSE}}],
                                                     "dropShadow": [{"properties": {"show": FALSE}}]}
        elif t == "slicer" and v["name"] != "slc_page":
            o = v["visual"].setdefault("objects", {})
            o.pop("general", None)  # never ship a saved slicer selection
            o["selectionIcon"] = [{"properties": {"color": col(ACCENT)}}]
        elif t == "card":
            o = v["visual"].setdefault("objects", {})
            o["labels"] = [{"properties": {"fontSize": num(22), "color": col("#FFFFFF"), "fontFamily": s("Segoe UI Semibold")}}]
            o["categoryLabels"] = [{"properties": {"show": TRUE, "fontSize": num(9), "color": col("#E0E7FF")}}]
            v["visual"]["visualContainerObjects"]["background"] = [{"properties": {"show": FALSE}}]
            v["visual"]["visualContainerObjects"]["border"] = [{"properties": {"show": FALSE}}]
            v["visual"]["visualContainerObjects"]["dropShadow"] = [{"properties": {"show": FALSE}}]
        elif t == "slicer" and v["name"] == "slc_page":
            ent = v["visual"]["query"]["queryState"]["Values"]["projections"][0]["field"]["Column"]["Expression"]["SourceRef"]["Entity"]
            default = {"Dimension Selector": "Client", "KPI Selector": "Total Incidents"}.get(ent)
            if default:
                o = v["visual"].setdefault("objects", {})
                o["general"] = [{"properties": {"filter": {"filter": {"Version": 2, "From": [{"Name": "p", "Entity": ent, "Type": 0}],
                    "Where": [{"Condition": {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "p"}}, "Property": ent}}],
                                                    "Values": [[lit(f"'{default}'")["expr"]]]}}}]}}}}]
                o["selection"] = [{"properties": {"strictSingleSelect": TRUE, "selectAllCheckboxEnabled": FALSE}}]
            v["visual"].setdefault("objects", {})["selectionIcon"] = [{"properties": {"color": col(ACCENT)}}]
        elif t == "actionButton":
            link = v["visual"].get("visualContainerObjects", {}).get("visualLink", [{}])[0].get("properties", {})
            ltype = link.get("type", {}).get("expr", {}).get("Literal", {}).get("Value", "")
            target = link.get("navigationSection", {}).get("expr", {}).get("Literal", {}).get("Value", "").strip("'")
            if ltype == "'PageNavigation'":
                button_style(v, target == pname, "nav")
            else:
                button_style(v, False, "on" if v["name"].endswith("_on") else "alt")
        elif t == "textbox" and v["name"] == "hdr_title":
            title = v["visual"]["objects"]["general"][0]["properties"]["paragraphs"][0]["textRuns"][0]["value"]
            v["position"]["x"], v["position"]["y"], v["position"]["height"] = 16, 1, 52
            v["visual"]["objects"]["general"][0]["properties"]["paragraphs"] = [
                {"textRuns": [{"value": title, "textStyle": {"fontSize": "14pt", "color": "#F8FAFC", "fontWeight": "bold",
                                                              "fontFamily": "Segoe UI"}}]},
                {"textRuns": [{"value": SUBTITLE.get(pname, ""), "textStyle": {"fontSize": "8pt", "color": "#7DD3FC",
                                                                               "fontFamily": "Segoe UI"}}]}]
            v["visual"]["visualContainerObjects"] = {"background": [{"properties": {"show": FALSE}}],
                                                     "border": [{"properties": {"show": FALSE}}]}
        save(vp, v)

    page["objects"] = {
        "background": [{"properties": {
            "image": {"image": {"name": s(img_name),
                                "url": {"expr": {"ResourcePackageItem": {"PackageName": "RegisteredResources", "PackageType": 1,
                                                                         "ItemName": img_name}}},
                                "scaling": s("Fit")}},
            "transparency": num(0)}}],
        "outspace": [{"properties": {"color": col("#04070D"), "transparency": num(0)}}],
    }
    save(pj, page)

# ------------------------------------------------------------------ register theme + images
rp = f"{DEF}/report.json"; d = load(rp)
d["themeCollection"]["customTheme"] = {"name": THEME, "reportVersionAtImport": d["themeCollection"]["baseTheme"]["reportVersionAtImport"],
                                       "type": "RegisteredResources"}
pk = [p for p in d["resourcePackages"] if p["name"] != "RegisteredResources"]
pk.append({"name": "RegisteredResources", "type": "RegisteredResources",
           "items": [{"name": THEME, "path": THEME, "type": "CustomTheme"}] +
                    [{"name": n, "path": n, "type": "Image"} for n in images]})
d["resourcePackages"] = pk
save(rp, d)
print("theme + backgrounds:", images)
