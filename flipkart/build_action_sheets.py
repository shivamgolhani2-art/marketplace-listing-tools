"""Build FLIPKART_KURTA_ACTIONS.xlsx: missing sizes, size-chart gaps, visibility/stock fixes, SEO summary.
Usage: python -I build_action_sheets.py  (run from the FLIPKART_KURTA_SEO folder)
"""
import csv, glob, os, re, collections
import xlrd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

SIZES = ["S", "M", "L", "XL", "XXL"]
status = {r["sku"]: r for r in csv.DictReader(open("raw/flipkart_kurta_listing_status.csv"))}

# Read every listing from the catalog files: style, size, measurements, title fields
rows = []
for f in sorted(glob.glob("raw/E_*.xls")):
    b = xlrd.open_workbook(f)
    for s in b.sheets():
        H = [str(x).strip() for x in s.row_values(0)]
        if "Seller SKU ID" not in H:
            continue
        g = lambda r, k: str(s.cell_value(r, H.index(k))).strip() if k in H else ""
        for r in range(4, s.nrows):
            sku = g(r, "Seller SKU ID")
            if not sku:
                continue
            rows.append(dict(file=os.path.basename(f), vertical=s.name, sku=sku, fsn=g(r, "Flipkart Serial Number"),
                             style=g(r, "Style Code"), group=g(r, "Group ID"), brand=g(r, "Brand"), size=g(r, "Brand Size"),
                             colour=g(r, "Color") or g(r, "Primary Color"), fabric=g(r, "Fabric"),
                             dims=g(r, "Other Top Dimensions") or g(r, "Other Details") or g(r, "Other Dimensions")))

def base_of(sku):
    return re.sub(r"[_-](XS|S|M|L|XL|XXL|2XL|3XL|\d{2})$", "", sku.upper())

styles = collections.OrderedDict()
for r in rows:
    k = (r["vertical"], base_of(r["sku"]))
    st = styles.setdefault(k, dict(vertical=r["vertical"], base=k[1], style=r["style"], brand=r["brand"], colour=r["colour"],
                                   fabric=r["fabric"], sizes={}, chart_missing=0, hidden=[], zero=[], tag=set(), group=r["group"]))
    st["sizes"][r["size"]] = r
    s = status.get(r["sku"], {})
    if s.get("size_chart") == "MISSING":
        st["chart_missing"] += 1
    if s.get("visibility") in ("HIDDEN", "DERANK"):
        st["hidden"].append(f'{r["size"]}:{s["visibility"]}')
    if s.get("stock") == "0":
        st["zero"].append(r["size"])
    if s.get("demand_tag"):
        st["tag"].add(s["demand_tag"])

PRI = {"HiPo": 0, "MidHiPo": 1, "MidPo": 2, "MidLowPo": 3, "LowPo": 4}
def pri(st):
    return min((PRI.get(t, 5) for t in st["tag"]), default=5)

def chest(dims):
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:in|inch)?\s*chest|chest\s*(\d+(?:\.\d+)?)", dims, re.I)
    return float(m.group(1) or m.group(2)) if m else None

wb = Workbook()
HDR = Font(bold=True, color="FFFFFF"); FILL = PatternFill("solid", fgColor="2F5496")

def sheet(title, header, data, widths=None, note=None):
    ws = wb.create_sheet(title)
    r0 = 1
    if note:
        ws.cell(1, 1, note).font = Font(italic=True, color="555555"); r0 = 3
    for c, h in enumerate(header, 1):
        x = ws.cell(r0, c, h); x.font = HDR; x.fill = FILL; x.alignment = Alignment(wrap_text=True, vertical="top")
    for i, row in enumerate(data, r0 + 1):
        for c, v in enumerate(row, 1):
            ws.cell(i, c, v)
    for c, w in enumerate(widths or [18] * len(header), 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = ws.cell(r0 + 1, 1)
    ws.auto_filter.ref = f"A{r0}:{get_column_letter(len(header))}{r0 + len(data)}"
    return ws

# 1. Missing sizes (adult only)
miss = []
for st in sorted(styles.values(), key=pri):
    if st["vertical"] == "kids_ethnic_set":
        continue
    have = [z for z in SIZES if z in st["sizes"]]
    gaps = [z for z in SIZES if z not in st["sizes"]]
    if not gaps or not have:
        continue
    # suggest measurements: chest steps 2 in per size, from the nearest existing size
    ch = {z: chest(st["sizes"][z]["dims"]) for z in have}
    sug = []
    for z in gaps:
        known = [(SIZES.index(k), v) for k, v in ch.items() if v]
        if known:
            i, v = min(known, key=lambda kv: abs(kv[0] - SIZES.index(z)))
            sug.append(f"{z}: chest ~{v + 2 * (SIZES.index(z) - i):g} in")
    tmpl = st["sizes"][have[0]]
    miss.append([st["vertical"], st["brand"], st["base"], st["style"], st["colour"], st["fabric"], ",".join(sorted(st["tag"])),
                 "/".join(have), "/".join(gaps), "; ".join(sug), "::".join(f'{st["base"]}_{z}' for z in gaps), tmpl["sku"], st["group"]])
sheet("1 Missing sizes", ["Vertical", "Brand", "Style (SKU base)", "Style code", "Colour", "Fabric", "Demand tag", "Sizes live",
                          "Sizes missing", "Suggested chest (+2 in per size; check your pattern)", "New SKU IDs to create",
                          "Copy all other data from SKU", "Group ID (keep same to join size selector)"], miss,
      [12, 12, 30, 16, 12, 14, 14, 14, 12, 34, 40, 30, 20],
      "Create these only if you can stock them. New sizes are new listings: use Add Listing > Bulk > same vertical template, copy the source SKU row, change Brand Size, measurements and SKU, keep the same Style Code and Group ID.")

# 2. Size chart missing
sc = [[st["vertical"], st["brand"], st["base"], st["style"], "/".join(st["sizes"].keys()), st["chart_missing"], ",".join(sorted(st["tag"])),
       st["sizes"][next(iter(st["sizes"]))]["dims"][:160]] for st in sorted(styles.values(), key=pri) if st["chart_missing"]]
sheet("2 Size chart missing", ["Vertical", "Brand", "Style", "Style code", "Sizes", "Listings without chart", "Demand tag", "Measurements found in listing (use for chart)"],
      sc, [12, 12, 30, 16, 16, 12, 14, 70],
      "Add via Listings > More Filters > Size Chart = Missing > select > Add Size Chart. One chart per size grid can be applied to many styles at once.")

# 3. Visibility and stock fixes
fx = []
for r in rows:
    s = status.get(r["sku"], {})
    issues = []
    if s.get("visibility") in ("HIDDEN", "DERANK"):
        issues.append(s["visibility"])
    if s.get("stock") == "0":
        issues.append("ZERO STOCK")
    if issues:
        fx.append([r["vertical"], r["brand"], r["sku"], r["fsn"], " + ".join(issues), s.get("demand_tag", ""), s.get("mrp"), s.get("selling_price"),
                   "Check Catalog Recos / QC reason, fix images or attributes, then request re-QC" if "HIDDEN" in issues or "DERANK" in issues else "Restock or set listing inactive"])
sheet("3 Hidden-Derank-NoStock", ["Vertical", "Brand", "SKU", "FSN", "Issue", "Demand tag", "MRP", "Selling price", "Action"], fx,
      [12, 12, 30, 20, 20, 12, 10, 12, 60])

# 4. Price sanity: MRP more than 5x selling price
pr = []
for sku, s in status.items():
    try:
        m, p = float(s["mrp"]), float(s["selling_price"])
    except (ValueError, KeyError):
        continue
    if p and m / p >= 5:
        pr.append([s["vertical"], s["brand"], sku, m, p, f"{100 - 100 * p / m:.0f}%"])
sheet("4 MRP over 5x price", ["Vertical", "Brand", "SKU", "MRP", "Selling price", "Shown discount"], sorted(pr, key=lambda x: -x[3] / x[4]),
      [12, 12, 32, 10, 12, 14], "Very high MRP vs price can trigger Flipkart's MRP-inflation checks and lowers buyer trust. Consider an MRP close to your real usual price.")

# 0. Summary first
ws = wb["Sheet"]; ws.title = "Summary"
chg = collections.Counter()
for f in glob.glob("ready_to_upload/*_CHANGES.csv"):
    for r in csv.DictReader(open(f)):
        chg[r["Field"]] += 1
lines = [
    ("Flipkart kurta & kurta-set listing improvement", ""),
    ("Listings covered", len(rows)), ("Styles", len(styles)), ("", ""),
    ("SEO content files (ready_to_upload)", f'{len(glob.glob("ready_to_upload/*.xls"))} files'),
] + [(f"  {k} improved", v) for k, v in chg.most_common()] + [
    ("", ""), ("Action sheets", ""),
    ("  1 Missing sizes: styles with S/M/L/XL/XXL gaps", len(miss)),
    ("  2 Size chart missing: styles", len(sc)),
    ("  3 Hidden / derank / zero stock listings", len(fx)),
    ("  4 MRP over 5x selling price", len(pr)),
    ("", ""), ("How to upload content files", "Listings > Uploads > Upload Catalog File (bulk edit). One file at a time; Flipkart allows 500 rows per kurta file and may rate-limit uploads."),
    ("Check after upload", "Listings > Uploads > history: download the result file and fix any rows in 'QC Failed Reason'."),
]
for i, (a, b) in enumerate(lines, 1):
    ws.cell(i, 1, a); ws.cell(i, 2, b)
ws["A1"].font = Font(bold=True, size=14)
ws.column_dimensions["A"].width = 50; ws.column_dimensions["B"].width = 90
out = "FLIPKART_KURTA_ACTIONS.xlsx"
wb.save(out)
print(out, dict(rows=len(rows), styles=len(styles), missing=len(miss), chart=len(sc), fixes=len(fx), mrp=len(pr)))
