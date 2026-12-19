"""Enrich Flipkart bulk-edit catalog files (kurta / ethnic_set / kids_ethnic_set) for search.

Usage: python -I fk_seo_enrich.py <raw .xls> <out dir>

Writes a copy with the SAME file name in <out dir> (Flipkart says not to rename it), plus a
change-log CSV next to it. The script only fills or extends SEO content fields. It never touches
identity fields (FSN, SKU, brand, size, colour, style code, group ID, images).
"""
import csv, os, re, sys
import xlrd
from xlutils.copy import copy as xl_copy

DATA_START = 4  # rows 0-3 are the header, the type, an example and the help text

# Allowed values, copied from the template's Index sheet (kurta). Values not in a list are never written.
ALLOWED = {
    "Pattern/Print Type": {"Abstract","Ajrakh","Animal Print","Applique","Argyle","Aztec","Bandhni","Batik","Block Print","Botanical Print","Camouflage","Checkered","Chevron/Zig Zag","Colorblock","Conversational","Digital Print","Ditsy","Embellished","Embroidered","Ethnic Motifs","Floral","Foil Print","Geometric","Gold Print","Graphic","Heavy Washed","Herringbone","Houndstooth","Human Figures","Ikkat","Kalamkari","Leheriya","Light Washed","Mid Washed","Ombre","Paisley","Polka","Quirky","Self Design","Sequined","Shibori","Solid","Striped","Tie & Dye","Tribal","Typography","Varsity","Warli","Woven Design"},
    "Fabric Purity": {"Blend","Pure","Synthetic"},
}

PATTERN_TO_PRINT = {
    "Solid": "Solid", "Striped": "Striped", "Checkered": "Checkered", "Paisley": "Paisley",
    "Floral Print": "Floral", "Geometric Print": "Geometric", "Abstract": "Abstract",
    "Embroidered": "Embroidered", "Chikan Embroidery": "Embroidered", "Self Design": "Self Design",
    "Woven Design": "Woven Design", "Block Print": "Block Print", "Bandhani": "Bandhni",
    "Ikat": "Ikkat", "Kalamkari": "Kalamkari", "Leheriya": "Leheriya", "Tribal": "Tribal",
    "Colorblock": "Colorblock", "Dyed/Ombre": "Ombre", "Polka Print": "Polka", "Embellished": "Embellished",
    "Applique": "Applique",
}
PURE = {"Pure Cotton", "Pure Linen", "Pure Silk", "Khadi Cotton", "Khadi Silk", "Linen"}
BLEND = {"Cotton Blend", "Cotton Linen", "Cotton Rayon", "Cotton Silk", "Linen Blend", "Silk Blend", "Acrylic Blend"}
SYNTH = {"Polyester", "Nylon"}

OCCASION_WORDS = {
    "Festive & Party": ["festive kurta", "diwali kurta", "eid kurta", "party wear kurta", "puja kurta"],
    "Wedding": ["wedding kurta", "sangeet kurta", "mehendi kurta", "groom family kurta", "shaadi kurta"],
    "Casual": ["daily wear kurta", "casual kurta", "college kurta", "office kurta"],
    "Formal": ["office wear kurta", "formal kurta", "work kurta"],
}
COLOUR_SPECIAL = {  # occasions where the colour itself is a search term
    "Yellow": ["haldi kurta", "yellow haldi outfit", "basant panchami kurta"],
    "White": ["white kurta for puja", "republic day kurta", "holi kurta white"],
    "Green": ["mehendi kurta green"], "Light Green": ["mehendi kurta green"],
    "Red": ["karwa chauth kurta men", "red festive kurta"], "Maroon": ["wedding guest kurta maroon"],
    "Orange": ["navratri kurta"], "Black": ["black party kurta"], "Beige": ["beige ethnic wear men"],
}

NOUN = {"kurta": "kurta", "ethnic_set": "kurta set", "kids_ethnic_set": "kurta set"}


def split(v):
    return [x.strip() for x in str(v).split("::") if x.strip()]


def first(v):
    s = split(v)
    return s[0] if s else ""


def norm(v):
    return re.sub(r"\s+", " ", str(v)).strip()


def dedupe(items, limit=None):
    seen, out = set(), []
    for i in items:
        k = i.lower().strip()
        if k and k not in seen:
            seen.add(k)
            out.append(i.strip())
    return out[:limit] if limit else out


def get(row, H, name):
    return norm(row[H[name]]) if name in H else ""


def bottom_word(row, H, vertical):
    """Name of the bottom piece in a set, from the set's own fields."""
    blob = (get(row, H, "Bottom Type") + " " + get(row, H, "Items Included") + " " + get(row, H, "Type")).lower()
    for w, name in (("dhoti", "dhoti"), ("churidar", "churidar"), ("pant", "pant"), ("trouser", "trouser"), ("pyjama", "pyjama"), ("pajama", "pyjama")):
        if w in blob:
            return name
    return "pyjama" if vertical != "kurta" else ""


def build(row, H, vertical):
    colour = first(get(row, H, "Color")) or first(get(row, H, "Primary Color")) or first(get(row, H, "Brand Color"))
    fabric = first(get(row, H, "Fabric")) or first(get(row, H, "Top Fabric")) or first(get(row, H, "Fabric Type"))
    pattern = first(get(row, H, "Pattern"))
    printt = first(get(row, H, "Pattern/Print Type"))
    shape = get(row, H, "Shape Type") or get(row, H, "Style Type") or get(row, H, "Kurta Style Type")
    length = get(row, H, "Length Type") or get(row, H, "Top Length")
    neck = get(row, H, "Neck Type") or get(row, H, "Neck")
    sleeve = get(row, H, "Sleeve Length") or get(row, H, "Sleeve Type") or get(row, H, "Sleeve")
    age = get(row, H, "Brand Size") if vertical == "kids_ethnic_set" else ""
    age = age if "Year" in age or "Month" in age else ""
    occasion = first(get(row, H, "Occasion"))
    ideal = get(row, H, "Ideal For") or "Men"
    brand = get(row, H, "Brand")
    who = {"Men": "men", "Boys": "boys", "Women": "women", "Girls": "girls"}.get(ideal, ideal.lower())
    noun = NOUN.get(vertical, "kurta")
    bottom = bottom_word(row, H, vertical)
    if vertical != "kurta" and bottom:
        noun = f"kurta {bottom} set"
    c, f = colour.lower(), fabric.lower()
    pdesc = (printt or pattern).lower()
    if pdesc in ("solid", ""):
        pdesc = "solid"
    neckw = neck.replace("/Chinese", "").replace("Mandarin Neck", "Mandarin collar").lower()

    new = {}
    # Fields that are blank and can be filled from the row's own attributes
    if "Pattern/Print Type" in H and not get(row, H, "Pattern/Print Type"):
        v = PATTERN_TO_PRINT.get(pattern)
        if v in ALLOWED["Pattern/Print Type"]:
            new["Pattern/Print Type"] = v
    if "Fabric Purity" in H and not get(row, H, "Fabric Purity"):
        v = "Pure" if fabric in PURE else "Blend" if fabric in BLEND else "Synthetic" if fabric in SYNTH else ""
        if v:
            new["Fabric Purity"] = v
    if "Model Name" in H and not get(row, H, "Model Name") and colour and fabric:
        new["Model Name"] = norm(f"{colour} {'' if pdesc == 'solid' else (printt or pattern)} {fabric} {shape} {noun.title()}")[:64]
    if "Fit" in H and not get(row, H, "Fit"):
        new["Fit"] = "Regular Fit" if vertical == "kurta" else "Regular"
    if "Style Type" in H and not get(row, H, "Style Type") and shape in ("Straight", "Kaftan", "Asymmetric", "High Low", "Gown"):
        new["Style Type"] = shape

    # Search keywords: what buyers type, in English and Hinglish
    kw = split(get(row, H, "Search Keywords"))
    base = [
        f"{c} {noun} for {who}", f"{f} {noun} for {who}", f"{c} {f} {noun}",
        f"{pdesc} {noun} for {who}" if pdesc != "solid" else f"plain {c} {noun} for {who}",
        f"{neckw} {noun}" if neckw else "", f"{(shape or '').lower()} {noun} for {who}" if shape else "",
        f"{(length or '').lower()} {noun}" if length else "",
        f"{sleeve.lower()} {noun}" if sleeve else "",
        f"{who} ethnic wear", f"traditional wear for {who}",
        f"kurta pajama set for {who}" if vertical != "kurta" else f"kurta for {who} latest design",
        f"{brand.lower()} {noun}" if brand else "",
    ]
    if who == "boys":
        base += ["kids kurta pajama", "boys ethnic wear for wedding", "baccho ka kurta pajama"]
        if age:
            a = age.replace(" - ", "-").lower()
            base += [f"kurta pajama for boys {a}", f"{c} kurta set for {a} boy"]
    else:
        base += [f"{who} ka kurta", f"{c} kurta {who} wedding" if occasion == "Wedding" else f"{c} kurta for festival"]
    base += OCCASION_WORDS.get(occasion, [])[:4] + COLOUR_SPECIAL.get(colour, [])[:2]
    new_kw = dedupe(kw + [re.sub(r"\s+", " ", b).strip() for b in base if b], limit=20)
    if new_kw != kw:
        new["Search Keywords"] = "::".join(new_kw)

    # Key features: short factual points only
    kf = split(get(row, H, "Key Features"))
    if len(kf) < 5:
        has_cf = any(c in k.lower() and f in k.lower() for k in kf) if c and f else True
        pts = [
            f"{colour} {f} {noun}" if not has_cf else "",
            f"{(printt or pattern)} design" if (printt or pattern) and pdesc != "solid" else ("Solid colour, no print" if pdesc == "solid" else ""),
            f"{neck.replace('/Chinese', '')} with {sleeve.lower()}" if neck and sleeve else "",
            f"{shape} fit, {length.lower()}" if shape and length else "",
            f"Suitable for {occasion.lower()} occasions" if occasion else "",
            f"Includes kurta and {bottom}" if vertical != "kurta" and bottom else "Single kurta, bottoms not included",
        ]
        new_kf = dedupe(kf + [p for p in pts if p], limit=8)
        if new_kf != kf:
            new["Key Features"] = "::".join(new_kf)

    # Description: prepend a direct answer sentence AI search tools can quote; keep the existing Q&A
    desc = str(row[H["Description"]]).strip() if "Description" in H else ""
    lead = (f"{brand} {c} {pdesc} {f} {noun} for {who}"
            f"{' with ' + neckw if neckw else ''}{' and ' + sleeve.lower() if sleeve else ''}"
            f"{', ' + (length or '').lower() if length else ''}, for {occasion.lower() if occasion else 'festive'} wear.")
    lead = re.sub(r"\s+", " ", lead).strip()
    occ_q = ("Where can I wear it?\n" + {
        "Festive & Party": "Diwali, Eid, puja, family functions and evening parties.",
        "Wedding": "Weddings, sangeet, mehendi and reception functions.",
        "Casual": "Daily wear, college, office Fridays and casual outings.",
        "Formal": "Office, meetings and formal day events.",
    }.get(occasion, "Festive and family occasions.")) if occasion else ""
    if desc and lead.lower()[:40] not in desc.lower():
        add = lead + "\n" + desc
        if occ_q and "where can i wear" not in desc.lower():
            add += "\n" + occ_q
        new["Description"] = add[:5000]
    elif not desc:
        new["Description"] = "\n".join(x for x in [lead, occ_q] if x)
    return new


def main(src, outdir):
    os.makedirs(outdir, exist_ok=True)
    rb = xlrd.open_workbook(src, formatting_info=True)
    wb = xl_copy(rb)
    log = []
    for si, sh in enumerate(rb.sheets()):
        if sh.nrows < 5 or sh.ncols < 10:
            continue
        hdr = [str(x).strip() for x in sh.row_values(0)]
        if "Seller SKU ID" not in hdr or "Description" not in hdr:
            continue
        vertical = {"kurta": "kurta", "ethnic_set": "ethnic_set", "kids_ethnic_set": "kids_ethnic_set"}.get(sh.name.strip().lower().replace(" ", "_").replace("-", "_"), "kurta")
        H = {h: i for i, h in enumerate(hdr) if h}
        ws = wb.get_sheet(si)
        for r in range(DATA_START, sh.nrows):
            row = sh.row_values(r)
            if not str(row[H["Seller SKU ID"]]).strip():
                continue
            for field, val in build(row, H, vertical).items():
                ws.write(r, H[field], val)
                log.append([row[H["Seller SKU ID"]], field, str(row[H[field]])[:300], str(val)[:300]])
    out = os.path.join(outdir, os.path.basename(src))
    wb.save(out)
    with open(out.rsplit(".", 1)[0] + "_CHANGES.csv", "w", newline="") as fh:
        csv.writer(fh).writerows([["SKU", "Field", "Before", "After"]] + log)
    print(out, "changes:", len(log))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
