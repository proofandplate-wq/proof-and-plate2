"""Parse each control state's published price file into common rows.

Row: dict(state, code, name, size_ml, proof, price, sale, cat, extra)
price = regular retail shelf price (MI: state minimum shelf price;
IA: state price to retailers, kept but not counted in the retail range).
Only whiskey rows are returned.
"""
import csv, io, re
from collections import defaultdict

WHISKEY_RX = re.compile(r"whisk|bourbon|scotch|\brye\b|single malt|\bmalt\b|tennessee", re.I)
NOT_WHISKEY_RX = re.compile(
    r"chardonnay|cabernet|sauvignon|merlot|pinot|zinfandel|red blend|\bwine\b|riesling|malbec|"
    r"cream\b|liqueur|liquor\b|cordial|\bbeer\b|\bale\b|stout|\bipa\b|lager|seltzer|cocktail|"
    r"\brtd\b|\bcan\b|cans\b|coffee|nog\b|ball cream|barbecue|bbq|sauce|candle|chocolate|"
    r"glass(es)?\b|gift set|\bw/|with \d|tumbler|flask|shaker|\bmini(s)?\b|\d+pk\b|\d+ ?pack|"
    r"variety|sampler|tasting set|maple syrup|honey\b(?! cask)|cinnamon|apple|peach|cherry|kentucky fire|blackberry|\bfire\b|orange|red stag|peanut butter|pickle|"
    r"pecan|vanilla(?! bean finish)|salted caramel|butterscotch|fireball|jalapeno|"
    r"(?<!no )flavou?red", re.I)

def size_ml(s):
    s = str(s).strip().upper().replace(" ", "")
    m = re.match(r"^([\d.]+)(ML|L)?$", s)
    if not m: return None
    v = float(m.group(1)); u = m.group(2) or "ML"
    ml = v * 1000 if u == "L" else v
    return int(round(ml))

def money(s):
    if s is None: return None
    s = str(s).replace("$", "").replace(",", "").strip()
    try: return round(float(s), 2)
    except ValueError: return None

def num(s):
    try: return round(float(str(s).strip()), 1)
    except (ValueError, TypeError): return None

def keep(name, cat=""):
    t = f"{name} {cat}"
    return bool(WHISKEY_RX.search(t)) and not NOT_WHISKEY_RX.search(name)

def row(state, code, name, size, proof, price, sale=None, cat="", **extra):
    return dict(state=state, code=str(code).strip(), name=re.sub(r"\s+", " ", str(name)).strip(),
                size_ml=size, proof=proof, price=price, sale=sale, cat=cat, extra=extra)

# ── Virginia (quarterly xlsx + monthly specials xlsx) ─────────────────────────
VA_WHISKEY_SECTIONS = {"BLENDED WHISKEY", "CANADIAN WHISKY", "IRISH WHISKEY", "SCOTCH WHISKY",
                       "OTHER WHISKEY", "AMERICAN WHISKEY"}
def parse_va(pricelist_bytes, specials_bytes=None):
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(pricelist_bytes), read_only=True, data_only=True)
    out, section = [], None
    for r in wb.active.iter_rows(values_only=True):
        a = r[0]
        if a and all(x is None for x in r[1:]):
            section = str(a).strip(); continue
        if section not in VA_WHISKEY_SECTIONS or not a or a == "Code": continue
        name, size, proof, price = r[1], r[2], r[3], r[9]
        p = money(price)
        if not name or not p: continue
        if NOT_WHISKEY_RX.search(str(name)): continue
        out.append(row("VA", a, name, size_ml(size), num(proof), p, cat=section,
                       closeout=(r[10] == "C")))
    if specials_bytes:
        wb = openpyxl.load_workbook(io.BytesIO(specials_bytes), read_only=True, data_only=True)
        sale = {}
        for r in wb.worksheets[0].iter_rows(values_only=True):
            if r and r[0] and re.match(r"^\d{5,6}$", str(r[0])) and money(r[8]):
                sale[str(r[0]).strip()] = money(r[8])
        for x in out:
            if x["code"] in sale and sale[x["code"]] < x["price"]:
                x["sale"] = sale[x["code"]]
    return out

# ── Michigan (price book xlsx; minimum shelf price) ───────────────────────────
MI_WHISKEY_TYPES = {"STRAIGHT BOURBON", "MISCELLANEOUS WHISKEY", "SCOTCH", "STRAIGHT RYE", "CANADIAN",
                    "IRISH WHISKEY", "AMERICAN BLEND", "TENNESSEE", "BOTTLED IN BOND BOURBON", "STRAIGHT CORN"}
def parse_mi(xlsx_bytes):
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    out = []
    for i, r in enumerate(wb.active.iter_rows(values_only=True)):
        if i == 0: continue
        typ = str(r[0] or "").strip()
        if typ not in MI_WHISKEY_TYPES: continue
        name, p = r[4], money(r[10])
        if not name or not p or NOT_WHISKEY_RX.search(str(name)): continue
        out.append(row("MI", r[3], name, size_ml(r[6]), num(r[5]), p, cat=typ))
    return out

# ── Pennsylvania (quarterly PDF; wine and spirits mixed) ──────────────────────
PA_RX = re.compile(r"^(\d{3,9}) (.+?) ([\d.]+ ?(?:ML|L)) (?:(\d+/\d+/\d+) (\d+/\d+/\d+) )?"
                   r"(?:\$([\d,]+\.\d\d)|\.{5,}) \$([\d,]+\.\d\d)$")
def parse_pa(pdf_text):
    out = []
    for line in pdf_text.splitlines():
        m = PA_RX.match(line.strip())
        if not m: continue
        code, name, size, s1, s2, sale, reg = m.groups()
        if not keep(name): continue
        out.append(row("PA", code, name, size_ml(size), None, money(reg),
                       sale=money(sale) if sale and money(sale) < money(reg) else None))
    return out

# ── North Carolina (quarterly PDF) ────────────────────────────────────────────
NC_RX = re.compile(r"^(\d\d-\d\d\d) (.+?) (\d+[YM]) ([\d.]+) ([\d.]+(?:ML|L)) ([\d,]+\.\d\d) ([\d,]+\.\d\d) "
                   r"([\d,]+\.\d\d)(?: ([\d,]+\.\d\d))?$")
NC_WHISKEY_SECTIONS = re.compile(r"whisk|bourbon|scotch|rye", re.I)
NC_SUPPLIERS = set()
def strip_supplier(s):
    for sup in sorted(NC_SUPPLIERS, key=len, reverse=True):
        if s.startswith(sup + " ") and len(s) > len(sup) + 3:
            return s[len(sup):].strip()
    return s

def parse_nc(pdf_text):
    for line in pdf_text.splitlines():       # learn supplier names from lines that show "(pack)"
        m = re.match(r"^\d\d-\d\d\d (.+?)\(\d+\)", line.strip())
        if m: NC_SUPPLIERS.add(m.group(1).strip())
    out, section = [], ""
    for line in pdf_text.splitlines():
        line = line.strip()
        m = NC_RX.match(line)
        if not m:
            if line and not re.match(r"^(Page |Quarterly|CASE|LESS|CODE|Pricing System)", line) \
               and not re.match(r"^[A-Z][a-z]+ \d+, \d{4}$", line):
                section = line
            continue
        if section.startswith(("Miniatures", "One & Two", "Discontinued")): continue
        code, sup_brand, age, proof, size, cc1, cc2, retail, mxb = m.groups()
        # supplier and brand share a column; supplier ends with "(n)" pack count or a known split
        mm = re.match(r"^(.*?\(\d+\))\s*(.+)$", sup_brand)
        brand = mm.group(2) if mm else strip_supplier(sup_brand)
        if not (NC_WHISKEY_SECTIONS.search(section) or (section.startswith(("Boutique", "North Carolina", "Special Packages"))
                and keep(brand))):
            continue
        if NOT_WHISKEY_RX.search(brand): continue
        out.append(row("NC", code, brand, size_ml(size), num(proof), money(retail), cat=section))
    return out

# ── Utah (monthly PDF; names truncated) ───────────────────────────────────────
UT_RX = re.compile(r"^(\d{6}) (\d+) (\d+) (.+) ([\d,]+\.\d\d) ([\d,]+\.\d\d)(?: ([\d,]+\.\d\d))? ([A-Z]{3}) (.+)$")
UT_STATUS_RX = re.compile(r"^(.*) ([A-Z0-9])(?: (SPA ON|SPA OFF|[A-Z]{2,4} OF?F?N?))?$")
def parse_ut(pdf_text):
    out = []
    for line in pdf_text.splitlines():
        m = UT_RX.match(line.strip())
        if not m: continue
        code, size, pack, pre, cpo, cur, new, cc, cat = m.groups()
        sm = UT_STATUS_RX.match(pre)
        if not sm: continue
        name, status = sm.group(1), sm.group(2)
        if "SPECIAL ORDER" in cat or status == "D": continue
        if not (cat.startswith("WHISKEY") or ("ALLOCATED" in cat and keep(name))): continue
        if "FLAVORED" in cat or NOT_WHISKEY_RX.search(name): continue
        name = re.sub(r"\s*\d+(\.\d+)?\s*m?l\w*$", "", name, flags=re.I)  # trailing "750ml"
        name = re.sub(r"\s+(7|75|750|37|375)$", "", name)                    # truncated size
        out.append(row("UT", code, name, int(size), None, money(new or cur), cat=cat))
    return out

# ── Idaho (monthly PDF) ───────────────────────────────────────────────────────
ID_RX = re.compile(r"^(?:\*+ )?(\d{4,6}) (.+?) (\d{2,4}) ([\d.]+) (\d+) ([\d,]+\.\d\d) ([\d,]+\.\d\d)$")
def parse_id(pdf_text):
    out = []
    for line in pdf_text.splitlines():
        m = ID_RX.match(line.strip())
        if not m: continue
        code, name, size, proof, pack, retail, lic = m.groups()
        p = money(retail)
        if not keep(name) or not p or p >= 9000: continue
        out.append(row("ID", code, name, int(size), num(proof), p))
    return out

# ── Iowa (last-30-days sales CSV; state price to retailers + bottles sold) ────
def parse_ia(csv_text):
    agg = {}
    rd = csv.DictReader(io.StringIO(csv_text))
    for r in rd:
        cat = r.get("category_name", "")
        if not re.search(r"WHISK|BOURBON|SCOTCH|RYE", cat) or "FLAVORED" in cat: continue
        name = r["im_desc"]
        if NOT_WHISKEY_RX.search(name): continue
        k = r["item_no"]
        a = agg.setdefault(k, dict(name=name, size=size_ml(r["bottle_volume_ml"]), cat=cat,
                                   price=money(r["state_bottle_retail"]), date="", sold=0))
        try: a["sold"] += int(float(r["sales_bottles"] or 0))
        except ValueError: pass
        if r["ordered_on"] >= a["date"]:
            a["date"], a["price"] = r["ordered_on"], money(r["state_bottle_retail"])
    return [row("IA", k, re.sub(r"^HA ", "", a["name"]), a["size"], None, a["price"], cat=a["cat"], sold30=a["sold"])
            for k, a in agg.items() if a["price"]]

# ── Oregon (monthly PDF, price list by category) ──────────────────────────────
OR_RX = re.compile(r"^(\w{4,7}) (\d{11}) (?:\S{1,3} )?(.+?) ([\d.]+ (?:ML|L)|LITER) (?:(\d+) YRS? )?([\d.]+) "
                   r"\$([\d,]+\.\d\d) \$([\d,]+\.\d\d)")
OR_WHISKEY_SECTIONS = re.compile(r"WHISK|BOURBON|SCOTCH|RYE|IRISH|CANADIAN|TENNESSEE", re.I)
def parse_or(pdf_text):
    out, section = [], ""
    for line in pdf_text.splitlines():
        line = line.strip()
        m = OR_RX.match(line)
        if not m:
            if line.isupper() and not re.search(r"\d|OREGON LIQUOR|PRICE LIST", line): section = line
            continue
        code, upc, name, size, age, proof, unit, case = m.groups()
        if not OR_WHISKEY_SECTIONS.search(section) or "FLAVORED" in section: continue
        if NOT_WHISKEY_RX.search(name): continue
        size = "1000ML" if size == "LITER" else size
        out.append(row("OR", code, name, size_ml(size), num(proof), money(unit), cat=section))
    return out

# ── Vermont (monthly PDF; names wrap onto a second line) ──────────────────────
VT_RX = re.compile(r"^(\d{6}) (.+?) ((?:\d+/)?[\d.]+(?:ML|L)|LITER) ([\d,]+\.\d\d) ([\d,]+\.\d\d) ([\d,]+\.\d\d) ([\d.]+) (.+)$")
def parse_vt(pdf_bytes):
    import pdfplumber
    out, section, last = [], "", None
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for pg in pdf.pages:
            for ln in pg.extract_text_lines(y_tolerance=1, return_chars=True):
                text = ln["text"].strip()
                if sum("Bold" in c["fontname"] for c in ln["chars"]) > len(ln["chars"]) / 2:
                    section, last = text, None; continue
                m = VT_RX.match(text)
                if m:
                    code, name, size, reg, sale, save, proof, status = m.groups()
                    name = re.sub(r"(\s+(?:\d+/)?[\d.]+(?:ML|L))+$", "", name)
                    if "/" in size: last = None; continue                     # multipacks
                    last = row("VT", code, name, size_ml("1000ML" if size == "LITER" else size),
                               num(proof), money(reg), sale=money(sale) if money(sale) < money(reg) else None,
                               cat=section)
                    if section.startswith("Whiskey"): out.append(last)
                    continue
                # a continuation line holds the rest of the previous name, then the size again
                if last is not None and not re.match(r"^(Vermont 802Spirits|Code |Price$|[A-Z][a-z]+ \d{4}$)", text):
                    extra = re.sub(r"\s*((?:\d+/)?[\d.]+(?:ML|L)|LITER)$", "", text).strip()
                    if extra: last["name"] = f'{last["name"]} {extra}'
                    last = None
    return [r for r in out if not NOT_WHISKEY_RX.search(r["name"])]
