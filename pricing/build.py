"""Monthly bottle-price build for proofandplate.com.

  python pricing/build.py            # fetch every state live, build public/data/bottle-prices.json
  python pricing/build.py --raw DIR  # build from already-downloaded files (testing)

Each state is fetched independently. If a state fails (site down, file moved,
format changed) its last good data in pricing/cache/ is reused and flagged as
stale, and the script exits non-zero at the end so GitHub emails a failure
notice. States that publish quarterly simply return the same file until the
next one appears.
"""
import argparse, datetime as dt, io, json, os, re, statistics, sys, traceback, zipfile
sys.path.insert(0, os.path.dirname(__file__))
import parsers, match

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CACHE = os.path.join(ROOT, "pricing", "cache")
OUT = os.path.join(ROOT, "public", "data", "bottle-prices.json")
HISTORY = os.path.join(ROOT, "pricing", "history.json")
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/124 Safari/537.36"}

STATES = {
    "VA": dict(name="Virginia", kind="retail", cadence="Quarterly list + monthly sales",
               page="https://www.abc.virginia.gov/products/products-faqs/product-downloads"),
    "NC": dict(name="North Carolina", kind="retail", cadence="Quarterly",
               page="https://www.abc.nc.gov/pricing/liquorquarterly"),
    "PA": dict(name="Pennsylvania", kind="retail", cadence="Quarterly",
               page="https://www.pa.gov/agencies/lcb/about-us/reports-and-publications/quarterly-price-listing.html"),
    "MI": dict(name="Michigan", kind="minimum", cadence="Quarterly book, monthly changes",
               page="https://www.michigan.gov/lara/bureau-list/lcc/spirits-price-book-info"),
    "UT": dict(name="Utah", kind="retail", cadence="Monthly",
               page="https://abs.utah.gov/vendors/monthly-price-books/"),
    "ID": dict(name="Idaho", kind="retail", cadence="Monthly",
               page="https://liquor.idaho.gov/"),
    "OR": dict(name="Oregon", kind="retail", cadence="Monthly",
               page="https://www.oregon.gov/olcc/liquor/pages/default.aspx"),
    "VT": dict(name="Vermont", kind="retail", cadence="Monthly list + monthly sales",
               page="https://www.802spirits.com/"),
    "IA": dict(name="Iowa", kind="wholesale", cadence="Monthly (last 30 days of sales)",
               page="https://data.iowa.gov/catalog/dataset/1075"),
}

# ── fetching ──────────────────────────────────────────────────────────────────
def get(url, timeout=300):
    import requests
    r = requests.get(url, headers=UA, timeout=timeout); r.raise_for_status(); return r

def page_links(url, pattern):
    """Links on a page whose href matches pattern (rendered with a real browser,
    since some of these sites build their link lists with JavaScript)."""
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        b = p.chromium.launch(); pg = b.new_page(user_agent=UA["User-Agent"])
        pg.goto(url, timeout=90000, wait_until="domcontentloaded"); pg.wait_for_timeout(3000)
        ls = pg.eval_on_selector_all("a[href]", "els=>els.map(e=>e.href)"); b.close()
    seen, out = set(), []
    for h in ls:
        if re.search(pattern, h, re.I) and h not in seen: seen.add(h); out.append(h)
    if not out: raise RuntimeError(f"no link matching {pattern!r} on {url}")
    return out

def pdf_text(data):
    import pdfplumber
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        return "\n".join((p.extract_text() or "") for p in pdf.pages)

def first_date(text, rx, fmt):
    m = re.search(rx, text)
    if not m: return None
    try: return dt.datetime.strptime(m.group(1), fmt).date().isoformat()
    except ValueError: return None

def fetch_va(raw=None):
    if raw:
        pl, sp, url = open(f"{raw}/va_pricelist.xlsx", "rb").read(), open(f"{raw}/va_specials.xlsx", "rb").read(), ""
    else:
        links = page_links(STATES["VA"]["page"], r"\.xlsx")
        url = next(h for h in links if "price-list" in h)
        pl = get(url).content
        sp = next((get(h).content for h in links if "special" in h), None)
    rows = parsers.parse_va(pl, sp)
    m = re.search(r"price-list-(\w+)-+(\w+)-(\d{4})", url)
    eff = f"{m.group(1).title()}–{m.group(2).title()} {m.group(3)}" if m else None
    return rows, dict(url=url, effective=eff)

def fetch_mi(raw=None):
    if raw: data, url = open(f"{raw}/mi_pricebook.xlsx", "rb").read(), "/11-1-26-PRICE-BOOK"
    else:
        url = page_links(STATES["MI"]["page"], r"PRICE-BOOK-EXCEL")[0]; data = get(url).content
    m = re.search(r"/(\d+)-(\d+)-(\d+)-PRICE-BOOK", url, re.I)
    eff = dt.date(2000 + int(m.group(3)), int(m.group(1)), int(m.group(2))).isoformat() if m else None
    return parsers.parse_mi(data), dict(url=url, effective=eff)

def fetch_pa(raw=None):
    if raw: data, url = open(f"{raw}/pa_pricelist.pdf", "rb").read(), "CRO000002_Report_20261001.pdf"
    else:
        links = page_links(STATES["PA"]["page"], r"CRO000002_Report_\d{8}\.pdf")
        url = max(links, key=lambda h: re.search(r"(\d{8})\.pdf", h).group(1)); data = get(url).content
    d = re.search(r"(\d{8})\.pdf", url).group(1)
    return parsers.parse_pa(pdf_text(data)), dict(url=url, effective=f"{d[:4]}-{d[4:6]}-{d[6:]}")

def fetch_nc(raw=None):
    if raw: data, url = open(f"{raw}/nc_pricelist.pdf", "rb").read(), ""
    else:
        url = page_links(STATES["NC"]["page"], r"/pricing/[^/]*price-list[^/]*/open")[0]; data = get(url).content
    t = pdf_text(data)
    return parsers.parse_nc(t), dict(url=url, effective=first_date(t, r"\n([A-Z][a-z]+ \d{1,2}, \d{4})\n", "%B %d, %Y"))

def fetch_ut(raw=None):
    if raw: data, url = open(f"{raw}/ut_pricelist.pdf", "rb").read(), ""
    else:
        url = page_links(STATES["UT"]["page"], r"AlphaPriceList.*\.pdf")[0]; data = get(url).content
    t = pdf_text(data)
    return parsers.parse_ut(t), dict(url=url, effective=first_date(t, r"Effective: ([A-Z][a-z]+ \d{1,2}, \d{4})", "%B %d, %Y"))

def fetch_id(raw=None):
    if raw: data, url = open(f"{raw}/id_pricebook.pdf", "rb").read(), ""
    else:
        # Idaho posts a monthly book named MMYY-Price-Book-Alpha.pdf, uploaded a month or two early.
        # It isn't linked from a stable page, so try the likely locations, newest first.
        import requests
        today = dt.date.today(); data = url = None
        for ahead in (1, 0):
            y, m = today.year + (today.month - 1 + ahead) // 12, (today.month - 1 + ahead) % 12 + 1
            for back in (1, 2, 0, 3):
                uy, um = y + (m - 1 - back) // 12, (m - 1 - back) % 12 + 1
                u = f"https://liquor.idaho.gov/wp-content/uploads/{uy}/{um:02d}/{m:02d}{y % 100:02d}-Price-Book-Alpha.pdf"
                r = requests.get(u, headers=UA, timeout=120)
                if r.status_code == 200 and r.content[:4] == b"%PDF": data, url = r.content, u; break
            if data: break
        if not data: raise RuntimeError("Idaho price book not found at the usual locations")
    t = pdf_text(data)
    return parsers.parse_id(t), dict(url=url, effective=first_date(t, r"Effective (\d\d/\d\d/\d\d)", "%m/%d/%y"))

def fetch_or(raw=None):
    url = "https://www.olcc.state.or.us/pdfs/category_price_list.pdf"
    data = open(f"{raw}/or_category.pdf", "rb").read() if raw else get(url).content
    t = pdf_text(data)
    eff = first_date(t, r"Price List by Category\n([A-Z][a-z]+ \d{4})", "%B %Y")
    return parsers.parse_or(t), dict(url=url, effective=eff)

def fetch_vt(raw=None):
    if raw: data, url = open(f"{raw}/vt_complete.pdf", "rb").read(), ""
    else:
        # Vermont posts each month's list on a page named after the month, e.g.
        # /document/october-2026-802spirits-complete-price-list; try the newest first.
        today = dt.date.today(); data = url = None
        for back in range(0, 4):
            y, m = today.year + (today.month - 1 - back) // 12, (today.month - 1 - back) % 12 + 1
            page = f"https://www.802spirits.com/document/{dt.date(y, m, 1):%B}-{y}-802spirits-complete-price-list".lower()
            try:
                url = page_links(page, r"CompletePriceList.*\.pdf")[0]; data = get(url).content; break
            except Exception:
                continue
        if not data: raise RuntimeError("Vermont complete price list not found for the last four months")
    rows = parsers.parse_vt(data)
    t = pdf_text(data)
    m = re.search(r"Complete Price List\n([A-Z][a-z]+ \d{4})", t)
    eff = dt.datetime.strptime(m.group(1), "%B %Y").date().isoformat() if m else None
    return rows, dict(url=url, effective=eff)

def fetch_ia(raw=None):
    if raw: text = open(f"{raw}/ia_30d_whiskey.csv").read(); url = ""
    else:
        url = "https://idh-be.iowa.gov/api/v1/datasets/1075/rows.csv"
        z = zipfile.ZipFile(io.BytesIO(get(url, timeout=900).content))
        text = z.read(z.namelist()[0]).decode("utf-8", "replace")
    rows = parsers.parse_ia(text)
    dates = re.findall(r",(\d{4}-\d\d-\d\d),", text)
    return rows, dict(url=STATES["IA"]["page"], effective=max(dates) if dates else None)

FETCHERS = dict(VA=fetch_va, NC=fetch_nc, PA=fetch_pa, MI=fetch_mi, UT=fetch_ut, ID=fetch_id,
                OR=fetch_or, VT=fetch_vt, IA=fetch_ia)

# ── shaping the output ────────────────────────────────────────────────────────
SMALL = {"Of", "The", "And", "In", "On", "A", "For", "With", "De", "Du", "La", "Le", "Da", "Y"}
def tidy(name, state):
    n = re.sub(r"\s*\((?:PSB|BTB|LOCAL[^)]*|NCABC[^)]*)\)", "", name).strip()
    if state in ("MI", "UT", "ID", "IA", "OR") or n.isupper():
        words = []
        for i, w in enumerate(n.lower().split()):
            if re.match(r"^\d+(yr|y)$", w): w = re.sub(r"(yr|y)$", " Year", w)
            elif re.match(r"^[a-z]\.([a-z]\.)+$", w): w = w.upper()
            else:
                w = w.capitalize()
                if i and w in SMALL: w = w.lower()
            words.append(w)
        n = " ".join(words)
        n = re.sub(r"\bBbn\b", "Bourbon", n); n = re.sub(r"\bSngl\b", "Single", n)
        n = re.sub(r"\bBrr?l\b", "Barrel", n); n = re.sub(r"\bStrt\b", "Straight", n)
        n = re.sub(r"\bS/b\b", "Single Barrel", n); n = re.sub(r"\bSbs\b", "Single Barrel Select", n)
    n = re.sub(r"(\d+)\s*Y\b", r"\1 Year", n)
    n = re.sub(r"\s*-\s*(\d+ Year)", r" \1", n)
    return re.sub(r"\s+", " ", n).strip(" -")

def style(rows):
    t = " ".join(f'{r["name"]} {r["cat"]}' for r in rows).lower()
    if re.search(r"tennessee|jack daniel|dickel|uncle nearest", t): return "Tennessee"
    if re.search(r"japan|suntory|yamazaki|hibiki|hakushu|nikka|toki|mars ", t): return "Japanese"
    if re.search(r"scotch|islay|speyside|highland|glen|macallan|laphroaig|lagavulin|ardbeg|talisker|"
                 r"balvenie|dalmore|johnnie walker|chivas|oban|bowmore|bruichladdich", t): return "Scotch"
    if re.search(r"irish|jameson|redbreast|bushmills|tullamore|powers|teeling|green spot|yellow spot", t): return "Irish"
    if re.search(r"canad|crown royal|lot no\. 40|pike creek|forty creek", t): return "Canadian"
    names = " ".join(r["name"] for r in rows).lower()
    if re.search(r"\brye\b", names) and not re.search(r"bourbon\s*x\s*rye|bourbon", names): return "Rye"
    if re.search(r"\bwheat whiske?y\b", names): return "Wheat"
    if re.search(r"bourbon|bbn", t): return "Bourbon"
    if re.search(r"\brye\b", t): return "Rye"
    return "Other"

def build(raw=None, only=None):
    os.makedirs(CACHE, exist_ok=True)
    today = dt.date.today().isoformat()
    rows, sources, failed = [], {}, []
    for st, fn in FETCHERS.items():
        if only and st not in only: continue
        cache = os.path.join(CACHE, f"{st}.json")
        try:
            r, meta = fn(raw)
            if len(r) < 100: raise RuntimeError(f"only {len(r)} whiskey rows parsed; format may have changed")
            meta.update(fetched=today, rows=len(r), stale=False)
            json.dump(dict(rows=r, meta=meta), open(cache, "w"))
            print(f"{st}: {len(r)} rows  effective {meta.get('effective')}")
        except Exception as e:
            traceback.print_exc(); failed.append(st)
            if not os.path.exists(cache): print(f"{st}: FAILED, no cache"); continue
            c = json.load(open(cache)); r, meta = c["rows"], c["meta"]; meta["stale"] = True
            print(f"{st}: FAILED, using cached data from {meta.get('fetched')}")
        rows += r
        sources[st] = dict(STATES[st], **{k: meta.get(k) for k in ("url", "effective", "fetched", "rows", "stale")})

    products = match.group(rows)
    history = json.load(open(HISTORY)) if os.path.exists(HISTORY) else {}
    month = today[:7]
    seen_ids = set()
    out, order = [], {"VA": 0, "NC": 1, "PA": 2, "VT": 3, "ID": 4, "OR": 5, "MI": 6, "UT": 7, "IA": 8}
    for p in products:
        if p.size < 375: continue
        retail = [x for x in p.rows if x["state"] != "IA"]
        ia = next((x for x in p.rows if x["state"] == "IA"), None)
        if not retail: continue          # Iowa alone has no shelf price to show
        best = min(p.rows, key=lambda x: order[x["state"]])
        prices = sorted(x["price"] for x in retail)
        pid = re.sub(r"[^a-z0-9]+", "-", f'{" ".join(sorted(match.core(best["name"], best["cat"])))} {p.size} {"pick" if p.pick else ""}').strip("-")
        if pid in seen_ids: pid = f'{pid}-{best["state"].lower()}{best["code"]}'
        seen_ids.add(pid)
        e = dict(id=pid, n=tidy(best["name"], best["state"]), sz=p.size, pf=p.proof, t=style(p.rows),
                 s={x["state"]: ([x["price"], x["sale"]] if x["sale"] else [x["price"]]) for x in retail})
        if p.pick: e["pk"] = 1
        if prices:
            e["lo"], e["hi"], e["md"] = prices[0], prices[-1], round(statistics.median(prices), 2)
            h = history.setdefault(pid, {}); h[month] = e["md"]
            prev = sorted(k for k in h if k < month)
            if prev and h[prev[-1]] and abs(h[prev[-1]] - e["md"]) >= 0.5:
                e["chg"] = round(e["md"] - h[prev[-1]], 2); e["since"] = prev[-1]
        if ia:
            e["ia"] = [ia["price"], ia["extra"].get("sold30", 0)]
        out.append(e)
    out.sort(key=lambda e: (-len(e["s"]), e["n"].lower()))
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    json.dump(dict(updated=today, sources=sources, products=out), open(OUT, "w"), separators=(",", ":"))
    # keep two years of monthly medians
    for k in history: history[k] = {m: v for m, v in sorted(history[k].items())[-24:]}
    json.dump(history, open(HISTORY, "w"), separators=(",", ":"))
    multi = sum(1 for e in out if len(e["s"]) >= 2)
    print(f"products: {len(out)}  in 2+ states: {multi}  failed: {failed or 'none'}")
    return failed

if __name__ == "__main__":
    ap = argparse.ArgumentParser(); ap.add_argument("--raw"); ap.add_argument("--only", nargs="*")
    a = ap.parse_args()
    failed = build(a.raw, a.only)
    sys.exit(1 if failed else 0)
