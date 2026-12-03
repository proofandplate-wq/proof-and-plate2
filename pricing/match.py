"""Group the same bottle across states.

Conservative on purpose: a wrong merge (two different bottles shown as one)
is worse than a missed merge (the same bottle listed twice), so two names
only merge when their meaningful words match and their numbers (age, proof
labels, years) agree.
"""
import re, statistics
from rapidfuzz import fuzz

ABBR = {
    "bbn": "bourbon", "brbn": "bourbon", "bourb": "bourbon", "borubon": "bourbon", "bour": "bourbon",
    "whsky": "whiskey", "whisky": "whiskey", "whsk": "whiskey", "whis": "whiskey", "wh": "whiskey",
    "strt": "straight", "str": "straight", "stght": "straight",
    "sngl": "single", "sgl": "single", "sb": "single barrel",
    "brl": "barrel", "brrl": "barrel", "bbl": "barrel", "barrels": "barrel",
    "sm": "small", "btch": "batch", "bch": "batch", "res": "reserve", "rsv": "reserve", "resv": "reserve",
    "ky": "kentucky", "kentuky": "kentucky", "tenn": "tennessee", "tn": "tennessee",
    "yr": "year", "yrs": "year", "years": "year", "yo": "year", "old": "", "aged": "",
    "dbl": "double", "dble": "double", "spcl": "special", "sp": "special", "ltd": "limited",
    "ed": "edition", "edtn": "edition", "fp": "full proof", "bp": "barrel proof", "cs": "cask strength",
    "pf": "proof", "prf": "proof", "pr": "proof", "blk": "black", "lbl": "label", "slct": "select",
    "sel": "select", "selct": "select", "orig": "original", "st": "saint", "mt": "mount",
    "bib": "bottled in bond", "bonded": "bottled in bond", "bob": "bottled in bond", "w": "", "and": "", "the": "", "of": "",
    "co": "", "company": "", "distillery": "", "distilling": "", "distillers": "", "brand": "",
    "malt": "malt", "scotch": "scotch", "jd": "jack daniels", "ow": "old weller",
}
# words that describe a style rather than identify a bottle
# Rye, wheat, malt and corn are NOT noise: they separate e.g. Woodford Bourbon from Woodford Rye.
NOISE = {"bourbon", "whiskey", "straight", "kentucky", "tennessee", "american", "sour", "mash",
         "sipping", "proof", "year", "edition", "series", "ha"}
# For Scotch / Irish / Japanese / Canadian, style words describe the category, not the bottle
IMPORT_NOISE = {"scotch", "singlemalt", "single", "malt", "blended", "irish", "canadian", "japanese", "islay",
                "speyside", "highland", "lowland", "campbeltown", "suntory"}
IMPORT_RX = re.compile(r"scotch|single malt|irish|japan|canad|islay|speyside|highland|whisky", re.I)
PICK_RX = re.compile(r"\b(btb|psb|sbs|barrel select|sazerac barrel select|fwgs exclusive|personal selection|"
                     r"private barrel|private selection|store pick|buy the barrel|barrel pick|"
                     r"distillers? pick|private select|ncabc|nc abc|selected by)\b", re.I)

def tokens(name):
    s = name.lower()
    s = re.sub(r"\([^)]*\)", " ", s)                       # (BTB) (LOCAL-ID) etc.
    s = re.sub(r"\bs/b\b", " single barrel ", s)
    s = re.sub(r"\bsbs\b", " single barrel select ", s)
    s = s.replace("&", " and ").replace("'", "").replace("’", "").replace(".", " ")
    s = re.sub(r"(\d+)\s*(y|yr|yrs|year|years|yo)\b", r"\1 year", s)
    s = re.sub(r"(\d+)\s*(pf|proof)\b", r"\1 proof", s)
    s = re.sub(r"\b\d+(\.\d+)?\s*(ml|l)\b", " ", s)          # sizes inside names
    s = re.sub(r"[^a-z0-9 ]", " ", s)
    out = []
    for t in s.split():
        t = ABBR.get(t, t)
        out.extend(t.split())
    # strip plural s for long words (barrels/reserves)
    out = [t[:-1] if len(t) > 4 and t.endswith("s") and not t.endswith("ss") else t for t in out]
    # phrases that identify a specific bottle are kept as single tokens so they are never treated as filler
    s = " ".join(out)
    for a, b in (("barrel proof", "barrelproof"), ("cask strength", "caskstrength"), ("full proof", "fullproof"),
                 ("single barrel", "singlebarrel"), ("small batch", "smallbatch"), ("bottled in bond", "bib"),
                 ("double oak", "doubleoak"), ("single malt", "singlemalt"), ("single cask", "singlecask")):
        s = re.sub(rf"\b{a}\b", b, s)
    s = s.replace("doubleoaked", "doubleoak")
    return s.split()

def core(name, cat=""):
    ts = tokens(name)
    noise = NOISE | IMPORT_NOISE if IMPORT_RX.search(f"{name} {cat}") else NOISE
    return [t for t in ts if t not in noise]

def numbers(ts):
    # years (2024) and ages count; proof values handled separately
    return {t for t in ts if t.isdigit()}

class Product:
    __slots__ = ("rows", "core", "nums", "size", "proof", "pick")
    def __init__(self, r):
        self.rows = [r]; ts = tokens(r["name"])
        self.core = set(core(r["name"], r["cat"])); self.nums = numbers(ts)
        self.size = r["size_ml"]; self.proof = r["proof"]; self.pick = bool(PICK_RX.search(r["name"]))

def compatible(p, r, rcore, rnums, rpick):
    if p.size != r["size_ml"] or p.pick != rpick: return 0
    if any(x["state"] == r["state"] for x in p.rows): return 0     # one listing per state
    if p.proof and r["proof"] and abs(p.proof - r["proof"]) > 1.0 and p.core != rcore: return 0
    # numbers must agree, ignoring a number that is just the proof
    proofs = [x for x in (p.proof, r["proof"]) if x]
    isproof = lambda n: any(abs(float(n) - pr) < 0.6 for pr in proofs)
    pn = {n for n in p.nums if not isproof(n)}
    rn = {n for n in rnums if not isproof(n)}
    if r["state"] == "UT" and len(r["name"]) >= 26:
        if not rn <= pn: return 0                            # truncated names lose trailing words
    elif pn != rn: return 0
    if not p.core or not rcore: return 0
    if p.core == rcore: return 100
    # otherwise allow only spelling differences: same number of words, near-identical text
    score = 0
    if len(p.core) == len(rcore):
        a, b = " ".join(sorted(p.core)), " ".join(sorted(rcore))
        score = fuzz.ratio(a, b)
    if r["state"] == "UT" and len(r["name"]) >= 26:
        # Utah cuts names at ~30 characters, so its name may be missing its last word
        if len(rcore) >= 2 and rcore <= p.core and len(p.core - rcore) <= 1: score = max(score, 93)
    return score

def group(rows, threshold=92):
    order = {"VA": 0, "NC": 1, "PA": 2, "VT": 3, "ID": 4, "OR": 5, "MI": 6, "IA": 7, "UT": 8}   # cleanest names first
    rows = sorted(rows, key=lambda r: order.get(r["state"], 9))
    by_size = {}
    for r in rows:
        if not r["size_ml"] or not r["price"]: continue
        rc = set(core(r["name"], r["cat"])); rn = numbers(tokens(r["name"])); rp = bool(PICK_RX.search(r["name"]))
        best, bs = None, 0
        for p in by_size.get(r["size_ml"], []):
            s = compatible(p, r, rc, rn, rp)
            if s > bs: best, bs = p, s
        if best and bs >= threshold:
            best.rows.append(r)
            if not best.proof and r["proof"]: best.proof = r["proof"]
        else:
            by_size.setdefault(r["size_ml"], []).append(Product(r))
    products = [p for ps in by_size.values() for p in ps]
    return split_outliers(products)

def split_outliers(products):
    """A listing priced far from the others in its group is probably a different bottle
    that slipped through matching; give it its own entry instead of distorting the range."""
    out = []
    for p in products:
        retail = [x for x in p.rows if x["state"] != "IA"]
        if len(retail) >= 3:
            med = statistics.median(x["price"] for x in retail)
            bad = [x for x in retail if not (0.6 * med <= x["price"] <= 1.6 * med)]
            for x in bad:
                p.rows.remove(x); out.append(Product(x))
        if len(retail) == 2:
            a, b = sorted(x["price"] for x in retail)
            if b > 1.7 * a:   # can't tell which is right; split both
                x = max(retail, key=lambda x: x["price"]); p.rows.remove(x); out.append(Product(x))
        out.append(p)
    return out
