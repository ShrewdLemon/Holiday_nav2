"""AMFI's own daily TER disclosure -> datadump/ter/ter.jsonl + the `ter` table.

WHY AMFI AND NOT THE VENDOR. FinAPI sends an `expenseRatio` on every scheme
record we already fetch, and it is not usable: checked against AMFI's official
figures for all 30 large-cap regular plans it matched the regular-plan TER on 2,
matched the base expense ratio on 8 more, and matched neither on the other 20.
AMFI is the primary source every AMC files into, it publishes both plans, and it
breaks the number into the four components SEBI makes them disclose separately.

WHAT A "TER" IS HERE, because the total looks impossible otherwise:

    ter = ber + brokerage + transaction cost + statutory levies

SEBI's expense cap applies to `ber` alone, so an all-in `ter` above the cap is
normal and not a data error -- quant Large Cap files 1.64 base against 2.89
all-in, the gap being mostly GST and STT. The UI must therefore never call the
all-in figure "expense ratio" without saying what is in it.

THE JOIN IS THE WHOLE PROBLEM. TER rows are keyed by scheme NAME plus AMFI's
own AMC id, with no ISIN anywhere. AMFI's `/api/latest-nav` publishes the whole
universe WITH ISIN, AMC id, category and plan, so it is the bridge: match on
(AMC id, category, normalised name) and read the plan off the same record. Names
still need normalising -- the same scheme is "Motilal Oswal Large Cap Fund" in
one feed and "... Fund Regular Plan" in the other, and Sundaram carries a
"(formerly known as ...)" that AMFI drops on the TER side.

STORAGE IS CHANGE-ONLY. AMFI publishes a row per scheme per calendar day, but a
scheme's fees sit still for months, so storing every day would be ~2,000 rows a
day of almost entirely repeated numbers. `d` is instead the first date we saw a
scheme carrying these figures, and "the TER in force on date X" is the latest row
with d <= X. The file is rewritten sorted rather than appended so that a backfill
of an older month lands in the right place; sorted line-per-scheme text is
something git deltas cheaply.

mf.db is rebuilt from scratch every night, so the committed JSONL is the real
store and the table is a projection of it. load_store() therefore runs before
any network call: a night when AMFI is down still ends with a full table.

    pipeline/.venv/bin/python pipeline/fetch_ter.py [months] [--force]

    months    how many months back from today to sweep (default 1 = this month)
    --force   fetch even if the store was refreshed inside REFRESH_DAYS
"""
import difflib
import json
import os
import re
import sys
import time
from datetime import date, datetime

import requests

from db import connect

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
STORE = os.path.join(ROOT, "datadump", "ter")
JSONL = os.path.join(STORE, "ter.jsonl")
STAMP = os.path.join(STORE, "fetched.json")

BASE = "https://www.amfiindia.com/api"
UA = {"User-Agent": "ara-mf-research/1.0"}
# The server caps a page at 100 whatever you ask for -- do not raise this
# expecting fewer requests, it silently ignores you.
PAGE = 100
SLEEP = 0.25
RETRIES = 3
# A scheme's fees move a few times a year, so a nightly sweep would spend a few
# hundred requests to learn nothing. Weekly keeps the store current to well
# inside the resolution anyone reads it at.
REFRESH_DAYS = 7

# Plan words, the "(formerly known as X)" AMFI carries on one side of the join
# and not the other, and the IDCW payout/reinvestment tails. Order matters:
# the parenthetical has to go before punctuation is flattened.
_FORMERLY = re.compile(r"\(?\s*(formerly|erstwhile)\b[^)]*\)?", re.I)
_TAIL = re.compile(
    r"\b(regular|direct|plan|growth|grow|idcw|dividend|payout|reinvestment|"
    r"re investment|option|of income distribution cum capital withdrawal|"
    r"income distribution cum capital withdrawal)\b")
_GENERIC = re.compile(r"\b(fund|funds|scheme|schemes|mutual)\b")
# AMFI's two feeds disagree on spacing and on how they abbreviate, for the same
# scheme: "ITI Large & Midcap Fund" in one, "ITI Large & Mid Cap Fund" in the
# other; "Invesco India Nifty 50 Exchange Traded Fund" against "... Nifty 50
# ETF"; "Tata S&P BSE Sensex" against "TATA BSE SENSEX". None of these are
# judgement calls, so they are flattened before matching.
_ALIAS = [
    (re.compile(r"\bexchange traded funds?\b"), " etf "),
    (re.compile(r"\b(large|mid|small|multi|flexi|micro)cap\b"), r" \1 cap "),
    (re.compile(r"\bs p\b"), " "),
    (re.compile(r"\b(cumulative|cum)\b"), " "),
]


def norm(name):
    """Scheme name reduced to what both feeds agree on."""
    s = _FORMERLY.sub(" ", name or "").lower()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    for pat, rep in _ALIAS:
        s = pat.sub(rep, s)
    s = _TAIL.sub(" ", s)
    s = _GENERIC.sub(" ", s)
    return " ".join(s.split())


def resolve(index, by_amc, key):
    """Exact match, else the one near-spelling within the same AMC.

    AMFI genuinely disagrees with itself on a handful of names -- "HDFC NIFTY
    Reality Index Fund" against "...Realty...", "Sectors Leaders" against
    "Sector Leaders" -- and no normalisation rule fixes a typo. A close match is
    accepted only when it is UNIQUE within that AMC's own shelf, so a fund can
    never be confused with its sibling.
    """
    if key in index:
        return index[key]
    near = difflib.get_close_matches(key[2], by_amc.get(key[0], ()), n=2, cutoff=0.9)
    if len(near) == 1:
        return index.get((key[0], key[1], near[0])) or index.get(
            next((k for k in index if k[0] == key[0] and k[2] == near[0]), None))
    return None


def get(session, path, **params):
    for attempt in range(RETRIES):
        try:
            r = session.get(f"{BASE}/{path}", params=params, timeout=90, headers=UA)
            r.raise_for_status()
            return r.json()
        except (requests.RequestException, ValueError):
            if attempt == RETRIES - 1:
                raise
            time.sleep(3 * (attempt + 1))


def amfi_universe(session):
    """{isin: {mf, cat, name, plan}} for every scheme AMFI prices.

    One ~5 MB response for the whole universe. Both the growth/payout ISIN and
    the reinvestment ISIN are indexed, because our universe was built from a
    manager export that does not consistently pick the same one.
    """
    rows = []

    def walk(o):
        if isinstance(o, dict):
            if "ISINPrimary" in o:
                rows.append(o)
            else:
                for v in o.values():
                    walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)

    walk(get(session, "latest-nav"))
    out = {}
    for r in rows:
        rec = {"mf": str(r.get("mutualFundId")), "cat": r.get("category"),
               "name": r.get("schemeName"), "plan": r.get("Plan")}
        for k in (r.get("ISINPrimary"), r.get("ISINReinvestment")):
            if k:
                out.setdefault(k, rec)
    return out


def category_ids(session):
    """{'Equity Scheme - Large Cap Fund': 15, ...}

    The TER endpoint wants a numeric sub-category id; every other feed names the
    category in full. Rebuilt each run rather than pinned, because AMFI has added
    categories mid-year before (the MF Lite "Equity Schemes -" vocabulary sits
    alongside the older "Equity Scheme -" one, with different ids for the same
    thing).
    """
    ids = {}
    for top in [t["SchemeCat_Desc"] for t in get(session, "populate-sub-category", type=-1)]:
        for s in get(session, "populate-sub-category", category=top) or []:
            ids[f"{top} - {s['SubCat_Desc']}"] = s["SchemeCat_Id"]
        time.sleep(SLEEP)
    return ids


def fetch_category(session, cat_id, month):
    """Every TER row AMFI holds for one sub-category in one month."""
    rows, page = [], 1
    while True:
        d = get(session, "populate-te-rdata-revised", MF_ID="All", Month=month,
                strCat=cat_id, strType=-1, page=page, pageSize=PAGE)
        rows += d.get("data") or []
        meta = d.get("meta") or {}
        if page >= (meta.get("pageCount") or 0):
            return rows
        page += 1
        time.sleep(SLEEP)


def num(v):
    try:
        return round(float(v), 4)
    except (TypeError, ValueError):
        return None


def side(row, p):
    return {"ber": num(row.get(f"{p}_BER")), "brok": num(row.get(f"{p}_BrokerageCost")),
            "txn": num(row.get(f"{p}_TransactionCost")),
            "lev": num(row.get(f"{p}_StatutoryLevies")), "ter": num(row.get(f"{p}_TER"))}


def load_store():
    """{isin: {date: {'reg': {...}, 'dir': {...}}}} from the committed JSONL."""
    out = {}
    try:
        with open(JSONL) as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    r = json.loads(line)
                except json.JSONDecodeError:
                    continue
                out.setdefault(r["isin"], {})[r["d"]] = {"reg": r.get("reg"), "dir": r.get("dir")}
    except FileNotFoundError:
        pass
    return out


def save_store(store):
    os.makedirs(STORE, exist_ok=True)
    with open(JSONL, "w") as f:
        for isin in sorted(store):
            for d in sorted(store[isin]):
                v = store[isin][d]
                f.write(json.dumps({"isin": isin, "d": d, "reg": v["reg"], "dir": v["dir"]},
                                   separators=(",", ":")) + "\n")


def add(store, isin, d, reg, dr):
    """Record this disclosure only if it says something the store does not.

    Compared against the latest row on or before `d`, so a backfill that walks
    months out of order still collapses to one row per actual change.
    """
    hist = store.setdefault(isin, {})
    prior = [k for k in hist if k <= d]
    if prior:
        last = hist[max(prior)]
        if last["reg"] == reg and last["dir"] == dr:
            return False
    if hist.get(d) == {"reg": reg, "dir": dr}:
        return False
    hist[d] = {"reg": reg, "dir": dr}
    return True


def months_back(n):
    """['08-2026', '07-2026', ...] newest first."""
    y, m, out = TODAY.year, TODAY.month, []
    for _ in range(n):
        out.append(f"{m:02d}-{y}")
        m -= 1
        if m == 0:
            m, y = 12, y - 1
    return out


TODAY = date.today()


def project(con, store):
    """Rewrite the `ter` table from the store. Cheap enough to do wholesale."""
    with con:
        con.execute("DELETE FROM ter")
        con.executemany(
            "INSERT INTO ter(isin,d,r_ber,r_brokerage,r_txn,r_levies,r_ter,"
            "d_ber,d_brokerage,d_txn,d_levies,d_ter) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
            [(isin, d,
              (v["reg"] or {}).get("ber"), (v["reg"] or {}).get("brok"),
              (v["reg"] or {}).get("txn"), (v["reg"] or {}).get("lev"),
              (v["reg"] or {}).get("ter"),
              (v["dir"] or {}).get("ber"), (v["dir"] or {}).get("brok"),
              (v["dir"] or {}).get("txn"), (v["dir"] or {}).get("lev"),
              (v["dir"] or {}).get("ter"))
             for isin, hist in store.items() for d, v in hist.items()])


def stale(force):
    if force:
        return True
    try:
        with open(STAMP) as f:
            got = date.fromisoformat(json.load(f)["fetched"])
    except (OSError, ValueError, KeyError, json.JSONDecodeError):
        return True
    return (TODAY - got).days >= REFRESH_DAYS


def main(nmonths=1, force=False):
    con = connect()
    store = load_store()
    project(con, store)
    print(f"store: {len(store)} schemes, "
          f"{sum(len(v) for v in store.values())} disclosures")

    if not stale(force):
        print(f"refreshed inside {REFRESH_DAYS}d — nothing to fetch (--force overrides)")
        return

    ours = {i for i, in con.execute("SELECT isin FROM schemes")}
    session = requests.Session()
    print("fetching AMFI scheme universe…", flush=True)
    uni = amfi_universe(session)
    mine = {i: uni[i] for i in ours if i in uni}
    print(f"  {len(mine)}/{len(ours)} of our schemes matched to an AMFI record")

    # Only the categories our own universe actually sits in. AMFI holds ~105,
    # and sweeping the debt and hybrid shelves would be thousands of requests
    # for rows no page here can ever show.
    ids = category_ids(session)
    want = {}
    for cat in {r["cat"] for r in mine.values()}:
        if ids.get(cat):
            want[cat] = ids[cat]
        else:
            print(f"  !! no sub-category id for {cat!r} — skipped")

    # (mf id, category, normalised name) -> {plan: isin}. Built from AMFI's own
    # records on both sides, so the only thing being guessed is the spelling.
    index, by_amc = {}, {}
    for isin, r in mine.items():
        k = (r["mf"], r["cat"], norm(r["name"]))
        index.setdefault(k, {})[r["plan"] or "-"] = isin
        by_amc.setdefault(r["mf"], set()).add(k[2])

    added = hit = miss = 0
    for month in months_back(nmonths):
        for cat, cid in sorted(want.items(), key=lambda kv: kv[1]):
            rows = fetch_category(session, cid, month)
            for row in rows:
                key = (str(row.get("MF_ID")), row.get("SchemeCat_Desc"),
                       norm(row.get("Scheme_Name")))
                plans = resolve(index, by_amc, key)
                if not plans:
                    miss += 1
                    continue
                hit += 1
                d = (row.get("TER_Date") or "")[:10]
                reg, dr = side(row, "R"), side(row, "D")
                for isin in plans.values():
                    added += add(store, isin, d, reg, dr)
            print(f"  {month} {cat[:44]:46} {len(rows):6} rows", flush=True)

    save_store(store)
    with open(STAMP, "w") as f:
        json.dump({"fetched": TODAY.isoformat()}, f)
    project(con, store)
    n, = con.execute("SELECT COUNT(DISTINCT isin) FROM ter").fetchone()
    print(f"\n{added} new disclosures | rows joined {hit}, unmatched {miss} | "
          f"{n} schemes now carry a TER")


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    main(int(args[0]) if args else 1, "--force" in sys.argv)
