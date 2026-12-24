"""NSE's price-changing corporate actions (bonus, split, consolidation,
capital reduction, demerger, merger) from its daily PR archive's bc files.

    python -I nse_actions.py fetch <dir> [from YYYY-MM-DD] [to YYYY-MM-DD]
    python -I nse_actions.py build <dir> <out.csv>

fetch saves each weekday's bc file as <dir>/<date>.csv, plus NSE's EQUITY_L.csv
(symbol -> ISIN). One file a day is needed: a bc file lists only about a week
of ex-dates, and a weekly sample missed a third of them. build writes one row
per (symbol, ex-date, purpose), with the ISIN from the repo's live/nse-symbols.csv
or EQUITY_L.csv where known (blank where not: an old symbol since renamed).
"""
import csv, datetime as dt, glob, io, os, re, sys, time, urllib.error, urllib.request, zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "..", "datadump", "holiday-nav")
PR = "https://nsearchives.nseindia.com/archives/equities/bhavcopy/pr/PR{:%d%m%y}.zip"
EQUITY_L = "https://nsearchives.nseindia.com/content/equities/EQUITY_L.csv"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                         "(KHTML, like Gecko) Chrome/128.0 Safari/537.36",
           "Referer": "https://www.nseindia.com/"}
STOP = re.compile(r"BONUS|SPLIT|SUB[- ]?DIV|FACE VALUE|CONSOLIDAT|DEMERGER|ARRANGEMENT|"
                  r"CAPITAL REDUCTION|REDUCTION OF (SHARE )?CAPITAL|MERGER|AMALGAMATION")


def _get(url):
    for _ in range(2):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=HEADERS), timeout=30) as r:
                return r.read()
        except urllib.error.HTTPError as e:
            if e.code == 404:
                return None
        except Exception:
            time.sleep(3)
    return None


def fetch(out, start=dt.date(2023, 1, 2), end=None):
    end = end or dt.date.today()
    os.makedirs(out, exist_ok=True)
    d = start
    while d <= end:
        p = os.path.join(out, f"{d.isoformat()}.csv")
        if d.weekday() < 5 and not os.path.exists(p) and not os.path.exists(p + ".shut"):
            blob, name = _get(PR.format(d)), None
            time.sleep(0.6)
            if blob:
                z = zipfile.ZipFile(io.BytesIO(blob))
                name = next((n for n in z.namelist()
                             if os.path.basename(n).lower().startswith("bc") and n.lower().endswith(".csv")), None)
            if name:
                open(p, "wb").write(z.read(name))
            else:
                open(p + ".shut", "w").close()          # a holiday: no file
        d += dt.timedelta(1)
    eq = _get(EQUITY_L)
    if eq:
        open(os.path.join(out, "EQUITY_L.csv"), "wb").write(eq)


def pdate(s):
    s = (s or "").strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%b-%Y", "%d-%m-%Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def build(src, out):
    sym = {}
    for r in csv.DictReader(open(os.path.join(DATA, "live", "nse-symbols.csv"), encoding="utf-8")):
        sym.setdefault(r["symbol"].strip(), r["isin"].strip())
    eq = os.path.join(src, "EQUITY_L.csv")
    if os.path.exists(eq):
        rows = list(csv.reader(open(eq, encoding="utf-8", errors="replace")))
        k = [x.strip() for x in rows[0]].index("ISIN NUMBER")
        for r in rows[1:]:
            if len(r) > k:
                sym.setdefault(r[0].strip(), r[k].strip())
    seen = {}
    files = sorted(glob.glob(os.path.join(src, "2*.csv"))) + sorted(glob.glob(os.path.join(DATA, "live", "nse-ca", "*.csv")))
    for p in files:
        for r in csv.DictReader(open(p, encoding="utf-8", errors="replace")):
            pu, ex = " ".join((r.get("PURPOSE") or "").upper().split()), pdate(r.get("EX_DT"))
            s = (r.get("SYMBOL") or "").strip()
            if ex and STOP.search(pu):
                seen.setdefault((s, ex, pu), (r.get("SECURITY") or "").strip())
    with open(out, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["symbol", "isin", "company", "ex_date", "purpose"])
        for (s, ex, pu), co in sorted(seen.items(), key=lambda kv: (kv[0][1], kv[0][0])):
            w.writerow([s, sym.get(s, ""), co, ex.isoformat(), pu])
    print(out, len(seen), "actions")


if __name__ == "__main__":
    if sys.argv[1] == "fetch":
        fetch(sys.argv[2], *(dt.date.fromisoformat(a) for a in sys.argv[3:5]))
    else:
        build(sys.argv[2], sys.argv[3])
