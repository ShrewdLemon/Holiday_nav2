"""One fund's working-file inputs as JSON, and the workbook built back from them.

Asked for, Oct-2026: the Holiday NAV tile shows the Summary only, and builds
the full working file (every figure a formula; holiday_nav_working_xlsx) only
when someone asks for it. It is built in the asker's browser, by this module
running under Pyodide: the site has no server to build it on, and building
the 492 funds' workbooks every night (80 s and 14 MB each) on GitHub's runners
would cost more Actions minutes than the repo has.

dump() is the nightly's half (holiday_nav_site.build writes one bundle a fund
to data/inputs/<ISIN>.json.gz): exactly what holiday_nav_batch.write_workbook
takes -- each period's h.Inputs, Portfolio rows, flow sources and corporate
action texts (holiday_nav_batch.workbook_parts) -- with the price book cut to
the fund's own shares. build() is the browser's half: load() puts the same
objects back and write_workbook writes the same workbook the batch writes on
a desk (test_holiday_nav_bundle checks that, cell by cell).

Nothing here reads a file but the bundle, so the browser needs only the
engine's modules (holiday_nav, holiday_nav_batch, holiday_nav_csv,
holiday_nav_working_xlsx, this one) and openpyxl.
"""
import dataclasses
import datetime as dt
import gzip
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import holiday_nav as h                                       # noqa: E402

# 2 (Oct-2026): a period is named by its key ("2023-2024"), its last day
# cut_of(key, end), in place of a portfolio sheet run to `end`
# 3 (Oct-2026): Inputs.pending, the corporate actions that keep a share from
# being rebased after a month without a close; a builder without it would
# rebase a share the page does not
# 4 (Oct-2026): Inputs.standin, Piramal Finance valued at Piramal Enterprises'
# last close until it lists; a builder without it would value the stake at
# nothing, and the bundle carries Piramal Enterprises' closes for it
# 5 (Dec-2026): Inputs.merger_whole_shares and Inputs.rebase_into_holdings,
# the Saved-format workbook's merger rounding and mid-run rebase. The batch
# turned both on (holiday_nav_batch.inputs_for) without the bundle carrying
# them, so the workbook a reader built in the browser ran the method from
# before -- fractional merger shares, a rebase spread into cash -- while the
# desk's own ran the new one: two different holiday NAVs for one fund, which
# test_holiday_nav_bundle exists to catch. A builder of 4 reading a bundle of
# 5 would drop them the same way, hence the bump. standin stays in the format
# for now, though the batch no longer sets one.
VERSION = 5
# A run looks a price up on day 0 (with LOOKBACK_DAYS of grace) and after;
# keep a month before the earliest day 0 so nothing it asks for is cut away.
PRICE_MARGIN_DAYS = 31


def _d(x):
    return x.isoformat() if isinstance(x, dt.date) else x


def _date(s):
    return dt.date.fromisoformat(s) if s else None


def _ca(ca):
    return {k: _d(v) for k, v in dataclasses.asdict(ca).items()}


def _inputs(inp):
    if inp.day0_swaps or inp.splits_in_prices:
        # the batch never sets either (holiday_nav_batch.inputs_for); a run that
        # did would need them carried too, so refuse rather than drop them
        raise ValueError("day0_swaps / splits_in_prices are not carried in a bundle")
    return dict(fund=inp.fund, day0=inp.day0.isoformat(),
                lines=[dataclasses.asdict(ln) for ln in inp.lines],
                series=[[d.isoformat(), x.nav, x.aum, x.flow] for d, x in sorted(inp.series.items())],
                expense_ratio=[[y, m, v] for (y, m), v in sorted(inp.expense_ratio.items())],
                dividends={i: [[d.isoformat(), v] for d, v in sorted(s.items())] for i, s in inp.dividends.items()},
                corporate_actions=[_ca(ca) for ca in inp.corporate_actions],
                pending={i: [d.isoformat() for d in ds] for i, ds in inp.pending.items()},
                standin={i: [old, ratio, since.isoformat()] for i, (old, ratio, since) in inp.standin.items()},
                **{k: getattr(inp, k) for k in ("dividends_by", "file_prices", "manager_method",
                                                 "strike_unlisted_at_first_close", "shares_rounding",
                                                 "day0_whole_shares", "day0_published", "day1_roundup", "day0_aum",
                                                 "new_cash_grows", "demerger_split", "merger_whole_shares",
                                                 "rebase_into_holdings")})


def dump(book, scheme_isin, end):
    """The bundle (a JSON-able dict) for one fund to `end`, or None if no
    period of it can be run."""
    import holiday_nav_batch as b
    parts = b.workbook_parts(book, scheme_isin, end)
    if not parts:
        return None
    want = set()
    for _, inp, port, _, _ in parts:
        want |= {ln.isin for ln in inp.lines if ln.isin} | {p["isin"] for p in port if p["isin"]}
        for ca in inp.corporate_actions:
            want |= {ca.isin, ca.new} - {None}
        # the old company whose close a stand-in repeats, which a Sept-2025
        # portfolio holding Piramal Finance does not itself hold
        want |= {old for old, _, _ in inp.standin.values()}
    since = min(inp.day0 for _, inp, _, _, _ in parts) - dt.timedelta(days=PRICE_MARGIN_DAYS)
    prices = {}
    for isin in sorted(want):
        if isin in book.prices:
            ds, cs = book.prices._d[isin]
            keep = [(d, c) for d, c in zip(ds, cs) if d >= since]
            prices[isin] = dict(d=[d.isoformat() for d, _ in keep], c=[c for _, c in keep])
    rules = parts[0][1].rules
    return dict(version=VERSION, isin=scheme_isin, end=end.isoformat(),
                rules={k: [r.treatment, r.only_if_unpriced] for k, r in rules.items()},
                market_days=sorted(d.isoformat() for d in parts[0][1].market_days if d >= since),
                prices=prices,
                periods=[dict(key=key, inputs=_inputs(inp), port=port,
                              src=[[d.isoformat(), t] for d, t in sorted(src.items())],
                              ca_info=[[k[0], k[1], k[2], v] for k, v in sorted(info.items())])
                         for key, inp, port, src, info in parts])


def write(bundle, path):
    """Gzipped JSON at `path`, put there only once it is whole: a bundle that
    failed half way through (a value JSON cannot hold) must not be left to be
    published as a file the browser chokes on."""
    tmp = os.fspath(path) + ".part"
    try:
        with gzip.open(tmp, "wt", encoding="utf-8") as fh:
            json.dump(bundle, fh, separators=(",", ":"))
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def load(bundle):
    """(end, [(period key, h.Inputs, port, src, info)]): workbook_parts, back."""
    prices = h.PriceBook({i: dict(zip(map(dt.date.fromisoformat, p["d"]), p["c"]))
                          for i, p in bundle["prices"].items()})
    rules = {k: h.Rule(t, o) for k, (t, o) in bundle["rules"].items()}
    md = frozenset(map(dt.date.fromisoformat, bundle["market_days"]))
    parts = []
    for p in bundle["periods"]:
        x = p["inputs"]
        inp = h.Inputs(
            fund=x["fund"], day0=_date(x["day0"]), lines=[h.Line(**ln) for ln in x["lines"]], prices=prices,
            series={_date(d): h.Day(nav=nav, aum=aum, flow=flow) for d, nav, aum, flow in x["series"]},
            expense_ratio={(y, m): v for y, m, v in x["expense_ratio"]},
            dividends={i: {_date(d): v for d, v in s} for i, s in x["dividends"].items()},
            rules=rules, market_days=md,
            corporate_actions=[h.CorporateAction(**{**ca, "ex": _date(ca["ex"]), "listed": _date(ca["listed"])})
                               for ca in x["corporate_actions"]],
            pending={i: [_date(d) for d in ds] for i, ds in x["pending"].items()},
            standin={i: (old, ratio, _date(since)) for i, (old, ratio, since) in x["standin"].items()},
            **{k: x[k] for k in ("dividends_by", "file_prices", "manager_method", "strike_unlisted_at_first_close",
                                 "shares_rounding", "day0_whole_shares", "day0_published", "day1_roundup",
                                 "day0_aum")},
            # a bundle written before this field leaves it to the Assumptions, as the run then did
            new_cash_grows=x.get("new_cash_grows"), demerger_split=x.get("demerger_split", False),
            merger_whole_shares=x.get("merger_whole_shares", False),
            rebase_into_holdings=x.get("rebase_into_holdings", False))
        src = {_date(d): t for d, t in p["src"]}
        info = {(a, b_, c): v for a, b_, c, v in p["ca_info"]}
        parts.append((p["key"], inp, p["port"], src, info))
    return _date(bundle["end"]), parts


class StaleBundle(ValueError):
    """The bundle is of another build than the engine reading it."""


def build(bundle_bytes, out, engine_build=None):
    """The browser's entry point: gzipped bundle bytes -> the workbook at
    `out`. Returns the file name the download should carry. `engine_build`
    is the stamp of the engine doing the reading (data/engine/build.json);
    a bundle of another build is refused rather than read with code it was
    not written for."""
    import holiday_nav_batch as b
    # Gzipped as written (write()); taken plain too, in case a store or a proxy
    # on the way ever serves it with Content-Encoding: gzip and the browser
    # hands over the bytes already unpacked.
    raw = bytes(bundle_bytes)
    bundle = json.loads(gzip.decompress(raw) if raw[:2] == b"\x1f\x8b" else raw)
    # The build stamp first: during a publish, the engine and the bundles are
    # synced one file at a time, and a bundle of the night before met by
    # tonight's engine is "updated a moment ago, ask again" (StaleBundle) --
    # also when the format changed between the two, as VERSION 1 -> 2 did.
    if engine_build is not None and bundle.get("generated") != engine_build:
        raise StaleBundle(f"stale: bundle of {bundle.get('generated')}, engine of {engine_build}")
    if bundle.get("version") != VERSION:
        raise ValueError(f"bundle version {bundle.get('version')}, this builder reads {VERSION}")
    end, parts = load(bundle)
    b.write_workbook(parts, out, end)
    fund = parts[0][1].fund
    last = max(b.cut_of(p[0], end) for p in parts)          # the periods' end, not the price file's
    return f"Holiday_NAV_{b.safe(fund)}_{min(p[1].day0 for p in parts):%b%y}-{last:%b%y}.xlsx"
