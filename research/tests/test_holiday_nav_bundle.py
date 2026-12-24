"""holiday_nav_bundle: what the Holiday NAV tile hands the reader's browser is what the desk's workbook is built from.

The browser builds the working file from a bundle (holiday_nav_bundle.build); the desk builds it from the Book
(holiday_nav_batch.workbook). The two are the same workbook only if load(dump()) gives back the same inputs, so
this checks every field of every period for a real fund, and the price book on every day a run can ask for.
The full workbook written both ways was compared part by part when this was built (Oct-2026: identical but for
the timestamp, and identical cell by cell when one side was built in Chromium under Pyodide); writing it takes
80 s, too long for every CI run.
"""
import dataclasses
import datetime as dt
import gzip
import json
import os
import sys

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "pipeline"))
import holiday_nav_batch as b                              # noqa: E402
import holiday_nav_bundle as hb                            # noqa: E402

# Mahindra Manulife Mid Cap: four periods, a demerger, the manager's flows,
# and Piramal Enterprises merged into Piramal Finance during 2023-2026 and
# 2024-2025 -- applied on Piramal Finance's first close, in whole shares, the
# Saved-format workbook's way (Dec-2026), so the bundle has to carry
# Inputs.merger_whole_shares for the browser's workbook to match the desk's.
# Until Dec-2026 that merger rode on a stand-in price (Inputs.standin) from
# the Sept periods' portfolios; until Oct-2026 the fund was Kotak Multi Cap.
FUND = "INF174V01473"
END = b.END

needs_data = pytest.mark.skipif(not os.path.exists(b.PRICES_HELD), reason="the batch's price file is not here")


@pytest.fixture(scope="module")
def book():
    return b.load_book()


@needs_data
def test_a_bundle_gives_back_the_inputs_the_workbook_is_built_from(book, tmp_path):
    want = b.workbook_parts(book, FUND, END)
    path = tmp_path / "x.json.gz"
    hb.write(hb.dump(book, FUND, END), path)
    end, got = hb.load(json.loads(gzip.decompress(path.read_bytes())))
    assert end == END and [g[0] for g in got] == [w[0] for w in want]
    # one price book for the fund, from a month before its EARLIEST day 0 (the periods share it)
    since = min(w[1].day0 for w in want) - dt.timedelta(days=hb.PRICE_MARGIN_DAYS)
    for (sheet, wi, wport, wsrc, winfo), (_, gi, gport, gsrc, ginfo) in zip(want, got):
        for f in dataclasses.fields(wi):
            if f.name in ("prices", "market_days"):
                continue
            assert getattr(gi, f.name) == getattr(wi, f.name), (sheet, f.name)
        assert gport == wport and gsrc == wsrc and ginfo == winfo
        # every close a run of this period can look up
        isins = {ln.isin for ln in wi.lines if ln.isin} | {c.new for c in wi.corporate_actions if c.new} \
            | {old for old, _, _ in wi.standin.values()}
        for isin in isins:
            if isin not in wi.prices:
                assert isin not in gi.prices
                continue
            ds, cs = wi.prices._d[isin]
            keep = [(d, c) for d, c in zip(ds, cs) if d >= since]
            gds, gcs = gi.prices._d[isin]
            assert list(zip(gds, gcs)) == keep, isin
        assert {d for d in wi.market_days if d >= since} == set(gi.market_days)
    # the fields the loop compares are exercised, not left at their defaults:
    # bundle VERSION 4 dropped both switches and the loop still passed on
    # data where neither changed anything
    assert all(w[1].merger_whole_shares and w[1].rebase_into_holdings for w in want)
    assert any(ca.action == "Merger" for w in want for ca in w[1].corporate_actions)


@needs_data
def test_piramal_enterprises_becomes_piramal_finance_on_its_first_close_with_no_stand_in(book):
    """Mahindra Manulife Mid Cap holds Piramal Enterprises in Nov 2023 and
    Nov 2024. Its merger into Piramal Finance (effective 16-Sep-2025, one for
    one) is applied on Piramal Finance's first close, 7-Nov-2025, as the
    Saved-format workbook dates it (Dec-2026); in between Piramal Enterprises
    keeps its last close (22-Sep-2025) and is not rebased for going a month
    without one, since the merger is pending. No stand-in price any more:
    until Dec-2026 Piramal Finance was valued at Piramal Enterprises' close
    from the effective date. The Nov-2025 portfolio holds Piramal Finance
    itself, which has a close on day 0 (28-Nov-2025) and so is kept -- the
    Sept-2025 portfolio's was left out for want of one."""
    PEL, PF = "INE140A01024", "INE202B01038"
    for key in ("2023-2026", "2024-2025"):
        inp, _, _ = b.inputs_for(book, FUND, key, END)
        assert inp.standin == {}
        (m,) = [ca for ca in inp.corporate_actions if ca.action == "Merger"]
        assert (m.isin, m.new, m.ex, m.new_per_old) == (PEL, PF, dt.date(2025, 11, 7), 1.0)
        assert PEL in inp.pending                             # keeps it from the month-without-a-close rebase
        rebased = []
        b.h.run(inp, end=b.cut_of(key, END), rebased=rebased)
        assert PEL not in {r.isin for r in rebased}
    inp, _, _ = b.inputs_for(book, FUND, "2025-2026", END)
    (_, _, no_price, _, _), kept = b.day0_split(inp)
    assert PF in kept and no_price == 0


@needs_data
def test_a_bundle_is_small_enough_to_fetch_on_a_click(book, tmp_path):
    path = tmp_path / "x.json.gz"
    hb.write(hb.dump(book, FUND, END), path)
    assert path.stat().st_size < 1_000_000


def test_build_refuses_a_bundle_of_another_version():
    with pytest.raises(ValueError, match="version"):
        hb.build(gzip.compress(json.dumps({"version": hb.VERSION + 1}).encode()), "/dev/null")


def test_build_takes_a_bundle_gzipped_or_already_unpacked():
    for blob in (gzip.compress(json.dumps({"version": hb.VERSION + 1}).encode()),
                 json.dumps({"version": hb.VERSION + 1}).encode()):
        with pytest.raises(ValueError, match="version"):
            hb.build(blob, "/dev/null")
