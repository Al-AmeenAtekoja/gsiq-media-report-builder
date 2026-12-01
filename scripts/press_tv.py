"""Read the raw Online Press (Muck Rack) and TV News (SNTV + TV Eyes) exports used by tennis (ATP) reports.

For tennis templates the press and TV-news slides come from these files, not from the Report Builder JSON.

Online press  : the sheet whose header row holds URL, Media Outlet and final reach (e.g. "Articles"), one row per URL.
                articles        = count of URL
                reach           = sum over outlets of the outlet's average final reach (each outlet counted once)
                by outlet       = count of URL and average final reach per Media Outlet
                by date         = count of URL per DATE
                by country      = count of URL and average final reach per Media Outlet Country (blank countries are
                                  left out of the country list but counted in the totals: `no_country`)
TV news       : raw rows Source, Market, Date, Broadcaster (one row per broadcast) and a lookup Market, Broadcaster,
                HH Reach (anywhere on the same or another sheet).
                broadcasts      = count of rows
                reach           = sum of HH Reach over each broadcaster that aired (each broadcaster counted once)
                by market       = broadcasts and reach (unique broadcasters that aired in that market) per Market

Pivot sheets the team made by hand are ignored; sheets and columns are found by header names.

Usage on its own:  python press_tv.py [PRESS.xlsx] [TV.xlsx]   prints the pivots (either may be "-").
"""
import collections
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from hookit import _day, num  # noqa: E402

clean = lambda v: " ".join(str(v).split()) if v is not None else ""


def _headers(ws, max_scan=10):
    """Yield (row index, {lower-case header: [columns]}) for the first rows of a sheet."""
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=max_scan, values_only=True), start=1):
        cols = collections.defaultdict(list)
        for j, v in enumerate(row):
            if v is not None and str(v).strip():
                cols[str(v).strip().lower()].append(j)
        yield i, cols


def _find(wb, want):
    for ws in wb.worksheets:
        for r, cols in _headers(ws):
            if all(w in cols for w in want):
                return ws, r, cols
    return None, None, None


def load_press(path):
    import openpyxl
    wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    ws, r, cols = _find(wb, ("url", "media outlet", "final reach"))
    if not ws:
        raise ValueError(f"No online press sheet (URL, Media Outlet, final reach) found in {Path(path).name}")
    c = {k: v[0] for k, v in cols.items()}
    get = lambda row, k: row[c[k]] if k in c and c[k] < len(row) else None
    outlets, countries, days = {}, {}, collections.Counter()
    n = no_country = 0
    for row in ws.iter_rows(min_row=r + 1, values_only=True):
        if not get(row, "url"): continue
        n += 1
        reach = num(get(row, "final reach"))
        o = clean(get(row, "media outlet")) or "(no outlet)"
        a = outlets.setdefault(o, [0, 0.0]); a[0] += 1; a[1] += reach
        k = clean(get(row, "media outlet country"))
        if k: a = countries.setdefault(k, [0, 0.0]); a[0] += 1; a[1] += reach
        else: no_country += 1
        d = _day(get(row, "date"))
        if d: days[d] += 1
    rows = lambda g, key: [{key: k, "articles": v[0], "avg_reach": v[1] / v[0]} for k, v in g.items()]
    by_outlet = sorted(rows(outlets, "outlet"), key=lambda x: (-x["articles"], -x["avg_reach"]))
    by_day = [{"day": d, "articles": days[d]} for d in sorted(days)]
    return {"source": Path(path).name, "articles": n, "outlets": len(outlets),
            "reach": sum(x["avg_reach"] for x in by_outlet),
            "avg_reach": sum(v[1] for v in outlets.values()) / n if n else 0,
            "by_outlet": by_outlet,
            "by_outlet_reach": sorted(by_outlet, key=lambda x: -x["avg_reach"]),
            "by_day": by_day,
            "by_country": sorted(rows(countries, "country"), key=lambda x: (-x["articles"], -x["avg_reach"])),
            "countries": len(countries), "no_country": no_country,
            "span": [by_day[0]["day"], by_day[-1]["day"]] if by_day else None}


def load_tv(path):
    import openpyxl
    wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    ws, r, cols = _find(wb, ("market", "date", "broadcaster"))
    if not ws:
        raise ValueError(f"No TV news sheet (Market, Date, Broadcaster) found in {Path(path).name}")
    # raw rows: the first Market / Date / Broadcaster columns (and Source, if any)
    rc = {k: cols[k][0] for k in ("market", "date", "broadcaster")}
    if "source" in cols: rc["source"] = cols["source"][0]
    # lookup: the HH Reach column, with the nearest Market / Broadcaster columns to its left
    lws, lr, lcols = _find(wb, ("broadcaster", "hh reach"))
    reach_by_bc, reach_by_pair = {}, {}
    if lws:
        hcol = lcols["hh reach"][0]
        left = lambda k: max([j for j in lcols.get(k, []) if j < hcol], default=None)
        bcol, mcol = left("broadcaster"), left("market")
        for row in lws.iter_rows(min_row=lr + 1, values_only=True):
            b = clean(row[bcol]) if bcol is not None and bcol < len(row) else ""
            mk = clean(row[mcol]) if mcol is not None and mcol < len(row) else ""
            if not b or mk.lower() == "grand total" or b.lower() == "grand total": continue
            v = row[hcol] if hcol < len(row) else None
            if v in (None, "") or (isinstance(v, str) and not v.strip().replace(",", "").replace(".", "").isdigit()):
                continue
            reach_by_bc.setdefault(b, num(v)); reach_by_pair[(mk, b)] = num(v)
    get = lambda row, k: row[rc[k]] if k in rc and rc[k] < len(row) else None
    n, days, sources = 0, collections.Counter(), collections.Counter()
    markets, aired = {}, {}
    for row in ws.iter_rows(min_row=r + 1, values_only=True):
        b, mk = clean(get(row, "broadcaster")), clean(get(row, "market"))
        if not b and not mk: continue
        if mk.lower() == "grand total": continue
        n += 1
        d = _day(get(row, "date"))
        if d: days[d] += 1
        sources[clean(get(row, "source")) or "Other"] += 1
        a = markets.setdefault(mk or "(no market)", {"market": mk or "(no market)", "broadcasts": 0, "bcs": set()})
        a["broadcasts"] += 1; a["bcs"].add(b)
        aired.setdefault(b, mk)
    hh = lambda b, mk=None: reach_by_pair.get((mk, b), reach_by_bc.get(b))
    by_market = []
    for a in markets.values():
        by_market.append({"market": a["market"], "broadcasts": a["broadcasts"], "broadcasters": len(a["bcs"]),
                          "reach": sum(hh(b, a["market"]) or 0 for b in a["bcs"])})
    by_market.sort(key=lambda x: (-x["broadcasts"], -x["reach"]))
    by_day = [{"day": d, "broadcasts": days[d]} for d in sorted(days)]
    return {"source": Path(path).name, "broadcasts": n, "broadcasters": len(aired),
            "reach": sum(hh(b) or 0 for b in aired),
            "by_market": by_market, "markets": len(markets), "by_day": by_day,
            "by_source": dict(sources.most_common()),
            "no_reach": sorted(b for b in aired if hh(b) is None),
            "span": [by_day[0]["day"], by_day[-1]["day"]] if by_day else None}


if __name__ == "__main__":
    if len(sys.argv) < 2: sys.exit(__doc__)
    if sys.argv[1] != "-":
        p = load_press(sys.argv[1])
        print(f"PRESS {p['articles']:,} articles, {p['outlets']:,} outlets, reach (sum of outlet averages) "
              f"{p['reach']:,.0f}, average per article {p['avg_reach']:,.2f}, no country {p['no_country']:,}, span {p['span']}")
        print("  top outlets by count :", [(x["outlet"], x["articles"], round(x["avg_reach"], 2)) for x in p["by_outlet"][:5]])
        print("  top outlets by reach :", [(x["outlet"], x["articles"], round(x["avg_reach"], 2)) for x in p["by_outlet_reach"][:5]])
        print("  top countries        :", [(x["country"], x["articles"], round(x["avg_reach"], 2)) for x in p["by_country"][:8]])
        print("  first days           :", [(x["day"], x["articles"]) for x in p["by_day"][:5]])
    if len(sys.argv) > 2 and sys.argv[2] != "-":
        t = load_tv(sys.argv[2])
        print(f"TV {t['broadcasts']:,} broadcasts, {t['broadcasters']} broadcasters, {t['markets']} markets, household "
              f"reach {t['reach']:,.0f}, sources {t['by_source']}, span {t['span']}")
        print("  top markets          :", [(x["market"], x["broadcasts"], round(x["reach"])) for x in t["by_market"][:8]])
        print("  days                 :", [(x["day"], x["broadcasts"]) for x in t["by_day"]])
        print("  no HH reach          :", len(t["no_reach"]), t["no_reach"][:10])
