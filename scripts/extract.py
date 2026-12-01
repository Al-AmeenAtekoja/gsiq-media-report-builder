"""Read a GSIQ media-audit workbook and write every aggregate the deck and HTML report need.

Usage: python extract.py WORKBOOK.xlsx CONFIG.json OUT_DIR
Writes OUT_DIR/data.json and OUT_DIR/html/data.js.
"""
import json, sys, datetime as dt
from pathlib import Path
import pandas as pd

if len(sys.argv) < 4:
    sys.exit(__doc__)
SRC, CFG_PATH, OUT = Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3])
CFG = json.loads(CFG_PATH.read_text(encoding="utf-8-sig"))
OUT.mkdir(parents=True, exist_ok=True)
x = pd.ExcelFile(SRC)

def num(s):
    if isinstance(s, str):
        s = s.replace("$", "").replace(",", "").strip()
    try:
        v = float(s)
        return 0.0 if pd.isna(v) else v
    except (TypeError, ValueError):
        return 0.0

def records(df, key, cols):
    return [{key: str(k), **{c: round(float(r[c]), 2) for c in cols}} for k, r in df.iterrows()]

# ---------------- BROADCAST AUDIT ----------------
a = pd.read_excel(x, "AUDIT DATA")
a.columns = [c.strip() for c in a.columns]
ren = {"PROGRAMME HOURS": "hours", "PROGRAMME AVERAGE MINUTE AUDIENCE (AMA)": "ama",
       "PROGRAMME UNIQUE VIEWERS": "uv", "FINAL AUDIENCE": "aud", "PROGRAMME TOTAL WATCH TIME HOURS": "vh"}
a = a.rename(columns=ren)
for c in ren.values():
    a[c] = a[c].map(num)
a["RATED"] = a["RATED"].astype(str).str.strip().str.title()
a["date"] = pd.to_datetime(a["BROADCAST DATE"]).dt.strftime("%Y-%m-%d")
a["type"] = a["PROGRAMME TYPE"].replace({"Re-air": "Repeat"})
a["MARKET"] = a["MARKET"].astype(str).str.strip().replace({"PAN Asia": "Pan Asia"})
M = ["hours", "aud", "vh", "uv", "ama"]

def grp(col, sort="aud"):
    g = a.groupby(col)[M].sum().sort_values(sort, ascending=False)
    g["n"] = a.groupby(col).size()
    return records(g, "k", M + ["n"])

kpi = {
    "audience": a["aud"].sum(), "live_audience": a.loc[a["type"] == "Live", "aud"].sum(),
    "viewer_hours": a["vh"].sum(), "live_viewer_hours": a.loc[a["type"] == "Live", "vh"].sum(),
    "unique_viewers": a["uv"].sum(), "ama": a["ama"].sum(), "hours": a["hours"].sum(),
    "live_hours": a.loc[a["type"] == "Live", "hours"].sum(),
    "markets": int(a["MARKET"].nunique()), "networks": int(a["NETWORK"].nunique()),
    "channels": int(a["CHANNEL"].nunique()), "broadcasts": int(len(a)),
}

def _day_key(v):
    v = str(v)
    digits = "".join(ch for ch in v if ch.isdigit())
    return (0, int(digits)) if v.lower().startswith(("day", "round", "r")) and digits else (1, v)
day_order = sorted(a["ROUND"].astype(str).unique(), key=_day_key)
by_round = a.groupby("ROUND")[M].sum().reindex(day_order).fillna(0)
by_round_type = a.pivot_table(index="ROUND", columns="type", values="aud", aggfunc="sum").reindex(day_order).fillna(0)

market_network = (a.groupby(["MARKET", "NETWORK"])[["aud", "hours"]].sum().reset_index()
                  .sort_values("aud", ascending=False))
top_net = market_network.groupby("MARKET").first()

audit_rows = a[["MARKET", "NETWORK", "CHANNEL", "date", "ROUND", "MEDIA", "type", "hours", "aud", "vh", "uv",
                "SOURCE OF AUDIENCE", "RATED"]].copy()
audit_rows.columns = ["m", "n", "c", "d", "r", "md", "t", "h", "a", "vh", "uv", "src", "rated"]

# season comparison: any small sheet with an "AUDIENCE PER EVENT" heading (label in one column, value in the next)
event_cmp = []
for sn in x.sheet_names:
    sh = pd.read_excel(x, sn, header=None, nrows=60)
    if sh.shape[1] > 12 or not (sh.astype(str) == "AUDIENCE PER EVENT").any().any():
        continue
    for _, r in sh.iterrows():
        for c in range(sh.shape[1] - 1):
            k, v = r.iloc[c], r.iloc[c + 1]
            if isinstance(k, str) and k != "AUDIENCE PER EVENT" and isinstance(v, (int, float)) and not pd.isna(v):
                event_cmp.append({"k": k.strip(), "aud": float(v)})
    break

broadcast = {
    "by_market": [dict(r, top_network=str(top_net.loc[r["k"], "NETWORK"])) for r in grp("MARKET")],
    "by_network": grp("NETWORK"), "by_channel": grp("CHANNEL"),
    "by_round": records(by_round, "k", M),
    "by_round_type": [{"k": d, **{t: float(by_round_type.loc[d].get(t, 0)) for t in ["Live", "Highlights", "Repeat"]}}
                      for d in day_order],
    "by_date": records(a.groupby("date")[M].sum(), "k", M),
    "by_media": grp("MEDIA"), "by_type": grp("type"),
    "by_source": grp("SOURCE OF AUDIENCE"),
    "rated": grp("RATED"),
    "event_comparison": event_cmp,
}

# ---------------- TV NEWS ----------------
t = pd.read_excel(x, "TV NEWS")
t = t[t["source"].notna()].copy()
t["Audience"] = t["Audience"].map(num)
t["Spot"] = t["Spot"].map(num)
t["date"] = pd.to_datetime(t["DATE"]).dt.strftime("%Y-%m-%d")
dur = (pd.to_datetime(t["endTime"].astype(str), format="%H:%M:%S", errors="coerce")
       - pd.to_datetime(t["startTime"].astype(str), format="%H:%M:%S", errors="coerce")).dt.total_seconds()
t["secs"] = dur.where(dur > 0, dur + 86400).fillna(0)
cn = {"US": "United States", "GB": "United Kingdom", "CA": "Canada", "AU": "Australia", "MX": "Mexico",
      "IE": "Ireland", "ZA": "South Africa", "IN": "India", "NZ": "New Zealand", "ES": "Spain", "DE": "Germany",
      "FR": "France", "AE": "UAE", "SA": "Saudi Arabia", "KR": "South Korea", "JP": "Japan", "SG": "Singapore"}
t["country_name"] = t["country"].map(lambda c: cn.get(str(c), str(c)))
tv_g = lambda col: (t.groupby(col).agg(n=("source", "size"), aud=("Audience", "sum"), value=("Spot", "sum"))
                    .sort_values("aud", ascending=False))
tvnews = {
    "items": int(len(t)), "audience": float(t["Audience"].sum()), "value": float(t["Spot"].sum()),
    "hours": float(t["secs"].sum() / 3600), "channels": int(t["source"].nunique()),
    "countries": int(t["country"].nunique()),
    "by_country": records(tv_g("country_name"), "k", ["n", "aud", "value"]),
    "by_date": records(tv_g("date").sort_index(), "k", ["n", "aud", "value"]),
    "by_period": records(tv_g("Event period"), "k", ["n", "aud", "value"]),
    "by_topic": records(tv_g("Summary of contents"), "k", ["n", "aud", "value"]),
    "by_channel": records(tv_g("source").head(15), "k", ["n", "aud", "value"]),
    "rows": [{"s": r["source"], "p": str(r["title"]), "c": r["country_name"], "d": r["date"],
              "a": r["Audience"], "v": r["Spot"], "topic": str(r["Summary of contents"])} for _, r in t.iterrows()],
}

# ---------------- PRESS ----------------
p = pd.read_excel(x, "PRESS AUDIT")
p = p[p["Publication"].notna()].copy()
p["Reach"] = p["Reach"].map(num)
p["date"] = pd.to_datetime(p["Date"]).dt.strftime("%Y-%m-%d")
p_nog = p[p["Country"] != "Global"]
pr_g = lambda df, col: (df.groupby(col).agg(n=("Publication", "size"), reach=("Reach", "sum"))
                        .sort_values("n", ascending=False))
by_pdate = pr_g(p, "date").sort_index()
by_pdate["cum"] = by_pdate["n"].cumsum()
brands = p["Brands Present"].fillna("").str.upper().str.split(r",\s*").explode().str.strip()
brands = brands.replace({"VIRGINIA": "LIV GOLF VIRGINIA (GENERIC)"})
press = {
    "articles": int(len(p)), "reach": float(p["Reach"].sum()), "countries": int(p_nog["Country"].nunique()),
    "publications": int(p["Publication"].nunique()),
    "by_country": records(pr_g(p_nog, "Country"), "k", ["n", "reach"]),
    "by_date": records(by_pdate, "k", ["n", "reach", "cum"]),
    "by_publication": records(pr_g(p, "Publication").head(15), "k", ["n", "reach"]),
    "brand_mentions": [{"k": k, "n": int(v)} for k, v in brands[brands != ""].value_counts().items()],
    "rows": [{"c": r["Country"], "p": r["Publication"], "h": str(r["Headline"])[:140], "d": r["date"],
              "r": r["Reach"], "u": str(r["Url"])} for _, r in p.iterrows()],
}

# ---------------- EXPOSURE ----------------
e = pd.read_excel(x, "EXPOSURE")
e["Project Name"] = e["Project Name"].str.upper()
e["Exposure Seconds"] = e["Exposure Seconds"].map(num)
exposure = {
    "by_brand": records(e.groupby("Clean Brand")[["Exposure Seconds"]].sum()
                        .sort_values("Exposure Seconds", ascending=False), "k", ["Exposure Seconds"]),
    "by_location": records(e.groupby("Location")[["Exposure Seconds"]].sum()
                           .sort_values("Exposure Seconds", ascending=False), "k", ["Exposure Seconds"]),
    "by_day": records(e.groupby("Project Name")[["Exposure Seconds"]].sum(), "k", ["Exposure Seconds"]),
}

# ---------------- SPONSORS ----------------
# A sponsor tab has the brand name in A1 and "<--- Enter Sponsor Name" in B1.
SPONSOR_TABS, DISPLAY = [], {}
for sn in x.sheet_names:
    head = pd.read_excel(x, sn, header=None, nrows=1)
    if head.shape[1] > 1 and "enter sponsor name" in str(head.iat[0, 1]).lower() and isinstance(head.iat[0, 0], str):
        SPONSOR_TABS.append(sn)
        DISPLAY[sn] = CFG.get("sponsor_names", {}).get(sn, head.iat[0, 0].strip())
if CFG.get("sponsor_tabs"):
    SPONSOR_TABS = [t for t in CFG["sponsor_tabs"] if t in DISPLAY]
print("sponsor tabs:", SPONSOR_TABS, file=sys.stderr)

def hhmmss(v):
    if isinstance(v, dt.time):
        return v.strftime("%H:%M:%S")
    if isinstance(v, dt.timedelta):
        s = int(v.total_seconds()); return f"{s//3600:02d}:{s%3600//60:02d}:{s%60:02d}"
    return str(v) if not pd.isna(v) else ""

sponsors = []
for tab in SPONSOR_TABS:
    d = pd.read_excel(x, tab, header=None)
    g = lambda r, c: d.iat[r, c] if r < d.shape[0] and c < d.shape[1] else None
    sp = {"tab": tab, "name": DISPLAY[tab],
          "exposure_secs": num(g(3, 2)), "exposure_per_hour": hhmmss(g(4, 2)), "ave": num(g(5, 2)),
          "broadcast_value": num(g(6, 2)), "press_tv_value": num(g(7, 2)), "total_value": num(g(8, 2))}
    assets = []
    for r in range(5, 11):
        nm = g(r, 4)
        if isinstance(nm, str) and nm.strip():
            assets.append({"k": nm.strip(), "secs": num(g(r, 5)), "per_hour": hhmmss(g(r, 6)),
                           "ave": num(g(r, 7)), "value": num(g(r, 8))})
    sp["assets"] = assets
    channels = {}
    block_total = None
    for r in range(3, 7):
        nm = g(r, 21)
        if nm == "Total":
            block_total = num(g(r, 26))
            sp["siq"] = num(g(r, 25))
        if isinstance(nm, str) and nm != "Total":
            channels[nm] = {"aud": num(g(r, 22)), "ave": num(g(r, 23)), "n": num(g(r, 24)), "siq": num(g(r, 25)), "value": num(g(r, 26))}
    sp["channels"] = channels
    detail = []
    for r in range(3, d.shape[0]):
        nm = g(r, 10)
        if isinstance(nm, str) and nm.strip() and nm != "All Assets":
            detail.append({"k": nm.strip(), "value": num(g(r, 15)), "ave": num(g(r, 12)), "siq": num(g(r, 14))})
    sp["top_assets"] = sorted(detail, key=lambda z: -z["value"])[:8]
    press_m = []
    for r in range(3, d.shape[0]):
        nm = g(r, 29)
        if isinstance(nm, str) and nm.strip():
            press_m.append({"k": nm.strip(), "n": num(g(r, 30)), "aud": num(g(r, 31)), "value": num(g(r, 33))})
    sp["press_markets"] = press_m[:10]
    sp["note"] = ""
    ch_total = block_total or sum(v["value"] for v in channels.values())
    if ch_total and abs(ch_total - sp["total_value"]) / ch_total > 0.01:
        # Headline cells disagree with the media-source block (tab partly copied from another brand):
        # trust the media-source block and rebuild exposure from the EXPOSURE sheet.
        sp["note"] = (f"Headline total on the '{tab}' tab ({sp['total_value']:,.0f}) did not reconcile with its "
                      f"media-source breakdown ({ch_total:,.0f}); the breakdown is used.")
        sp["total_value"] = ch_total
        sp["broadcast_value"] = channels.get("Broadcast", {}).get("value", 0)
        sp["press_tv_value"] = ch_total - sp["broadcast_value"]
        eb = e[e["Clean Brand"].astype(str).str.lower() == DISPLAY[tab].lower()]
        sp["exposure_secs"] = float(eb["Exposure Seconds"].sum())
        sp["exposure_per_hour"] = ""
        sp["assets"] = [{"k": k, "secs": float(v), "per_hour": "", "ave": 0, "value": 0}
                        for k, v in eb.groupby("Location")["Exposure Seconds"].sum().sort_values(ascending=False).items()]
        sp["top_assets"] = []
        sp["ave"] = sum(v["ave"] for v in channels.values())
    if not sp.get("siq"):
        tot_ave = sum(v["ave"] for v in channels.values()) or 1
        sp["siq"] = sum(v["siq"] * v["ave"] for v in channels.values()) / tot_ave
    sp["mvp_asset"] = assets[0]["k"] if assets else ""
    if sp["note"]:
        sp["mvp_asset"] = sp["assets"][0]["k"] if sp["assets"] else ""
    sponsors.append(sp)
sponsors.sort(key=lambda s: -s["total_value"])
excluded = []
if CFG.get("exclude_zero_exposure", True):           # no broadcast exposure -> not in any output
    excluded = [s["name"] for s in sponsors if s["exposure_secs"] <= 0]
    sponsors = [s for s in sponsors if s["exposure_secs"] > 0]

data = {"event": {"name": CFG["event_name"], "title": CFG.get("report_title", CFG["event_name"]),
                  "venue": CFG.get("venue", ""), "dates": CFG.get("dates", ""),
                  "currency": CFG.get("currency_symbol", "$"), "host_market": CFG.get("host_market", ""),
                  "window": f"{a['date'].min()} to {a['date'].max()}"},
        "kpi": kpi, "broadcast": broadcast, "audit_rows": audit_rows.to_dict("records"),
        "tvnews": tvnews, "press": press, "exposure": exposure, "sponsors": sponsors,
        "sponsor_total": sum(s["total_value"] for s in sponsors), "excluded_sponsors": excluded}

(OUT / "data.json").write_text(json.dumps(data, default=float, ensure_ascii=False), encoding="utf-8")
print(json.dumps({"kpi": kpi, "tv": [tvnews["items"], tvnews["audience"]], "press": press["articles"],
                  "sponsors": [(s["name"], round(s["total_value"]), round(s["exposure_secs"]), s["mvp_asset"],
                                {k: round(v["value"]) for k, v in s["channels"].items()}) for s in sponsors]},
                 indent=1, default=float))

# data bundle for the interactive HTML report
(OUT / "html").mkdir(exist_ok=True)
(OUT / "html" / "data.js").write_text("window.REPORT = " + json.dumps(data, default=float, ensure_ascii=False) + ";\n", encoding="utf-8")
