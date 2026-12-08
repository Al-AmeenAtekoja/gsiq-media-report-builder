"""Read a GSIQ Report Builder JSON export and write the aggregates the deck and HTML report need.

Usage: python extract_rb_json.py EXPORT.json CONFIG.json OUT_DIR
Writes OUT_DIR/data.json, OUT_DIR/html/data.js and OUT_DIR/logos/<sponsor>.png

The export holds pre-aggregated tables (no programme-level rows):
  Details, MediaSummary, MediaTabs[*].Tables, SponsorSummaryTab, DomesticMarket, SponsorTabs[*]
Every table is {Id, Title, Columns, Rows:[{Segment, Values{metric: "number"}}], Total}.
"""
import base64, datetime as dt, json, re, sys
from pathlib import Path

if len(sys.argv) < 4:
    sys.exit(__doc__)
SRC, CFG_PATH, OUT = Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3])
CFG = json.loads(CFG_PATH.read_text(encoding="utf-8-sig"))
J = json.loads(SRC.read_text(encoding="utf-8-sig"))
OUT.mkdir(parents=True, exist_ok=True)

# short keys used everywhere downstream
KEYS = {"Average Audience": "aud", "AVE": "ave", "Data Count": "n", "SIQ+": "siq", "Sponsor Value": "value",
        "Brand Exposure": "exp", "Brand Exposure / Hr": "exp_hr", "Duration": "dur", "Engagement": "eng",
        "1 Min Reach": "reach1", "Live Exposure": "live_exp"}


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def vals(values):
    return {KEYS.get(k, k): round(num(v), 4) for k, v in (values or {}).items()}


def seg_date(s):
    """Report builder days are dd/mm/yyyy -> ISO."""
    m = re.match(r"(\d{2})/(\d{2})/(\d{4})$", s or "")
    return f"{m[3]}-{m[2]}-{m[1]}" if m else s


def table(tb, date=False):
    if not isinstance(tb, dict):
        return {"rows": [], "total": None}
    rows = []
    for r in tb.get("Rows") or []:
        row = {"k": seg_date(r["Segment"]) if date else r["Segment"], **vals(r.get("Values"))}
        if str(r.get("IsDomestic")).lower() == "true":
            row["domestic"] = True
        rows.append(row)
    tot = tb.get("Total")
    return {"rows": rows, "total": vals(tot["Values"]) if isinstance(tot, dict) else None}


def by_value(rows, key="value"):
    return sorted(rows, key=lambda r: -r.get(key, 0))


# ---------------- media tables
# "All Assets" is a total row some exports put among the asset types: never report it as an asset.
not_total_asset = lambda r: str(r.get("k", "")).strip().lower() != "all assets"
TABLES = {}
for tab in J["MediaTabs"]:
    for tb in tab["Tables"]:
        if tb.get("Rows"):
            TABLES[tb["Id"]] = table(tb, date=tb["Id"].endswith("-by-day"))
            if tb["Id"].endswith("-by-asset"):
                TABLES[tb["Id"]]["rows"] = [r for r in TABLES[tb["Id"]]["rows"] if not_total_asset(r)]
media_present = sorted({tid.rsplit("-by-", 1)[0] for tid in TABLES})

ms = J["MediaSummary"]["MediaSources"]
media = {r["Segment"]: vals(r["Values"]) for r in ms["Rows"]}
media_total = vals(ms["Total"]["Values"])

bc = media.get("Broadcast", {})
ctype = {r["k"]: r for r in TABLES.get("broadcast-by-channel-type", {}).get("rows", [])}
digital_aud = ctype.get("Digital", {}).get("aud", 0)
sm, sv, op = media.get("Social Media", {}), media.get("Social Video", {}), media.get("Online Press", {})

kpi = {
    "audience": bc.get("aud", 0), "programmes": bc.get("n", 0), "coverage_hours": bc.get("dur", 0) / 3600,
    "digital_audience": digital_aud, "linear_audience": bc.get("aud", 0) - digital_aud,
    "brand_exposure_hours": media_total.get("exp", 0) / 3600,
    "sponsor_value": media_total.get("value", 0), "ave": media_total.get("ave", 0),
    "value_by_media": {k: v.get("value", 0) for k, v in media.items()},
    "ave_by_media": {k: v.get("ave", 0) for k, v in media.items()},
    "social_static_posts": sm.get("n", 0), "social_video_posts": sv.get("n", 0),
    "social_posts": sm.get("n", 0) + sv.get("n", 0),
    "social_audience": sm.get("aud", 0) + sv.get("aud", 0), "social_engagement": sm.get("eng", 0) + sv.get("eng", 0),
    "video_views": sv.get("aud", 0),
    "articles": op.get("n", 0), "press_reach": op.get("aud", 0),
}

# social posts per platform/day: static (social-media) and video (social-media-video)
def merge(a_id, b_id, key="n"):
    a = {r["k"]: r.get(key, 0) for r in TABLES.get(a_id, {}).get("rows", [])}
    b = {r["k"]: r.get(key, 0) for r in TABLES.get(b_id, {}).get("rows", [])}
    ks = sorted(set(a) | set(b))
    return [{"k": k, "static": a.get(k, 0), "video": b.get(k, 0)} for k in ks]

social = {
    "by_platform": sorted(merge("social-media-by-platform", "social-media-video-by-platform"),
                          key=lambda r: -(r["static"] + r["video"])),
    "by_day": merge("social-media-by-day", "social-media-video-by-day"),
    "engagement_by_platform": sorted(merge("social-media-by-platform", "social-media-video-by-platform", "eng"),
                                     key=lambda r: -(r["static"] + r["video"])),
}

# ---------------- sponsors
logos_dir = OUT / "logos"
logos_dir.mkdir(exist_ok=True)
logo_b64 = {s["Name"]: s.get("LogoBase64") for s in J["SponsorSummaryTab"]["Sponsors"]}
summary = {r["Segment"]: vals(r["Values"]) for r in J["SponsorSummaryTab"]["Table"]["Rows"]}
safe = lambda s: re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_")

sponsors = []
for st in J["SponsorTabs"]:
    name = st["SponsorName"]
    msrc = {r["k"]: r for r in table(st.get("MediaSources"))["rows"]}
    over = table(st.get("SponsorOverview"))["rows"]          # one row per media type, same order as MediaSources
    bco = over[0] if over and "Broadcast" in msrc else {}
    total_value = sum(r.get("value", 0) for r in msrc.values())
    sp = {
        "name": CFG.get("sponsor_names", {}).get(name, name), "raw_name": name,
        "total_value": total_value, "total_ave": sum(r.get("ave", 0) for r in msrc.values()),
        "by_media": {k: {"value": r.get("value", 0), "ave": r.get("ave", 0), "aud": r.get("aud", 0),
                         "n": r.get("n", 0), "siq": r.get("siq", 0)} for k, r in msrc.items()},
        "broadcast": {"exposure_secs": bco.get("exp", 0), "exposure_per_hr_secs": bco.get("exp_hr", 0),
                      "ave": bco.get("ave", 0), "value": bco.get("value", 0), "siq": bco.get("siq", 0),
                      "aud": bco.get("aud", 0), "programmes": bco.get("n", 0)},
        "siq": (sum(r.get("siq", 0) * r.get("value", 0) for r in msrc.values()) / total_value) if total_value else 0,
        "assets": by_value([r for r in table(st.get("Assets"))["rows"] if not_total_asset(r)]),
        "regions": by_value(table(st.get("ContinentsBroadcast"))["rows"]),
        "countries": by_value(table(st.get("CountriesAllMedia"))["rows"])[:15],
        "broadcast_countries": by_value(table(st.get("CountriesBroadcast"))["rows"])[:15],
        "programme_types": table(st.get("ProgrammeTypes"))["rows"],
        "channels": by_value(table(st.get("Channels"))["rows"])[:15],
        "days": sorted(table(st.get("Days"), date=True)["rows"], key=lambda r: r["k"]),
        "logo": None,
    }
    b64 = logo_b64.get(name)
    if b64 and b64 != "None":
        f = logos_dir / f"{safe(name)}.png"
        f.write_bytes(base64.b64decode(b64))
        sp["logo"] = f"logos/{f.name}"
    # reconcile against the summary tab
    sv_sum = sum(summary.get(name, {}).values()) if name in summary else None
    sp["note"] = ("" if sv_sum is None or abs(sv_sum - total_value) <= max(1, 0.01 * total_value) else
                  f"Sponsor tab total {total_value:,.0f} differs from summary tab {sv_sum:,.0f}.")
    sponsors.append(sp)
sponsors.sort(key=lambda s: -s["total_value"])

# Sponsors with no broadcast brand exposure are left out of every output (deck, HTML, PDF).
# Sponsor-value totals and the value-by-media split are recalculated from the sponsors that remain;
# media breakdown tables (by country, platform, publication ...) are pre-aggregated in the export and stay as they are.
norm_name = lambda s: re.sub(r"[^a-z0-9]", "", str(s).lower())

# Assets left out of the values (config "value_excluded_assets", e.g. Postcard View / Verbal Mention, which E1 keeps
# for economic-impact work only). Their broadcast value and AVE come off each sponsor and off the totals.
asset_key = lambda s: norm_name(s).rstrip("s")
EXA = {asset_key(a) for a in CFG.get("value_excluded_assets", []) or []}
excluded_asset_value = 0.0
if EXA:
    for s in sponsors:
        gone = [a for a in s["assets"] if asset_key(a["k"]) in EXA]
        dv, da = sum(a.get("value", 0) for a in gone), sum(a.get("ave", 0) for a in gone)
        if not gone:
            continue
        s["assets"] = [a for a in s["assets"] if asset_key(a["k"]) not in EXA]
        b = s["by_media"].setdefault("Broadcast", {"value": 0, "ave": 0, "aud": 0, "n": 0, "siq": 0})
        b["value"] -= dv; b["ave"] -= da
        s["broadcast"]["value"] -= dv; s["broadcast"]["ave"] -= da
        s["total_value"] -= dv; s["total_ave"] -= da
        s["excluded_asset_value"] = dv
        excluded_asset_value += dv
    if "broadcast-by-asset" in TABLES:
        TABLES["broadcast-by-asset"]["rows"] = [r for r in TABLES["broadcast-by-asset"]["rows"] if asset_key(r["k"]) not in EXA]
    sponsors.sort(key=lambda s: -s["total_value"])

excluded = []
if CFG.get("exclude_zero_exposure", True):
    excluded = [s["raw_name"] for s in sponsors if s["broadcast"]["exposure_secs"] <= 0]
    sponsors = [s for s in sponsors if s["broadcast"]["exposure_secs"] > 0]
    if excluded:
        keep = {s["raw_name"] for s in sponsors}
        drop = {norm_name(n) for n in excluded}
        for tid, tb in TABLES.items():
            if tid.endswith("-by-sponsor"):
                tb["rows"] = [r for r in tb["rows"] if r["k"] in keep]
            else:   # e.g. the brand's own social account in *-by-account tables
                tb["rows"] = [r for r in tb["rows"] if norm_name(r["k"]) not in drop]
if excluded or excluded_asset_value:
    vbm, abm = {}, {}
    for s in sponsors:
        for m_, v in s["by_media"].items():
            vbm[m_] = vbm.get(m_, 0) + v["value"]; abm[m_] = abm.get(m_, 0) + v["ave"]
    kpi["value_by_media"], kpi["ave_by_media"] = vbm, abm
    kpi["sponsor_value"], kpi["ave"] = sum(vbm.values()), sum(abm.values())
kpi["excluded_asset_value"] = excluded_asset_value

# ---------------- domestic market
dm = J.get("DomesticMarket") or {}
domestic = {"country": dm.get("CountryName", ""),
            "media": {r["k"]: r for r in table(dm.get("MediaTypes"))["rows"]},
            "total": table(dm.get("MediaTypes"))["total"],
            "broadcast_days": table(dm.get("BroadcastDays"), date=True)["rows"],
            "sponsors": [r for r in by_value(table(dm.get("Sponsors"))["rows"])
                         if r["k"] not in set(excluded)][:15], "flag": None}
_flag = (J.get("Details") or {}).get("DomesticMarketFlagBase64")
if _flag and _flag != "None":
    (logos_dir / "domestic_flag.png").write_bytes(base64.b64decode(_flag))
    domestic["flag"] = "logos/domestic_flag.png"

De = J["Details"]

def clean_name(n, city=""):
    """Event names from exports can carry '_UPDATE', an 'ATP - ' prefix or '(City)' suffix."""
    n = re.sub(r"_UPDATE$", "", (n or "").strip()).strip()
    n = re.sub(r"^(ATP|WTA)\s*-\s*", "", n)
    return re.sub(r"\s*\(%s\)$" % re.escape(city or "~"), "", n).strip()
d0, d1 = (De.get("DateRange") or " to ").split(" to ")
data = {
    "source": "report_builder_json",
    "event": {"name": clean_name(CFG.get("event_name") or De["Events"][0]["Name"], De.get("City", "")),
              "title": CFG.get("report_title", De.get("Title", "")),
              "client": De.get("Client", ""), "tournament": De.get("Tournaments", ""),
              "venue": CFG.get("venue", De.get("Location", "")), "city": De.get("City", ""),
              "dates": CFG.get("dates", ""), "monitoring_window": [d0, d1],
              "domestic_market": De.get("DomesticMarket", ""), "currency": CFG.get("currency_symbol", "$"),
              "currency_code": De.get("CurrencyCode", "USD"), "created": De.get("DateCreated", "")},
    "media_present": media_present,
    "media": media, "media_total": media_total, "kpi": kpi, "social": social,
    "tables": TABLES, "sponsors": sponsors, "domestic": domestic,
    "sponsor_total": sum(s["total_value"] for s in sponsors),
    "excluded_sponsors": excluded,
}

# ---------------- social values from a Hookit export (tennis): sponsor social value = Hookit AAV,
# total value = JSON sponsor value + AAV. Social value overall = the sum of all AAV in the Hookit sponsor sheet.
if CFG.get("social_file"):
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import hookit
    hk = hookit.load_hookit(CFG["social_file"])
    matches, missing, _unused = hookit.match_sponsors([s["raw_name"] for s in sponsors], hk["sponsors"],
                                                      CFG.get("social_aliases") or {})
    for s in sponsors:
        h = matches.get(s["raw_name"])
        s["hookit_name"] = h
        s["social_value"] = hk["sponsors"][h]["aav"] if h else 0.0
        s["combined_value"] = s["broadcast"]["value"] + s["social_value"]
    # Total social value = every brand's AAV in the Hookit sheet; per-sponsor values come from the matched rows.
    kpi["social_value"] = sum(v["aav"] for v in hk["sponsors"].values())
    kpi["social_value_matched"] = sum(s["social_value"] for s in sponsors)
    kpi["combined_value"] = kpi["value_by_media"].get("Broadcast", 0) + kpi["social_value"]
    data["hookit"] = {"source": Path(CFG["social_file"]).name, "matched": len(matches), "sponsors": len(sponsors),
                      "unmatched": missing, **hookit.summarise_posts(hk["posts"])}
# ---------------- online press / TV news from the raw exports (tennis): for the ATP layout these replace the
# Report Builder JSON's press and TV-news figures; a file not supplied leaves that medium empty (its slide is dropped).
if CFG.get("layout") == "atp" or CFG.get("press_file") or CFG.get("tvnews_file"):
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import press_tv
    pr = press_tv.load_press(CFG["press_file"]) if CFG.get("press_file") else None
    tv = press_tv.load_tv(CFG["tvnews_file"]) if CFG.get("tvnews_file") else None
    TABLES["online-press-by-day"] = {"rows": [{"k": r["day"], "n": r["articles"]} for r in (pr or {}).get("by_day", [])]}
    TABLES["online-press-by-country"] = {"rows": [{"k": r["country"], "n": r["articles"], "aud": r["avg_reach"]}
                                                  for r in (pr or {}).get("by_country", [])]}
    TABLES["online-press-by-publication"] = {"rows": [{"k": r["outlet"], "n": r["articles"], "aud": r["avg_reach"]}
                                                      for r in (pr or {}).get("by_outlet", [])]}
    TABLES["broadcast-news-by-day"] = {"rows": [{"k": r["day"], "n": r["broadcasts"]} for r in (tv or {}).get("by_day", [])]}
    TABLES["broadcast-news-by-country"] = {"rows": [{"k": r["market"], "n": r["broadcasts"], "aud": r["reach"]}
                                                    for r in (tv or {}).get("by_market", [])]}
    kpi["articles"] = pr["articles"] if pr else 0
    kpi["press_reach"] = pr["reach"] if pr else 0
    media["Broadcast News"] = {**media.get("Broadcast News", {}), "n": tv["broadcasts"] if tv else 0, "aud": tv["reach"] if tv else 0}
    kpi["tvnews_broadcasts"], kpi["tvnews_reach"] = media["Broadcast News"]["n"], media["Broadcast News"]["aud"]
    slim = lambda d, drop: {k: v for k, v in d.items() if k not in drop} if d else None
    data["press_upload"] = slim(pr, ("by_outlet_reach",))
    if data["press_upload"]: data["press_upload"]["by_outlet"] = pr["by_outlet"][:200]; data["press_upload"]["top_reach"] = pr["by_outlet_reach"][:10]
    data["tvnews_upload"] = tv
(OUT / "data.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")

# HTML bundle: inline logos as data URIs so the page works offline from one folder
html = OUT / "html"
html.mkdir(exist_ok=True)
hdata = json.loads(json.dumps(data))
hdata["excluded_sponsor_count"] = len(hdata.pop("excluded_sponsors", []))   # names stay out of the report
for s in hdata["sponsors"]:
    if s["logo"]:
        s["logo"] = "data:image/png;base64," + base64.b64encode((OUT / s["logo"]).read_bytes()).decode()
(html / "data.js").write_text("window.REPORT = " + json.dumps(hdata, ensure_ascii=False) + ";\n", encoding="utf-8")

print(json.dumps({"kpi": {k: round(v, 1) if isinstance(v, float) else v for k, v in kpi.items()},
                  "sponsors": len(sponsors), "sponsor_total": round(data["sponsor_total"]),
                  "media_total_value": round(media_total.get("value", 0)),
                  "notes": [s["name"] + ": " + s["note"] for s in sponsors if s["note"]],
                  "excluded_no_exposure": excluded}, indent=1, default=str))
