"""Fill a GSIQ Media Report Template (.pptx) with an event's data.json (from extract.py).

Usage: python build_pptx.py TEMPLATE.pptx CONFIG.json OUT_DIR
Reads OUT_DIR/data.json, writes OUT_DIR/<report_title> Media Report.pptx.
"""
import copy, json, sys
from pathlib import Path
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.parts.chart import ChartPart
from pptx.util import Pt, Inches, Emu

if len(sys.argv) < 4:
    sys.exit(__doc__)
TEMPLATE, CFG_PATH, OUT_DIR = Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3])
CFG = json.loads(CFG_PATH.read_text(encoding="utf-8-sig"))
D = json.loads((OUT_DIR / "data.json").read_text(encoding="utf-8"))
EV = D["event"]
TITLE = CFG.get("report_title", EV["name"])
OUT = OUT_DIR / f"{TITLE} Media Report.pptx"
CUR = CFG.get("currency_symbol", "$")
K, B, TV, PR, SP = D["kpi"], D["broadcast"], D["tvnews"], D["press"], D["sponsors"]

# theme colours, so every colour follows whichever client template is used
ACC1, ACC2, ACC3 = MSO_THEME_COLOR.ACCENT_1, MSO_THEME_COLOR.ACCENT_2, MSO_THEME_COLOR.ACCENT_3
DK1 = MSO_THEME_COLOR.TEXT_1
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
FOOTER = f"{TITLE.upper()} · {CFG.get('report_subtitle', 'MEDIA EVALUATION REPORT')}"


# ------------------------------------------------------------------ formatting
def m(v, d=2):
    v = float(v)
    if abs(v) >= 1e9: return f"{v/1e9:.{d}f}bn"
    if abs(v) >= 1e6: return f"{v/1e6:.{d}f}m"
    if abs(v) >= 1e3: return f"{v/1e3:.1f}k"
    return f"{v:,.0f}"
def usd(v, d=2): return CUR + m(v, d)
def n0(v): return f"{float(v):,.0f}"
def pct(a, b): return f"{100*float(a)/float(b):.1f}%" if b else "0.0%"
def hms(hours):
    s = int(round(float(hours) * 3600)); return f"{s//3600}:{s%3600//60:02d}:{s%60:02d}"
def secs_hms(secs): return hms(float(secs) / 3600)
def dlabel(iso):
    import datetime as dt
    return dt.date.fromisoformat(iso).strftime("%d %b").lstrip("0")

FMT_AUD = '[>=1000000]0.00,,"m";[>=1000]0.0,"k";0'
FMT_USD = f'[>=1000000]"{CUR}"0.00,,"m";[>=1000]"{CUR}"0.0,"k";"{CUR}"0'
FMT_INT = '#,##0'

# ------------------------------------------------------------------ shared helpers
sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_helpers import (paint, walk, sid, set_text, remove, cell, resize_rows, fill_rows, set_row_height, shrink_table,
                          chart_data, set_label_fmt, drop_axis_bounds, replace, hide_small_labels, point_color,
                          clone_chart_part, dup_slide, after_id)

# ------------------------------------------------------------------ build
prs = Presentation(TEMPLATE)
T = list(prs.slides)  # template slides 0..15

# master footer
for s in prs.slide_master.shapes:
    if s.has_text_frame and "CLIENT DETAILS" in s.text_frame.text:
        set_text(s, FOOTER)
for lay in prs.slide_layouts:
    for s in lay.shapes:
        if s.has_text_frame and "CLIENT DETAILS" in s.text_frame.text:
            set_text(s, FOOTER)

# structure first: duplicates made from pristine template slides
partner_slides = [T[13]]
prev = T[13]
for _ in range(len(SP) - 1):
    prev = dup_slide(prs, T[13], prev); partner_slides.append(prev)
leader = dup_slide(prs, T[5], T[12])
app1 = dup_slide(prs, T[6], T[14])
app2 = dup_slide(prs, T[6], app1)

# ================================================================ 1 TITLE
s = T[0]
set_text(sid(s, 4), TITLE.upper())
set_text(sid(s, 6), CFG.get("report_subtitle", "MEDIA EVALUATION REPORT"),
         " · ".join(v for v in (EV.get("venue"), EV.get("dates")) if v))

# ================================================================ 2 CONTENTS
s = T[1]
ct = sid(s, 7).table
cell(ct.cell(0, 1), TITLE)
con = sid(s, 10).table
for i, v in enumerate(CFG.get("contact", ["GSIQ Media Analytics", "Media Evaluation Report", "GSIQ.com"])[:3], start=1):
    cell(con.cell(i, 0), v)

class _Abbr(dict):
    """Configured short names; otherwise long names (>22 chars) become their initials."""
    def get(self, k, default=None):
        if k in self: return self[k]
        return "".join(w[0] for w in k.split() if w[0].isalnum()).upper() if len(k) > 22 else (default or k)
abbr = _Abbr(CFG.get("short_names", {}))
# ================================================================ 4 EXECUTIVE SUMMARY
s = T[3]
tot_val = D["sponsor_total"]
tot_ave = sum(x["ave"] for x in SP)
set_text(sid(s, 151), m(K["audience"])); set_text(sid(s, 152), "Cumulative Broadcast\vAudience")
set_text(sid(s, 10), f"{K['hours']:,.0f} hrs"); set_text(sid(s, 11), "Broadcast Coverage")
set_text(sid(s, 14), m(TV["audience"], 1)); set_text(sid(s, 15), "TV News Audience")
set_text(sid(s, 18), n0(PR["articles"])); set_text(sid(s, 19), "Online Press Articles")
set_text(sid(s, 320), usd(tot_val, 1)); set_text(sid(s, 321), f"Total Partner Value\v({len(SP)} Brands)")
set_text(sid(s, 326), usd(tot_ave, 1)); set_text(sid(s, 327), "Total Advertising Value\vEquivalent (AVE)")

host = next((x for x in B["by_market"] if x["k"] == EV.get("host_market")), B["by_market"][0])
replace(sid(s, 207).chart, [host["k"], "International"], [("Audience", [host["aud"], K["audience"] - host["aud"]])], FMT_AUD)
replace(sid(s, 43).chart, [r["k"] for r in B["by_round"]], [("Audience", [r["aud"] for r in B["by_round"]])], FMT_AUD)
set_text(sid(s, 44), "AUDIENCE BY TOURNAMENT DAY")

tv_top = TV["by_country"][0]
set_text(sid(s, 48), "TOP TV NEWS MARKET:", tv_top["k"])
set_text(sid(s, 47), m(tv_top["aud"], 1)); set_text(sid(s, 329), "Audience")
pr_top = PR["by_country"][0]
set_text(sid(s, 333), "TOP ONLINE PRESS MARKET:", pr_top["k"])
set_text(sid(s, 336), m(pr_top["n"], 1)); set_text(sid(s, 337), "Articles")
CODES = {"United States": "US", "Australia": "AU", "United Kingdom": "UK", "Mexico": "MX", "Canada": "CA"}
for oval_id, gfx_id, country in ((49, 338, tv_top["k"]), (334, 339, pr_top["k"])):
    remove(sid(s, gfx_id))
    ov = sid(s, oval_id)
    ov.text_frame.text = CODES.get(country, country[:2].upper())
    f = ov.text_frame.paragraphs[0].runs[0].font
    f.size, f.bold = Pt(13), True; f.color.rgb = WHITE
    ov.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    ov.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    ov.text_frame.margin_left = ov.text_frame.margin_right = 0

top5 = SP[:5]
short = lambda n: n if len(n) <= 30 else abbr.get(n)
replace(sid(s, 61).chart, [short(x["name"]) for x in top5], [("Sponsor Value", [x["total_value"] for x in top5])], FMT_USD)
exp_hrs = sum(x["exposure_secs"] for x in SP) / 3600
set_text(sid(s, 277), f"{exp_hrs:,.0f} hrs")
best_asset = max((a | {"brand": x["name"]} for x in SP for a in x["assets"] if a["value"]), key=lambda a: a["value"])
set_text(sid(s, 281), usd(best_asset["value"]))
set_text(sid(s, 283), "HIGHEST VALUE ASSET:", f"{best_asset['k'].upper()} ({abbr.get(best_asset['brand'], best_asset['brand'])})", size=8)
sec_share = sum(x["press_tv_value"] for x in SP) / tot_val
set_text(sid(s, 347), f"{100*sec_share:.1f}%")
top10 = SP[:10]
best_siq = max(top10, key=lambda x: x["siq"])
set_text(sid(s, 353), f"{best_siq['siq']:.2f}")
set_text(sid(s, 355), "HIGHEST SIQ+ SCORE:", short(best_siq["name"]), size=8)

# ================================================================ 6 BROADCAST REACH
s = T[5]
set_text(sid(s, 2), "Broadcast Reach & Market Performance")
mk = B["by_market"]
top9, rest = mk[:9], mk[9:]
tb = sid(s, 17).table
rows = [[x["k"], hms(x["hours"]), n0(x["aud"])] for x in top9]
rows.append([f"Other Markets ({len(rest)})", hms(sum(x["hours"] for x in rest)), n0(sum(x["aud"] for x in rest))])
fill_rows(tb, rows)
fill_rows(tb, [["Total", hms(K["hours"]), n0(K["audience"])]], start=11)
cell(tb.cell(0, 1), "Broadcast Coverage (HH:MM:SS)")
set_text(sid(s, 12), "BROADCAST AUDIENCE BY DATE")
bd = B["by_date"]
replace(sid(s, 15).chart, [dlabel(x["k"]) for x in bd], [("Audience", [x["aud"] for x in bd])], FMT_AUD)
peak_d = max(bd, key=lambda x: x["aud"])
set_text(sid(s, 6),
    f"{EV['name']} delivered a cumulative broadcast audience of {m(K['audience'])} across {K['markets']} markets, "
    f"supported by {K['hours']:,.0f} hours of coverage from {K['networks']} broadcasters and {K['channels']} channels.",
    f"{mk[0]['k']} was the largest single market, contributing {m(mk[0]['aud'])} ({pct(mk[0]['aud'], K['audience'])}), "
    f"followed by {mk[1]['k']} at {m(mk[1]['aud'])} and {mk[2]['k']} at {m(mk[2]['aud'])}. The top three markets "
    f"delivered {pct(sum(x['aud'] for x in mk[:3]), K['audience'])} of the cumulative audience.",
    f"Audiences peaked on {dlabel(peak_d['k'])} ({m(peak_d['aud'])}), with repeats and highlights "
    f"carrying coverage through to {dlabel(bd[-1]['k'])}.")

# ================================================================ 7 TOP BROADCASTS
s = T[6]
set_text(sid(s, 4), "Broadcast Performance:\vTop Programmes")
rows_all = sorted(D["audit_rows"], key=lambda r: -r["a"])
top12 = rows_all[:12]
tb = sid(s, 14).table
for j, h in enumerate(["Market", "Day", "Broadcaster (Channel)", "Broadcast Coverage\n(HH:MM:SS)", "Audience"]):
    cell(tb.cell(0, j), h.split("\n")[0] if j != 3 else "Broadcast Coverage (HH:MM:SS)")
fill_rows(tb, [[r["m"], r["r"], (r["n"] if r["n"].lower() == r["c"].lower() else f"{r['n']} ({r['c']})") + f" · {r['t']}",
                hms(r["h"]), n0(r["a"])] for r in top12])
set_row_height(tb, 4.0 / 14)
fill_rows(tb, [["Total", "", "", hms(sum(r["h"] for r in top12)), n0(sum(r["a"] for r in top12))]], start=13)
set_text(sid(s, 9), "TOP 12 PROGRAMMES BY AUDIENCE")
set_text(sid(s, 12), "BROADCAST AUDIENCE BY TOURNAMENT DAY")
rd = B["by_round"]
replace(sid(s, 19).chart, [x["k"] for x in rd], [("Audience", [x["aud"] for x in rd])], FMT_AUD)
d4 = max(rd, key=lambda x: x["aud"])
days_ranked = sorted([x for x in rd if x is not d4 and x["k"].lower() != "multiple"], key=lambda x: -x["aud"])
multi = next((x for x in rd if x["k"].lower() == "multiple"), None)
set_text(sid(s, 15),
    f"The twelve highest-rated programmes generated {m(sum(r['a'] for r in top12))} viewers, "
    f"{pct(sum(r['a'] for r in top12), K['audience'])} of the event total, led by {top12[0]['n']} in "
    f"{top12[0]['m']} ({m(top12[0]['a'])}).",
    f"{d4['k']} was the strongest day at {m(d4['aud'])} ({pct(d4['aud'], K['audience'])}), followed by "
    + ", ".join(f"{x['k']} ({m(x['aud'])})" for x in days_ranked) + ".",
    *([f"Programmes spanning several days ('Multiple') added {m(multi['aud'])} across {multi['hours']:,.0f} hours "
       f"of magazine and repeat content."] if multi else []))

# ================================================================ 8 BROADCASTERS
s = T[7]
set_text(sid(s, 4), "Broadcaster\vPerformance")
nets = B["by_network"]
net_markets = {}
for r in D["audit_rows"]:
    net_markets.setdefault(r["n"], set()).add(r["m"])
tb = sid(s, 17).table
for j, h in enumerate(["Broadcaster", "Markets", "Broadcasts", "Broadcast Coverage (HH:MM:SS)", "Audience"]):
    cell(tb.cell(0, j), h)
top_n = nets[:12]
def mk_list(n):
    ms = sorted(net_markets[n]); return ms[0] if len(ms) == 1 else f"{len(ms)} markets"
fill_rows(tb, [[x["k"], mk_list(x["k"]), n0(x["n"]), hms(x["hours"]), n0(x["aud"])] for x in top_n])
fill_rows(tb, [[f"Total ({K['networks']} broadcasters)", f"{K['markets']} markets", n0(K["broadcasts"]),
                hms(K["hours"]), n0(K["audience"])]], start=13)
set_text(sid(s, 9), "BROADCAST AUDIENCE BY BROADCASTER")
set_text(sid(s, 21), "VIEWER HOURS BY TOURNAMENT DAY")
replace(sid(s, 24).chart, [x["k"] for x in rd], [("Viewer Hours", [x["vh"] for x in rd])], FMT_AUD)
set_text(sid(s, 22),
    f"{nets[0]['k']} was the leading broadcaster with {m(nets[0]['aud'])} viewers ({pct(nets[0]['aud'], K['audience'])}), "
    f"followed by {nets[1]['k']} ({m(nets[1]['aud'])}) and {nets[2]['k']} ({m(nets[2]['aud'])}).",
    (lambda busiest: f"{busiest['k']} carried the most broadcasts ({n0(busiest['n'])}) across "
     f"{len(net_markets[busiest['k']])} market(s) and {busiest['hours']:,.0f} hours of coverage.")(max(nets, key=lambda x: x["n"])),
    f"Total viewing reached {m(K['viewer_hours'])} viewer hours, {pct(K['live_viewer_hours'], K['viewer_hours'])} of which "
    f"came from live coverage. {d4['k']} alone generated {m(d4['vh'])} viewer hours.")

# ================================================================ 9 FORMATS
s = T[8]
ty = {x["k"]: x for x in B["by_type"]}
order = ["Live", "Highlights", "Repeat"]
replace(sid(s, 65).chart, order, [("Audience", [ty[k]["aud"] for k in order])])
replace(sid(s, 68).chart, order, [("Coverage", [ty[k]["hours"] for k in order])])
tb = sid(s, 70).table
fill_rows(tb, [[k, hms(ty[k]["hours"]), n0(ty[k]["aud"])] for k in order])
fill_rows(tb, [["Total", hms(K["hours"]), n0(K["audience"])]], start=4)
md = {x["k"]: x for x in B["by_media"]}
mo = ["Linear", "Digital"]
for cid in (67, 69):
    ch = sid(s, cid).chart
    replace(ch, mo, [("Audience" if cid == 67 else "Coverage", [md[k]["aud" if cid == 67 else "hours"] for k in mo])])
    point_color(ch, 0, ACC1); point_color(ch, 1, ACC3)
tb2 = sid(s, 72).table
tb2._tbl.remove(tb2._tbl.findall(qn("a:tr"))[2])   # drop the grey middle row
cell(tb2.cell(0, 0), "Platform")
fill_rows(tb2, [[k, hms(md[k]["hours"]), n0(md[k]["aud"])] for k in mo])
fill_rows(tb2, [["Total", hms(K["hours"]), n0(K["audience"])]], start=3)
tb2.rows[1].height = tb2.rows[2].height = Emu(int((Inches(2.66) - tb2.rows[0].height - tb2.rows[3].height) / 2))
set_text(sid(s, 64), "AUDIENCE SHARE BY PLATFORM")
set_text(sid(s, 61), "TOP PLATFORMS")
set_text(sid(s, 58), "COVERAGE SHARE BY PLATFORM")
set_text(sid(s, 73),
    f"Live programming was the strongest driver of audience, accounting for {pct(ty['Live']['aud'], K['audience'])} of "
    f"the cumulative audience from {pct(ty['Live']['hours'], K['hours'])} of broadcast hours.",
    f"Highlights contributed {m(ty['Highlights']['aud'])} ({pct(ty['Highlights']['aud'], K['audience'])}) from just "
    f"{ty['Highlights']['hours']:,.0f} hours, the most efficient format per hour. Repeats made up "
    f"{pct(ty['Repeat']['hours'], K['hours'])} of coverage but {pct(ty['Repeat']['aud'], K['audience'])} of audience.",
    f"Audience was split almost evenly between linear TV ({pct(md['Linear']['aud'], K['audience'])}) and digital "
    f"({pct(md['Digital']['aud'], K['audience'])}), although digital accounted for "
    f"{pct(md['Digital']['hours'], K['hours'])} of broadcast hours through streaming and OTT platforms.")

# ================================================================ 11 TV NEWS (replaces social)
s = T[10]
set_text(sid(s, 4), "TV News\vCoverage & Reach")
remove(sid(s, 20))
tbl_shape = sid(s, 22)
tbl_shape.top = Inches(0.66)
tb = tbl_shape.table
per = {x["k"]: x for x in TV["by_period"]}
po = [k for k in ["Pre-Event", "Event", "Post-Event"] if k in per] + [k for k in per if k not in ("Pre-Event", "Event", "Post-Event")]
po = po[:3]
resize_rows(tb, len(po), proto_idx=0)
cell(tb.cell(0, 0), "Event Period"); cell(tb.cell(0, 1), "News Items")
fill_rows(tb, [[k, n0(per[k]["n"])] for k in po])
fill_rows(tb, [["Total", n0(TV["items"])]], start=len(po) + 1)
# colour the period cells like the template (red / grey / blue)
for i, bg in enumerate([ACC1, ACC2, ACC3][:len(po)], start=1):
    c0, c1 = tb.cell(i, 0), tb.cell(i, 1)
    c0.fill.solid(); paint(c0.fill.fore_color, bg)
    c1.fill.solid(); paint(c1.fill.fore_color, bg, 0.8)
tvd = TV["by_date"]
ch = sid(s, 24).chart
replace(ch, [dlabel(x["k"]) for x in tvd], [("News Items", [x["n"] for x in tvd])], FMT_INT)
set_text(sid(s, 9), "TV NEWS ITEMS BY DATE")
tvc = TV["by_country"][:7]
replace(sid(s, 25).chart, [x["k"] for x in tvc], [("Audience", [x["aud"] for x in tvc])], FMT_AUD)
set_text(sid(s, 15), "TV NEWS AUDIENCE BY COUNTRY")
set_text(sid(s, 23), f"*Broadcast news items referencing {EV['name']}, {dlabel(tvd[0]['k'])}–{dlabel(tvd[-1]['k'])} 2026")
ev = per.get("Event") or max(per.values(), key=lambda x: x["n"])
set_text(sid(s, 5),
    f"{EV['name']} featured in {TV['items']} TV news items across {TV['channels']} channels in "
    f"{TV['countries']} countries, reaching a cumulative news audience of {m(TV['audience'], 1)} with an estimated "
    f"advertising value of {usd(TV['value'])}.",
    f"Tournament-week coverage accounted for {n0(ev['n'])} items and {m(ev['aud'], 1)} viewers "
    f"({pct(ev['aud'], TV['audience'])})" + (f", while pre-event previews added {n0(per['Pre-Event']['n'])} items." if "Pre-Event" in per else "."),
    (lambda most: f"{TV['by_country'][0]['k']} delivered the largest news audience ({m(TV['by_country'][0]['aud'], 1)}), "
     f"while {most['k']} generated the most items ({n0(most['n'])}).")(max(TV["by_country"], key=lambda x: x["n"])))

# ================================================================ 12 ONLINE PRESS
s = T[11]
set_text(sid(s, 2), "Online Press\vCoverage & Reach")
cell(sid(s, 22).table.cell(1, 0), f"{n0(PR['articles'])}*")
pd_ = PR["by_date"]
_live = sorted(r["d"] for r in D["audit_rows"] if r["t"] == "Live") or sorted(r["d"] for r in D["audit_rows"])
LIVE0, LIVE1 = _live[0], _live[-1]
replace(sid(s, 23).chart, [dlabel(x["k"]) for x in pd_], [("Online Press Articles", [x["n"] for x in pd_])], FMT_INT)
set_text(sid(s, 13), "ONLINE PRESS ARTICLES BY DATE")
pc = PR["by_country"][:6]
replace(sid(s, 21).chart, [x["k"] for x in pc], [("Online Press Articles", [x["n"] for x in pc])], FMT_INT)
set_text(sid(s, 16), "ONLINE PRESS ARTICLES BY COUNTRY")
glob = PR["articles"] - sum(x["n"] for x in PR["by_country"])
set_text(sid(s, 24), f"*Includes {n0(glob)} global / pan-regional articles not assigned to a country")
pk = max(pd_, key=lambda x: x["n"])
set_text(sid(s, 7),
    f"Online press generated {n0(PR['articles'])} articles across {PR['countries']} countries and "
    f"{n0(PR['publications'])} publications, with a combined potential reach of {m(PR['reach'], 1)}.",
    f"Daily volume peaked on {dlabel(pk['k'])} with {n0(pk['n'])} articles, "
    + ("in the build-up to the event" if pk["k"] < LIVE0 else "during tournament week" if pk["k"] <= LIVE1 else "after the event")
    + f"; {n0(sum(x['n'] for x in pd_ if LIVE0 <= x['k'] <= LIVE1))} articles were published during the "
    f"live-broadcast window ({dlabel(LIVE0)}–{dlabel(LIVE1)}).",
    f"{pc[0]['k']} publications led at {n0(pc[0]['n'])} articles ({pct(pc[0]['n'], PR['articles'])}), followed by "
    f"{pc[1]['k']} ({n0(pc[1]['n'])}), {pc[2]['k']} ({n0(pc[2]['n'])}) and {pc[3]['k']} ({n0(pc[3]['n'])}).")

# ================================================================ 14 PARTNER LEADERBOARD (dup of slide 6)
s = leader
set_text(sid(s, 5), "PARTNER ANALYSIS")
set_text(sid(s, 2), "Partner Value Overview")
tb = sid(s, 17).table
for j, h in enumerate(["Partner", "Broadcast Exposure (HH:MM:SS)", "Total Sponsor Value"]):
    cell(tb.cell(0, j), h)
lead, other = (SP, []) if len(SP) <= 11 else (SP[:10], SP[10:])
body = [[x["name"], secs_hms(x["exposure_secs"]), usd(x["total_value"])] for x in lead]
if other:
    body.append([f"Other Partners ({len(other)})", secs_hms(sum(x["exposure_secs"] for x in other)),
                 usd(sum(x["total_value"] for x in other))])
resize_rows(tb, len(body))
fill_rows(tb, body)
fill_rows(tb, [["Total", secs_hms(sum(x["exposure_secs"] for x in SP)), usd(tot_val)]], start=len(body) + 1)
set_row_height(tb, 3.31 / (len(body) + 2))
set_text(sid(s, 9), "PARTNER VALUE LEADERBOARD")
set_text(sid(s, 12), "BROADCAST SPONSOR VALUE BY PARTNER")
bl = sorted(SP, key=lambda x: -x["broadcast_value"])[:10]
replace(sid(s, 15).chart, [abbr.get(x["name"], x["name"]) for x in bl], [("Broadcast Value", [x["broadcast_value"] for x in bl])], FMT_USD)
mlgv = max(SP, key=lambda x: x["broadcast_value"])
over1m = [x["name"] for x in SP[:12] if x["total_value"] >= 1e6 and x is not SP[0] and x is not mlgv]
set_text(sid(s, 6),
    f"The {len(SP)} monitored brands generated a combined {usd(tot_val, 1)} in sponsor value from "
    f"{exp_hrs:,.0f} hours of world-feed brand exposure, with {100*sec_share:.1f}% coming from secondary media "
    f"(online press and TV news).",
    f"{SP[0]['name']} led total value at {usd(SP[0]['total_value'], 1)}, with "
    f"{pct(SP[0]['broadcast_value'], SP[0]['total_value'])} coming from broadcast. "
    f"{mlgv['name']} was the most valuable on-air property, delivering "
    f"{usd(mlgv['broadcast_value'])} in broadcast value from {secs_hms(mlgv['exposure_secs'])} of exposure.",
    *([f"{', '.join(over1m[:-1])} and {over1m[-1]} each exceeded {CUR}1m in total value."] if len(over1m) > 1 else []))

# ================================================================ PARTNER SLIDES
def asset_rows(x):
    base = [a for a in x["assets"] if a["k"] != "Other" and (a["secs"] or a["value"])][:5]
    tb_val = sum(a["value"] for a in x["assets"]) or 0
    out = []
    for a in base:
        out.append([a["k"], secs_hms(a["secs"]), a["per_hour"] or "–",
                    pct(a["value"], tb_val) if tb_val else "–",
                    usd(a["ave"]) if a["ave"] else "–", usd(a["value"]) if a["value"] else "–"])
    return out

for x, s in zip(SP, partner_slides):
    nm = x["name"]
    title = sid(s, 5)
    set_text(title, nm.upper(), size=12 if len(nm) > 22 else None)
    remove(sid(s, 46))
    box = sid(s, 8)
    box.text_frame.text = nm
    f = box.text_frame.paragraphs[0].runs[0].font
    f.size, f.bold = Pt(18 if len(nm) < 20 else 13), True; paint(f.color, DK1)
    box.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    box.text_frame.word_wrap = True
    set_text(sid(s, 11), secs_hms(x["exposure_secs"]))
    set_text(sid(s, 14), x["exposure_per_hour"] or "–")
    set_text(sid(s, 17), usd(x["ave"], 1))
    set_text(sid(s, 20), f"{x['siq']:.2f}" if x["siq"] else "–")
    set_text(sid(s, 23), usd(x["total_value"], 1 if x["total_value"] >= 1e6 else 1))
    chn = x["channels"]
    cats = ["Broadcast", "Online Press", "TV News"]
    vals = [chn.get("Broadcast", {}).get("value", 0), chn.get("Online Press", {}).get("value", 0),
            chn.get("Broadcast News", {}).get("value", 0)]
    dch = sid(s, 31).chart
    replace(dch, cats, [("Share", vals)])
    for i, c in enumerate((ACC1, ACC2, ACC3)): point_color(dch, i, c)
    hide_small_labels(dch, vals)
    # asset table
    tb = sid(s, 26).table
    rows = asset_rows(x)
    cell(tb.cell(1, 3), "Value Share")
    resize_rows(tb, max(len(rows), 1), first_body=2, keep_tail=0)
    fill_rows(tb, rows or [["No broadcast asset value recorded", "", "", "", "", ""]], start=2)
    # market chart
    pm = [p for p in x["press_markets"] if p["value"] > 0][:8]
    if pm:
        set_text(sid(s, 34), "ONLINE PRESS SPONSOR VALUE BY MARKET")
        replace(sid(s, 38).chart, [p["k"] for p in pm], [("Sponsor Value", [p["value"] for p in pm])], FMT_USD)
    else:
        set_text(sid(s, 34), "BROADCAST EXPOSURE BY ASSET (SECONDS)")
        al = [a for a in x["assets"] if a["secs"]][:8]
        replace(sid(s, 38).chart, [a["k"] for a in al], [("Exposure (secs)", [a["secs"] for a in al])], FMT_INT)
    # top placements panel replaces the photo
    remove(sid(s, 49))
    set_text(sid(s, 41), "TOP ASSET PLACEMENTS")
    tops = x["top_assets"][:6]
    lines = ([(a["k"], usd(a["value"])) for a in tops] if tops else
             [(a["k"], f"{a['secs']:,.0f} secs") for a in x["assets"][:6]])
    tbx = s.shapes.add_textbox(Inches(3.72), Inches(4.22), Inches(2.74), Inches(2.55))
    tf = tbx.text_frame; tf.word_wrap = True
    for i, (k, v) in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        r1 = p.add_run(); r1.text = k.replace(" : ", ": ")
        r1.font.size = Pt(9); paint(r1.font.color, DK1)
        p2 = tf.add_paragraph()
        r2 = p2.add_run(); r2.text = v
        r2.font.size, r2.font.bold = Pt(11), True; paint(r2.font.color, ACC3)
        p2.space_after = Pt(6)
    # commentary
    share_b = vals[0] / x["total_value"] if x["total_value"] else 0
    top_ch = cats[max(range(3), key=lambda i: vals[i])]
    lead_mkt = f" Online press value was led by {pm[0]['k']} ({usd(pm[0]['value'])})." if pm else ""
    best = (f"{tops[0]['k'].replace(' : ', ' – ')} was the single most valuable placement at {usd(tops[0]['value'])}."
            if tops else f"{x['mvp_asset']} delivered the most on-screen exposure.")
    paras = [f"{nm} generated {usd(x['total_value'])} in sponsor value at {EV['name']} from "
             f"{secs_hms(x['exposure_secs'])} of world-feed brand exposure and an AVE of {usd(x['ave'], 1)}.",
             f"{top_ch} was the largest contributor ({pct(max(vals), sum(vals) or 1)} of value). {best}{lead_mkt}"]
    if x["note"]:
        paras.append("Note: values taken from the tab's media-source breakdown, which did not reconcile with its headline figures.")
    set_text(sid(s, 6), *paras)

# ================================================================ APPENDIX
def market_table(slide, chunk, title, total_row):
    tb = sid(slide, 14).table
    for j, h in enumerate(["Market", "Top Broadcaster", "Broadcasts", "Broadcast Coverage (HH:MM:SS)", "Audience"]):
        cell(tb.cell(0, j), h)
    resize_rows(tb, len(chunk))
    fill_rows(tb, [[x["k"], x["top_network"], n0(x["n"]), hms(x["hours"]), n0(x["aud"])] for x in chunk])
    fill_rows(tb, [total_row], start=len(chunk) + 1)
    set_row_height(tb, 0.215)
    shrink_table(tb, 8.5)
    set_text(sid(slide, 9), title)

half = (len(mk) + 1) // 2
for sl, chunk, part in ((app1, mk[:half], 1), (app2, mk[half:], 2)):
    set_text(sid(sl, 6), "APPENDIX")
    set_text(sid(sl, 4), f"Broadcast Market\vDetail ({part}/2)")
    sub = (["Subtotal", "", n0(sum(x["n"] for x in chunk)), hms(sum(x["hours"] for x in chunk)),
            n0(sum(x["aud"] for x in chunk))] if part == 1 else
           ["Total (all markets)", "", n0(K["broadcasts"]), hms(K["hours"]), n0(K["audience"])])
    market_table(sl, chunk, f"BROADCAST MARKET DETAIL – MARKETS {1 if part == 1 else half + 1}–{half if part == 1 else len(mk)}", sub)
src = B["by_source"]
replace(sid(app1, 19).chart, [x["k"] for x in src], [("Audience", [x["aud"] for x in src])], FMT_AUD)
set_text(sid(app1, 12), "AUDIENCE BY DATA SOURCE")
rt = B["rated"]
replace(sid(app2, 19).chart, [("Rated" if x["k"] == "Yes" else "Not Rated") for x in rt], [("Audience", [x["aud"] for x in rt])], FMT_AUD)
set_text(sid(app2, 12), "AUDIENCE: RATED VS NON-RATED PROGRAMMES")
srcd = {x["k"]: x for x in src}
set_text(sid(app1, 15),
    "Methodology: broadcast data covers every monitored programme (live, highlights and repeats) aired "
    f"{dlabel(B['by_date'][0]['k'])}–{dlabel(B['by_date'][-1]['k'])} 2026.",
    "Cumulative audience is the sum of final programme audiences; viewer hours are total programme watch time.",
    f"Audiences come from LIV Golf data ({pct(srcd['LIV']['aud'], K['audience'])}), market estimates "
    f"({pct(srcd['Estimate']['aud'], K['audience'])}), BARB, Kantar Spain and Glance.",
    size=11)
notes = ["Data notes: sponsor values are taken from each brand's report tab. Where a tab's headline figures did not "
         "reconcile with its media-source breakdown, the breakdown was used (" +
         ", ".join(x["name"] for x in SP if x["note"]) + ").",
         f"'Re-air' programmes are reported as Repeats. Currency: {CUR}."]
set_text(sid(app2, 15), *notes, size=11)

OUT.parent.mkdir(parents=True, exist_ok=True)
prs.save(OUT)
print("saved", OUT, len(prs.slides), "slides")
