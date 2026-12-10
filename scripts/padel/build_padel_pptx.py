"""Refill a previous Premier Padel report (the "Padel Template") with a new event's Report Builder data.

Usage: python build_padel_pptx.py TEMPLATE.pptx CONFIG.json OUT_DIR [IMAGES_DIR]
Reads OUT_DIR/data.json (from extract_rb_json.py) and OUT_DIR/logos/, writes OUT_DIR/<event> <year> Media Report.pptx.
IMAGES_DIR (or config "images_dir"): photos named "<Sponsor> - <Asset>.jpg"; they fill the partner asset photos
and, via config "general_images" (or the first "<Event> - *" files), the title and broadcast slides.

Template slide map (1-based, as in the 66-slide Germany P2 deck): see reference/padel-template.md.
"""
import copy, datetime as dt, json, re, sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt, Inches, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx_helpers import (walk, sid, set_text, remove, cell, resize_rows, fill_rows, set_row_height, replace,
                          set_label_fmt, hide_small_labels, point_color, peak_labels, paint, dup_slide, after_id,
                          ACC1, ACC2, ACC3, ACC4, DK1, WHITE)

if len(sys.argv) < 4:
    sys.exit(__doc__)
TEMPLATE, CFG_PATH, OUT_DIR = Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3])
CFG = json.loads(CFG_PATH.read_text(encoding="utf-8-sig"))
D = json.loads((OUT_DIR / "data.json").read_text(encoding="utf-8"))
EV, K, TB, SP, SOC = D["event"], D["kpi"], D["tables"], D["sponsors"], D["social"]
NAME = EV["name"]                                    # e.g. "Milano P1"
TAG = CFG.get("event_tag", f"QATAR AIRWAYS PREMIER PADEL TOUR – {NAME.upper()}")
CUR = CFG.get("currency_symbol", "$")
OUT = OUT_DIR / f"{NAME} {CFG.get('year', '2026')} Media Report.pptx"
MIN_VALUE = float(CFG.get("partner_slide_min_value", 100000))
IMG_DIR = Path(sys.argv[4]) if len(sys.argv) > 4 else (Path(CFG["images_dir"]) if CFG.get("images_dir") else None)

# ------------------------------------------------------------------ formatting
def m(v, d=1):
    v = float(v); a = abs(v)
    if a >= 1e9: return f"{v/1e9:.{d}f}bn"
    if a >= 1e6: return f"{v/1e6:.{d}f}m"
    if a >= 1e3: return f"{v/1e3:.0f}k"
    return f"{v:,.0f}"
def usd(v, d=1): return CUR + m(v, d)
def n0(v): return f"{float(v):,.0f}"
def pct(a, b, d=1): return f"{100*float(a)/float(b):.{d}f}%" if b else "0%"
def hms(secs):
    s = int(round(float(secs))); return f"{s//3600}:{s%3600//60:02d}:{s%60:02d}"
def mmss(secs):
    s = int(round(float(secs))); return f"{s//60:02d}:{s%60:02d}"
def dshort(iso): return dt.date.fromisoformat(iso).strftime("%d/%m/%y")
def dlong(iso):
    d = dt.date.fromisoformat(iso); suf = "th" if 11 <= d.day <= 13 else {1: "st", 2: "nd", 3: "rd"}.get(d.day % 10, "th")
    return f"{d.day}{suf} {d.strftime('%B')}"
FMT_AUD = '[>=1000000]0.0,,"m";[>=1000]0,"k";0'
FMT_USD = f'[>=1000000]"{CUR}"0.0,,"m";[>=1000]"{CUR}"0,"k";"{CUR}"0'
FMT_INT = '#,##0'
FMT_PCT = '0%'
short = lambda n: CFG.get("short_names", {}).get(n, n)

rows = lambda tid: TB.get(tid, {}).get("rows", [])
total = lambda tid: TB.get(tid, {}).get("total") or {}
top = lambda tid, key, n=None, excl=(): sorted([r for r in rows(tid) if r["k"] not in excl], key=lambda r: -r.get(key, 0))[:n]

# ------------------------------------------------------------------ deck-level helpers
def replace_in_runs(prs, pairs):
    """Replace text inside runs across slides, layouts and master (keeps formatting)."""
    def frames(shapes):
        for s in walk(shapes):
            if s.has_text_frame: yield s.text_frame
            if getattr(s, "has_table", False) and s.has_table:
                for r in s.table.rows:
                    for c in r.cells: yield c.text_frame
    containers = list(prs.slides) + list(prs.slide_layouts) + [prs.slide_master]
    for c in containers:
        for tf in frames(c.shapes):
            for p in tf.paragraphs:
                for r in p.runs:
                    t = r.text
                    for a, b in pairs: t = t.replace(a, b)
                    if t != r.text: r.text = t

def empty_picture(pic, caption):
    """Swap a filled picture placeholder for an empty one of the same idx, with a caption, so users can drop in a photo."""
    el = pic._element
    ph = el.find(".//" + qn("p:ph"))
    xfrm = el.find(".//" + qn("a:xfrm"))
    sp = etree.SubElement(el.getparent(), qn("p:sp"))
    el.addprevious(sp); el.getparent().remove(el)
    nv = etree.SubElement(sp, qn("p:nvSpPr"))
    cnv = etree.SubElement(nv, qn("p:cNvPr")); cnv.set("id", str(pic.shape_id)); cnv.set("name", pic.name)
    etree.SubElement(etree.SubElement(nv, qn("p:cNvSpPr")), qn("a:spLocks")).set("noGrp", "1")
    nvpr = etree.SubElement(nv, qn("p:nvPr"))
    if ph is not None: nvpr.append(copy.deepcopy(ph))
    sppr = etree.SubElement(sp, qn("p:spPr"))
    if xfrm is not None: sppr.append(copy.deepcopy(xfrm))
    fill = etree.SubElement(etree.SubElement(sppr, qn("a:solidFill")), qn("a:schemeClr")); fill.set("val", "bg2")
    tx = etree.SubElement(sp, qn("p:txBody"))
    bp = etree.SubElement(tx, qn("a:bodyPr")); bp.set("anchor", "ctr")
    etree.SubElement(tx, qn("a:lstStyle"))
    p = etree.SubElement(tx, qn("a:p")); ppr = etree.SubElement(p, qn("a:pPr")); ppr.set("algn", "ctr"); ppr.set("marL", "0"); ppr.set("indent", "0")
    etree.SubElement(ppr, qn("a:buNone"))
    r = etree.SubElement(p, qn("a:r")); rpr = etree.SubElement(r, qn("a:rPr")); rpr.set("lang", "en-GB"); rpr.set("sz", "1000"); rpr.set("i", "1")
    sf = etree.SubElement(etree.SubElement(rpr, qn("a:solidFill")), qn("a:schemeClr")); sf.set("val", "tx1")
    etree.SubElement(r, qn("a:t")).text = caption

def swap_picture(slide, pic, image_path=None, text=None, box=None):
    """Replace a (logo) picture with another image fitted inside the same box (or `box` in inches), or with text."""
    l, t, w, h = pic.left, pic.top, pic.width, pic.height
    if box: l, t, w, h = (Inches(v) for v in box)
    remove(pic)
    if image_path and Path(image_path).exists():
        from PIL import Image
        iw, ih = Image.open(image_path).size
        scale = min(w / iw, h / ih)
        nw, nh = int(iw * scale), int(ih * scale)
        slide.shapes.add_picture(str(image_path), l + (w - nw) // 2, t + (h - nh) // 2, nw, nh)
    elif text:
        tb = slide.shapes.add_textbox(l, t, w, h); tf = tb.text_frame; tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; r = p.add_run(); r.text = text
        r.font.bold = True; r.font.size = Pt(16 if len(text) < 12 else 12 if len(text) < 22 else 10); paint(r.font.color, DK1)

# ------------------------------------------------------------------ photos
norm = lambda s: re.sub(r"[^a-z0-9]", "", s.lower())
IMAGES = {}
if IMG_DIR and IMG_DIR.is_dir():
    for f in sorted(IMG_DIR.iterdir()):
        if f.suffix.lower() in (".jpg", ".jpeg", ".png") and " - " in f.stem:
            who, what = f.stem.split(" - ", 1)
            IMAGES.setdefault(norm(who), []).append((what.strip(), f))

def images_for(sponsor, assets, n=4):
    """Best photo per asset (word overlap between asset name and file name), then any unused photo of the sponsor."""
    pool = list(IMAGES.get(norm(sponsor), []))
    out = []
    for a in assets[:n]:
        aw = set(re.findall(r"[a-z0-9]+", a.lower()))
        best = max(pool, key=lambda t: len(aw & set(re.findall(r"[a-z0-9]+", t[0].lower()))), default=None)
        if best and aw & set(re.findall(r"[a-z0-9]+", best[0].lower())):
            out.append((a, best[1])); pool.remove(best)
        else:
            out.append((a, None))
    for i, (lab, f) in enumerate(out):                      # fill gaps with remaining photos (labelled by the photo)
        if f is None and pool:
            what, f2 = pool.pop(0); out[i] = (what, f2)
    while len(out) < n and pool:
        what, f2 = pool.pop(0); out.append((what, f2))
    return out

def general_image(key, default_rank):
    g = CFG.get("general_images", {})
    if g.get(key) and IMG_DIR and (IMG_DIR / g[key]).exists():
        return IMG_DIR / g[key]
    cands = IMAGES.get(norm(NAME), []) + IMAGES.get(norm(CFG.get("tour_name", "")), [])
    return cands[default_rank][1] if len(cands) > default_rank else None

def fill_picture(slide, pic, path):
    """Put a new photo into an existing picture frame, cropped to fill it (keeps frame size, border and position)."""
    from PIL import Image
    _, rId = slide.part.get_or_add_image_part(str(path))
    bf = pic._element.find(qn("p:blipFill"))
    bf.find(qn("a:blip")).set(qn("r:embed"), rId)
    old = bf.find(qn("a:srcRect"))
    if old is not None: bf.remove(old)
    iw, ih = Image.open(path).size
    fa, ia = pic.width / pic.height, iw / ih
    src = etree.Element(qn("a:srcRect"))
    if ia > fa:
        c = int((1 - fa / ia) / 2 * 100000); src.set("l", str(c)); src.set("r", str(c))
    else:
        c = int((1 - ia / fa) / 2 * 100000); src.set("t", str(c)); src.set("b", str(c))
    bf.find(qn("a:blip")).addnext(src)

def photo_or_placeholder(slide, pic, path, caption):
    if path: fill_picture(slide, pic, path)
    else: empty_picture(pic, caption)

def delete_slide(prs, slide):
    for sldId in list(prs.slides._sldIdLst):
        if prs.part.related_part(sldId.rId) is slide.part:
            prs.part.drop_rel(sldId.rId); prs.slides._sldIdLst.remove(sldId); return

def logo_path(sp): return (OUT_DIR / sp["logo"]) if sp.get("logo") else None

def bullets(shape, *paras):
    set_text(shape, *[p for p in paras if p])

# ------------------------------------------------------------------ build
prs = Presentation(TEMPLATE)
T = list(prs.slides)
S = lambda n: T[n - 1]
assert len(T) >= 66, "expects the 66-slide Premier Padel report as template"

# partners: one slide each above the threshold; rest in the 'Other partners' table
big = [s for s in SP if s["total_value"] >= MIN_VALUE]
small = [s for s in SP if s["total_value"] < MIN_VALUE]

# --- structure first: duplicate slide 17 per partner (new part names follow the template's), then drop 18-47.
# python-pptx names a new slide by the slide count, so duplicating after a delete would reuse an existing part name.
partner_slides, prev = [S(17)], S(17)
for _ in big[1:]:
    prev = dup_slide(prs, S(17), prev); partner_slides.append(prev)
for n in range(18, 48):
    delete_slide(prs, S(n))

# ================================================================ 1 TITLE
s = S(1)
set_text(sid(s, 9), NAME)
set_text(sid(s, 7), EV.get("dates") or "")
photo_or_placeholder(s, sid(s, 10), general_image("title", 0), f"Add {NAME} event photo")

# ================================================================ 2 CONTENTS
cell(sid(S(2), 11).table.cell(0, 1), f"{NAME} {CFG.get('year', '2026')}")

# ================================================================ 3 KEY FINDINGS (was Recommendations)
s = S(3)
set_text(sid(s, 17), "KEY FINDINGS")
bc_share = K["value_by_media"].get("Broadcast", 0) / K["sponsor_value"]
top_ch = top("broadcast-by-channel", "value", 1)[0]
assets = top("broadcast-by-asset", "value", 3)
bc_val = total("broadcast-by-asset").get("value") or K["value_by_media"].get("Broadcast", 1)
dom = EV.get("domestic_market", "")
dom_b = next((r for r in rows("broadcast-by-country") if r.get("domestic")), {})
dom_p = next((r for r in rows("online-press-by-country") if r.get("domestic")), {})
findings = [
    (usd(K["sponsor_value"]), f"Broadcast delivered {pct(K['value_by_media'].get('Broadcast', 0), K['sponsor_value'])} of the "
     f"{usd(K['sponsor_value'])} total sponsor value. {top_ch['k']} alone generated {usd(top_ch['value'])} from "
     f"{m(top_ch['aud'])} viewers, the single most valuable channel at the event."),
    (usd(assets[0]["value"]), f"The {assets[0]['k']} was the most valuable asset type, delivering {usd(assets[0]['value'])} "
     f"({pct(assets[0]['value'], bc_val)} of broadcast value), ahead of the {assets[1]['k']} ({usd(assets[1]['value'])}) "
     f"and {assets[2]['k']} ({usd(assets[2]['value'])})."),
    (n0(dom_p.get("n", 0)), f"{dom}, the host market, produced {n0(dom_p.get('n', 0))} online articles "
     f"({pct(dom_p.get('n', 0), K['articles'], 0)} of press coverage) and {m(dom_b.get('aud', 0))} broadcast viewers "
     f"across {hms(dom_b.get('dur', 0)).split(':')[0]} hours of coverage."),
]
for box_id, (big_num, text) in zip((34, 27, 35), findings):
    set_text(sid(s, box_id), text)
for pid in (19, 6, 9):
    remove(sid(s, pid))
for rid in (32, 37, 11, 14, 16, 23, 25, 4):
    try: remove(sid(s, rid))
    except KeyError: pass
for x, (big_num, _) in zip((0.39, 4.77, 9.12), findings):
    tb = s.shapes.add_textbox(Inches(x), Inches(5.0), Inches(3.86), Inches(1.4))
    tf = tb.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = big_num; r.font.size = Pt(40); r.font.bold = True; r.font.name = "+mj-lt"; paint(r.font.color, ACC1)

# ================================================================ 5 KEY MEDIA METRICS
s = S(5)
set_text(sid(s, 10), m(K["linear_audience"]))
set_text(sid(s, 6), m(K["digital_audience"]))
set_text(sid(s, 32), f"{K['coverage_hours']:,.0f} hrs")
set_text(sid(s, 38), "Total Posts", n0(K["social_posts"]))
plat = {r["k"].lower(): r["static"] + r["video"] for r in SOC["by_platform"]}
for shape_id, key in ((48, "instagram"), (31, "facebook"), (37, "youtube"), (84, "x"), (40, "tiktok")):
    set_text(sid(s, shape_id), n0(plat.get(key, 0)))
set_text(sid(s, 112), "Total", "Articles", n0(K["articles"]))
pc = top("online-press-by-country", "n", 3, excl=("Global",))
set_text(sid(s, 115), *[f"{r['k']}: {n0(r['n'])}" for r in pc])
vm = K["value_by_media"]
set_text(sid(s, 2), usd(K["sponsor_value"]))
set_text(sid(s, 65), usd(vm.get("Broadcast", 0)))
set_text(sid(s, 34), usd(vm.get("Social Media", 0) + vm.get("Social Video", 0)))
set_text(sid(s, 68), usd(vm.get("Online Press", 0)))

# ================================================================ 6 KEY SPONSORSHIP METRICS
s = S(6)
ta = top("broadcast-by-asset", "value", 5)
replace(sid(s, 21).chart, [r["k"] for r in ta][::-1], [("", [r["value"] for r in ta][::-1])], FMT_USD)
by_exp = sorted(SP, key=lambda x: -x["broadcast"]["exposure_secs"])
tot_exp = sum(x["broadcast"]["exposure_secs"] for x in SP) or 1
n_named = 25
cats = [short(x["name"]) for x in by_exp[:n_named]] + (["Other sponsors"] if by_exp[n_named:] else [])
vals = [x["broadcast"]["exposure_secs"] / tot_exp for x in by_exp[:n_named]] + \
       ([sum(x["broadcast"]["exposure_secs"] for x in by_exp[n_named:]) / tot_exp] if by_exp[n_named:] else [])
replace(sid(s, 14).chart, cats, [("Series 1", vals)], FMT_PCT)
hide_small_labels(sid(s, 14).chart, vals, 0.03)
bd = sorted(rows("broadcast-by-day"), key=lambda r: r["k"])
n_days = int(CFG.get("competition_days", 7))
comp = bd[:n_days]
replace(sid(s, 18).chart, [f"Day {i+1}" for i in range(len(comp))], [("Series 1", [r["value"] for r in comp])], FMT_USD)

# ================================================================ 7 TOP SPONSORS
s = S(7)
t5 = SP[:5]
replace(sid(s, 11).chart, [short(x["name"]) for x in t5], [("", [x["total_value"] for x in t5])], FMT_USD)
for pic_id, cx, x in zip((6, 10, 18, 22, 24), (1.46, 2.53, 3.56, 4.59, 5.62), t5):
    swap_picture(s, sid(s, pic_id), logo_path(x), short(x["name"]), box=(cx - 0.5, 5.62, 1.0, 0.62))
mid, low = SP[5:19], SP[19:32]
# horizontal bar charts draw the first category at the bottom, so feed them reversed
# Events with fewer sponsors (e.g. FIP World Cup, 14): a bar chart with no sponsors is removed and the one beside it
# takes its width (PowerPoint charts cannot be empty).
mid_ch, low_ch = sid(s, 26), sid(s, 28)
right_edge = low_ch.left + low_ch.width
if low:
    replace(low_ch.chart, [short(x["name"]) for x in low][::-1], [("Series 1", [x["total_value"] for x in low][::-1])], FMT_USD)
else:
    remove(low_ch)
    mid_ch.width = right_edge - mid_ch.left
if mid:
    replace(mid_ch.chart, [short(x["name"]) for x in mid][::-1], [("Series 1", [x["total_value"] for x in mid][::-1])], FMT_USD)
else:
    remove(mid_ch)

# ================================================================ 9 BROADCAST: MARKETS & CONTINENTS
s = S(9)
tb = sid(s, 10).table
mk = top("broadcast-by-country", "aud", 10)
fill_rows(tb, [[r["k"], n0(r["aud"]), hms(r["dur"])] for r in mk], start=2)
bt = D["media"]["Broadcast"]
fill_rows(tb, [["Total", n0(bt["aud"]), hms(bt["dur"])]], start=12)
ct = top("broadcast-by-continent", "aud")
replace(sid(s, 15).chart, [r["k"] for r in ct], [("Audience", [r["aud"] for r in ct]),
                                                 ("Coverage Hours", [r["dur"] / 3600 for r in ct])])
set_label_fmt(sid(s, 15).chart, FMT_AUD)
for ser_i, ser in enumerate(sid(s, 15).chart._chartSpace.iter(qn("c:ser"))):
    if ser_i == 1:
        for nf in ser.iter(qn("c:numFmt")): nf.set("formatCode", "#,##0"); nf.set("sourceLinked", "0")
photo_or_placeholder(s, sid(s, 11), general_image("broadcast_markets", 1), f"Add {NAME} broadcast image")
glob = next((r for r in mk if r["k"] == "Global"), None)
bullets(sid(s, 5),
        f"{m(bt['aud'], 2)} viewers followed the {CFG.get('year', '2026')} {NAME} across {len(rows('broadcast-by-country'))} "
        f"broadcast markets, with {n0(bt['n'])} programmes delivering {K['coverage_hours']:,.0f} hours of coverage.",
        (f"Global digital feeds accounted for {m(glob['aud'])} viewers ({pct(glob['aud'], bt['aud'], 0)}); "
         if glob else "") + f"the host market {dom} added {m(dom_b.get('aud', 0))} viewers across "
        f"{hms(dom_b.get('dur', 0))} of coverage.")

# ================================================================ 10 BROADCASTERS
s = S(10)
tb = sid(s, 10).table
nw = top("broadcast-by-network", "aud", 10)
fill_rows(tb, [[r["k"], n0(r["aud"]), hms(r["dur"])] for r in nw], start=2)
fill_rows(tb, [["Total", n0(bt["aud"]), hms(bt["dur"])]], start=12)
n7 = nw[:7]
replace(sid(s, 16).chart, [r["k"] for r in n7], [("Audience", [r["aud"] for r in n7]),
                                                 ("Coverage Hours", [r["dur"] / 3600 for r in n7])])
set_label_fmt(sid(s, 16).chart, FMT_AUD)
for ser_i, ser in enumerate(sid(s, 16).chart._chartSpace.iter(qn("c:ser"))):
    if ser_i == 1:
        for nf in ser.iter(qn("c:numFmt")): nf.set("formatCode", "#,##0"); nf.set("sourceLinked", "0")
photo_or_placeholder(s, sid(s, 11), general_image("broadcasters", 2), f"Add {NAME} broadcast image")
longest = max(nw, key=lambda r: r["dur"])
bullets(sid(s, 5),
        f"{nw[0]['k']} and {nw[1]['k']} were the core channels for viewership with {m(nw[0]['aud'])} and "
        f"{m(nw[1]['aud'])} viewers respectively, together {pct(nw[0]['aud'] + nw[1]['aud'], bt['aud'], 0)} of the total.",
        f"{longest['k']} provided the most extensive schedule with {hms(longest['dur'])} of coverage. "
        f"{nw[2]['k']} ({m(nw[2]['aud'])}) and {nw[3]['k']} ({m(nw[3]['aud'])}) were the next largest audiences.")

# ================================================================ 11 PROGRAMME & BROADCASTER TYPES
s = S(11)
pt = {r["k"]: r for r in rows("broadcast-by-programme-type")}
po = [k for k in ("Live", "Repeat", "Highlights") if k in pt]
replace(sid(s, 7).chart, po, [("", [pt[k]["aud"] for k in po])], FMT_PCT)
replace(sid(s, 79).chart, po, [("", [pt[k]["dur"] for k in po])], FMT_PCT)
tb = sid(s, 10).table
fill_rows(tb, [[k, n0(pt[k]["aud"]), hms(pt[k]["dur"])] for k in po], start=2)
fill_rows(tb, [["Total", m(bt["aud"]), hms(bt["dur"])]], start=5)
ctt = {r["k"]: r for r in rows("broadcast-by-channel-type")}
co = [k for k in ("Digital", "Pay-TV", "FTA") if k in ctt]
replace(sid(s, 14).chart, co, [("", [ctt[k]["aud"] for k in co])], FMT_PCT)
replace(sid(s, 20).chart, co, [("", [ctt[k]["dur"] for k in co])], FMT_PCT)
tb = sid(s, 19).table
fill_rows(tb, [[k, n0(ctt[k]["aud"]), hms(ctt[k]["dur"])] for k in co], start=2)
fill_rows(tb, [["Total", m(bt["aud"]), hms(bt["dur"])]], start=5)
live = pt.get("Live", {})
pay = ctt.get("Pay-TV", {})
bullets(sid(s, 8),
        f"Viewership was dominated by Live coverage ({pct(live.get('aud', 0), bt['aud'], 0)}, {m(live.get('aud', 0))}), "
        f"driven by the large digital audiences on {nw[0]['k']} and {nw[1]['k']}.",
        f"Pay-TV broadcasters carried {pct(pay.get('dur', 0), bt['dur'], 0)} of all coverage hours "
        f"({hms(pay.get('dur', 0))}) and reached {m(pay.get('aud', 0))} viewers.")

# ================================================================ 12 BY DATE
s = S(12)
replace(sid(s, 15).chart, [dshort(r["k"]) for r in bd], [("Audience", [r["aud"] for r in bd]),
                                                          ("Sponsor Value", [r["value"] for r in bd])])
peak_labels(sid(s, 15).chart, [FMT_AUD, FMT_USD])
peak = max(bd, key=lambda r: r["aud"])
peak_v = max(bd, key=lambda r: r["value"])
bullets(sid(s, 13),
        f"{dlong(peak['k'])} drove the highest number of viewers ({m(peak['aud'])}), while sponsor value peaked on "
        f"{dlong(peak_v['k'])} at {usd(peak_v['value'])}.",
        f"Coverage continued through to {dlong(bd[-1]['k'])} with repeats and highlights, adding "
        f"{m(sum(r['aud'] for r in bd[n_days:]))} viewers after the final.")

# ================================================================ 14 SOCIAL
s = S(14)
set_text(sid(s, 27), f"{n0(K['social_posts'])} Total Posts")     # social media + social video, one figure
sd = SOC["by_day"]
replace(sid(s, 13).chart, [dshort(r["k"]) for r in sd], [("Posts", [r["static"] + r["video"] for r in sd])])
peak_labels(sid(s, 13).chart, [FMT_INT])
sp7 = sorted(SOC["by_platform"], key=lambda r: -(r["static"] + r["video"]))[:7]
replace(sid(s, 17).chart, [r["k"] for r in sp7], [("Posts", [r["static"] + r["video"] for r in sp7])])
pk = max(sd, key=lambda r: r["static"] + r["video"])
top_pl = SOC["by_platform"][0]
mw = EV["monitoring_window"]
bullets(sid(s, 7),
        f"There were {n0(K['social_posts'])} social media posts relating to {NAME}. {top_pl['k']} was the main driver of volume with {n0(top_pl['static'] + top_pl['video'])} posts "
        f"({pct(top_pl['static'] + top_pl['video'], K['social_posts'], 0)}).",
        f"Posting peaked on {dlong(pk['k'])} with {n0(pk['static'] + pk['video'])} posts. Social content generated "
        f"{m(K['social_engagement'])} engagements and {m(K['video_views'])} video views.")
set_text(sid(s, 8), f"Monitoring period: {dlong(mw[0])} – {dlong(mw[1])}.")
empty_picture(sid(s, 21), "Add social post screenshot")
empty_picture(sid(s, 19), "Add social post screenshot")
sid(s, 19).height = Inches(2.35)

# ================================================================ 15 ONLINE PRESS
s = S(15)
set_text(sid(s, 19), f"{n0(K['articles'])} Total Articles")
pdy = sorted(rows("online-press-by-day"), key=lambda r: r["k"])
replace(sid(s, 13).chart, [dshort(r["k"]) for r in pdy], [("Articles", [r["n"] for r in pdy])])
peak_labels(sid(s, 13).chart, [FMT_INT])
pub = top("online-press-by-publication", "n", 6)
replace(sid(s, 14).chart, [r["k"] for r in pub], [("Articles", [r["n"] for r in pub])])
ppk = max(pdy, key=lambda r: r["n"])
bullets(sid(s, 6),
        f"A total of {n0(K['articles'])} articles relating to the {NAME} were published across "
        f"{len([r for r in rows('online-press-by-country') if r['k'] != 'Global'])} countries, led by {pc[0]['k']} "
        f"({n0(pc[0]['n'])}) and {pc[1]['k']} ({n0(pc[1]['n'])}). {pub[0]['k']} was the most prolific outlet ({n0(pub[0]['n'])}).",
        f"Coverage peaked on {dlong(ppk['k'])} with {n0(ppk['n'])} articles.")
set_text(sid(s, 35), f"Monitoring period: {dlong(mw[0])} – {dlong(mw[1])}.")
empty_picture(sid(s, 16), "Add article screenshot")
empty_picture(sid(s, 18), "Add article screenshot")

# ================================================================ PARTNER SLIDES
MEDIA = ["Broadcast", "Social Media", "Online Press"]               # Social Media = social media + social video
MEDIA_KEYS = {"Broadcast": ("Broadcast",), "Social Media": ("Social Media", "Social Video"), "Online Press": ("Online Press",)}
for x, s in zip(big, partner_slides):
    swap_picture(s, sid(s, 6), logo_path(x), x["name"])
    b = x["broadcast"]
    set_text(sid(s, 46), usd(x["total_ave"]))
    set_text(sid(s, 47), usd(x["total_value"]))
    set_text(sid(s, 48), hms(b["exposure_secs"]))
    set_text(sid(s, 8), mmss(b["exposure_per_hr_secs"]))
    vals = [sum(x["by_media"].get(k, {}).get("value", 0) for k in MEDIA_KEYS[mt]) for mt in MEDIA]
    dch = sid(s, 56).chart
    replace(dch, MEDIA, [("", vals)], FMT_PCT)
    for i, c in enumerate((ACC1, ACC2, ACC4)): point_color(dch, i, c)
    hide_small_labels(dch, vals, 0.04)
    # assets: BVATop row 3 + BVA1..BVA5
    asset_rows = [a for a in x["assets"] if a.get("value", 0) > 0][:6]
    slots = [(sid(s, 32).table, 2)] + [(sid(s, i).table, 0) for i in (4, 9, 11, 12, 13)]
    for (tbl, r), a in zip(slots, asset_rows):
        for j, v in enumerate([a["k"], hms(a.get("exp", 0)), usd(a.get("ave", 0)), usd(a.get("value", 0))]):
            cell(tbl.cell(r, j), v)
    for i in (4, 9, 11, 12, 13)[max(0, len(asset_rows) - 1):]:
        remove(sid(s, i))
    if not asset_rows:
        for j in range(4): cell(sid(s, 32).table.cell(2, j), "–" if j else "No broadcast assets")
    # regions: Table 42 row 3 + 5 one-row tables
    reg = [r for r in x["regions"] if r.get("value", 0) > 0][:6]
    rslots = [(sid(s, 43).table, 2)] + [(sid(s, i).table, 0) for i in (14, 15, 17, 23, 26)]
    for (tbl, r), a in zip(rslots, reg):
        for j, v in enumerate([a["k"], hms(a.get("exp", 0)), usd(a.get("ave", 0)), usd(a.get("value", 0))]):
            cell(tbl.cell(r, j), v)
    for i in (14, 15, 17, 23, 26)[max(0, len(reg) - 1):]:
        remove(sid(s, i))
    if not reg:
        for j in range(4): cell(sid(s, 43).table.cell(2, j), "–" if j else "No broadcast exposure")
    # photo labels + empty photo placeholders
    photos = images_for(x["raw_name"], [a["k"] for a in asset_rows])
    photos += [("Add asset", None)] * (4 - len(photos))
    for lab_id, ph_id, (lab, f) in zip((60, 64, 65, 66), (22, 28, 31, 35), photos):
        set_text(sid(s, lab_id), lab)
        photo_or_placeholder(s, sid(s, ph_id), f, f"Add {NAME} image: {lab}" if lab != "Add asset" else f"Add {NAME} image")
    # commentary
    top_media = MEDIA[max(range(len(MEDIA)), key=lambda i: vals[i])]
    a0 = asset_rows[0] if asset_rows else None
    r0 = reg[0] if reg else None
    bullets(sid(s, 27),
            (f"{x['name']} generated {usd(x['total_value'])} in Sponsor Value at the {NAME} from "
             f"{hms(b['exposure_secs'])} of broadcast brand exposure, with {top_media} contributing "
             f"{pct(max(vals), sum(vals) or 1, 0)} of the total." if b["exposure_secs"] > 0 else
             f"{x['name']} generated {usd(x['total_value'])} in Sponsor Value at the {NAME} with no broadcast "
             f"brand exposure; {top_media} contributed {pct(max(vals), sum(vals) or 1, 0)} of the total."),
            (f"The key driver was the {a0['k']} placement, delivering {usd(a0['value'])} in Sponsor Value"
             + (f"; {r0['k']} was the strongest region at {usd(r0['value'])}." if r0 else ".")) if a0 else
            "Value was generated through secondary media rather than broadcast assets.")

# ================================================================ 48 OTHER PARTNERS (dropped when every sponsor has its own slide)
s = S(48)
if not small:
    delete_slide(prs, s)
else:
  set_text(sid(s, 5), f"Other Partners (under {usd(MIN_VALUE, 0)} Sponsor Value)")
  tshape = sid(s, 43); tb = tshape.table
  cell(tb.cell(0, 1), "Broadcast Exposure"); cell(tb.cell(0, 2), "Exposure per Hour")
  resize_rows(tb, len(small), keep_tail=0)
  fill_rows(tb, [[x["name"], hms(x["broadcast"]["exposure_secs"]), mmss(x["broadcast"]["exposure_per_hr_secs"]),
                  usd(x["total_ave"]), usd(x["total_value"])] for x in small])
  set_row_height(tb, min(0.3, 4.9 / (len(small) + 1)))


# ================================================================ 51-56 BROADCAST AUDIT (countries, then channels)
audit = [("Country", r) for r in top("broadcast-by-country", "aud")] + [("Channel", r) for r in top("broadcast-by-channel", "aud")]
audit_slides = [S(n) for n in range(51, 57)]
per_table = 12
chunks = []
for kind in ("Country", "Channel"):
    lst = [r for k, r in audit if k == kind]
    chunks += [(kind, lst[i:i + per_table]) for i in range(0, len(lst), per_table)]
tables = []
for sl in audit_slides:
    ts = sorted([sh for sh in sl.shapes if sh.has_table], key=lambda sh: sh.left)
    tables += [(sl, t) for t in ts]
for (sl, tshape), chunk in zip(tables, chunks + [None] * len(tables)):
    if chunk is None:
        remove(tshape); continue
    kind, lst = chunk
    tb = tshape.table
    for j, h in enumerate([kind, "Programmes", "Coverage", "Audience"]): cell(tb.cell(0, j), h)
    resize_rows(tb, len(lst), keep_tail=0)
    fill_rows(tb, [[r["k"], n0(r["n"]), hms(r["dur"]), n0(r["aud"])] for r in lst])
for sl in audit_slides:
    if not any(sh.has_table for sh in sl.shapes):
        delete_slide(prs, sl)

# ================================================================ text clean-up across the deck
for old in CFG.get("template_event_tags", []):
    replace_in_runs(prs, [(old, TAG)])
OLD = CFG.get("template_event_name", "Germany P2")      # the event the template report was made for
if OLD and OLD != NAME:
    replace_in_runs(prs, [(OLD.upper(), NAME.upper()), (OLD, NAME)])

OUT.parent.mkdir(parents=True, exist_ok=True)
prs.save(OUT)
print("saved", OUT, len(prs.slides), "slides;", len(big), "partner slides;", len(small), "in other-partners table")
