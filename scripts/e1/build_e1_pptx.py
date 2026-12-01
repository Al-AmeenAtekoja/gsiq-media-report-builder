"""Refill a previous E1 Series report (the 38-slide "E1 template", Luanda 2026 v2) with a new race's Report Builder data.

Usage: python build_e1_pptx.py TEMPLATE.pptx CONFIG.json OUT_DIR [IMAGES_DIR]
Reads OUT_DIR/data.json (from extract_rb_json.py) and OUT_DIR/logos/, writes OUT_DIR/<event> <year> Media Report.pptx.
IMAGES_DIR (or config "images_dir"): photos named "<Sponsor> - <Asset>.jpg" fill the partner asset photos; config
"general_images" {title, summary, markets, broadcasters, assets} fills the event photos. Missing photos stay blank.

Season content: the race-summary table (slide 34) keeps the season's other races and gets this race's row (updated if
the city is already there, added otherwise); the slide-4 "vs. <year> Av." comparisons for audience, broadcasts and
coverage are worked out from it. Value comparisons need config "season_averages". Slide 28 (exposure per race, an
image) is left as it is in the template.

Template slide map (1-based, as in the 38-slide Luanda 2026 v2 deck): see reference/e1-template.md.
"""
import copy, datetime as dt, json, re, sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt, Inches
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx_helpers import (walk, sid, set_text, remove, cell, resize_rows, fill_rows, replace, set_label_fmt,
                          hide_small_labels, peak_labels, paint, dup_slide, chart_data, drop_axis_bounds, DK1)

if len(sys.argv) < 4:
    sys.exit(__doc__)
TEMPLATE, CFG_PATH, OUT_DIR = Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3])
CFG = json.loads(CFG_PATH.read_text(encoding="utf-8-sig"))
D = json.loads((OUT_DIR / "data.json").read_text(encoding="utf-8"))
EV, K, TB, SP, SOC = D["event"], D["kpi"], D["tables"], D["sponsors"], D["social"]
CITY = CFG.get("city") or EV.get("city") or EV["name"]          # e.g. "Luanda"
YEAR = str(CFG.get("year", "2026"))
NAME = CFG.get("event_name") or EV["name"]                        # e.g. "E1 Luanda GP"
GP = f"{CITY} GP"
CUR = CFG.get("currency_symbol", "$")
OLD = CFG.get("template_event_name", "Luanda")                    # the race the template report was made for
OLD_YEAR = str(CFG.get("template_year", "2026"))
OUT = OUT_DIR / f"{NAME} {YEAR} Media Report.pptx"
IMG_DIR = Path(sys.argv[4]) if len(sys.argv) > 4 else (Path(CFG["images_dir"]) if CFG.get("images_dir") else None)
_today = dt.date.today()
REPORT_DATE = CFG.get("report_date") or f"{_today.day} {_today:%B %Y}"
EXCLUDED_ASSETS = CFG.get("value_excluded_assets") or []

# ------------------------------------------------------------------ formatting
def m(v, d=1):
    v = float(v or 0); a = abs(v)
    if a >= 1e9: return f"{v/1e9:.{d}f}bn"
    if a >= 1e6: return f"{v/1e6:.{d}f}m"
    if a >= 1e3: return f"{v/1e3:.{d}f}k" if a < 1e4 else f"{v/1e3:.0f}k"
    return f"{v:,.0f}"
def usd(v, d=1): return CUR + m(v, d)
def money(v): return f"{CUR}{float(v or 0):,.0f}"
def n0(v): return f"{float(v or 0):,.0f}"
def pct(a, b, d=0): return f"{100*float(a)/float(b):.{d}f}%" if b else "0%"
def hms(secs, pad=True):
    s = int(round(float(secs or 0))); h = s // 3600
    return f"{h:02d}:{s%3600//60:02d}:{s%60:02d}" if pad else f"{h}:{s%3600//60:02d}:{s%60:02d}"
def mmss(secs):
    s = int(round(float(secs or 0))); return f"{s//60:02d}:{s%60:02d}"
def iso(d): return dt.date.fromisoformat(d)
def dlong(d):
    d = iso(d) if isinstance(d, str) else d
    suf = "th" if 11 <= d.day <= 13 else {1: "st", 2: "nd", 3: "rd"}.get(d.day % 10, "th")
    return f"{d.day}{suf} {d:%B}"
FMT_AUD = '[>=1000000]0.0,,"m";[>=1000]0,"k";0'        # conditional formats allow three sections at most
FMT_INT_NZ = '#,##0;-#,##0;;'
FMT_K = '0.0,"k";;;'
FMT_THOUS = '#,##0,;;;'
FMT_CUR = f'"{CUR}"#,##0;;;'

rows = lambda tid: TB.get(tid, {}).get("rows", [])
total = lambda tid: TB.get(tid, {}).get("total") or {}
top = lambda tid, key, n=None, excl=(): sorted([r for r in rows(tid) if r["k"] not in excl], key=lambda r: -r.get(key, 0))[:n]
norm = lambda s: re.sub(r"[^a-z0-9]", "", str(s).lower())

# ------------------------------------------------------------------ deck helpers
def replace_in_runs(prs, pairs, skip=()):
    """Replace text inside runs across slides, layouts and master (keeps formatting); `skip`: slides left alone."""
    def frames(shapes):
        for s in walk(shapes):
            if s.has_text_frame: yield s.text_frame
            if getattr(s, "has_table", False) and s.has_table:
                for r in s.table.rows:
                    for c in r.cells: yield c.text_frame
    for c in [x for x in prs.slides if x not in skip] + list(prs.slide_layouts) + [prs.slide_master]:
        for tf in frames(c.shapes):
            for p in tf.paragraphs:
                for r in p.runs:
                    t = r.text
                    for a, b in pairs: t = t.replace(a, b)
                    if t != r.text: r.text = t
                for fld in p._p.findall(qn("a:fld")):          # date / slide-number fields keep cached text
                    at = fld.find(qn("a:t"))
                    if at is not None and at.text:
                        t = at.text
                        for a, b in pairs: t = t.replace(a, b)
                        at.text = t

def set_runs(shape, pairs):
    """Swap whole-run text inside one shape (keeps each run's own formatting). pairs: [(old, new)]."""
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            for a, b in pairs:
                if a in r.text:
                    r.text = r.text.replace(a, b)

def drop_links(shape):
    for el in list(shape._element.iter(qn("a:hlinkClick"))):
        el.getparent().remove(el)

def bullets(shape, *paras):
    set_text(shape, *[p for p in paras if p])

def delete_slide(prs, slide):
    for sldId in list(prs.slides._sldIdLst):
        if prs.part.related_part(sldId.rId) is slide.part:
            prs.part.drop_rel(sldId.rId); prs.slides._sldIdLst.remove(sldId); return

def _caption_body(sp, caption):
    tx = sp.find(qn("p:txBody"))
    if tx is None:
        tx = etree.SubElement(sp, qn("p:txBody"))
    for ch in list(tx): tx.remove(ch)
    bp = etree.SubElement(tx, qn("a:bodyPr")); bp.set("anchor", "ctr"); bp.set("wrap", "square")
    etree.SubElement(tx, qn("a:lstStyle"))
    p = etree.SubElement(tx, qn("a:p")); ppr = etree.SubElement(p, qn("a:pPr")); ppr.set("algn", "ctr")
    etree.SubElement(ppr, qn("a:buNone"))
    r = etree.SubElement(p, qn("a:r")); rpr = etree.SubElement(r, qn("a:rPr")); rpr.set("lang", "en-GB"); rpr.set("sz", "1000"); rpr.set("i", "1")
    sf = etree.SubElement(etree.SubElement(rpr, qn("a:solidFill")), qn("a:schemeClr")); sf.set("val", "tx1")
    etree.SubElement(r, qn("a:t")).text = caption

def blank_picture(pic, caption):
    """Replace a photo (p:pic) with a grey, captioned box in the same place, ready for the user to add a photo."""
    el = pic._element
    xfrm = el.find(".//" + qn("a:xfrm"))
    sp = etree.Element(qn("p:sp"))
    nv = etree.SubElement(sp, qn("p:nvSpPr"))
    cnv = etree.SubElement(nv, qn("p:cNvPr")); cnv.set("id", str(pic.shape_id)); cnv.set("name", pic.name)
    etree.SubElement(nv, qn("p:cNvSpPr")); etree.SubElement(nv, qn("p:nvPr"))
    sppr = etree.SubElement(sp, qn("p:spPr"))
    if xfrm is not None: sppr.append(copy.deepcopy(xfrm))
    etree.SubElement(etree.SubElement(sppr, qn("a:prstGeom")), qn("a:avLst")).getparent().set("prst", "rect")
    etree.SubElement(etree.SubElement(sppr, qn("a:solidFill")), qn("a:schemeClr")).set("val", "bg2")
    _caption_body(sp, caption)
    el.addprevious(sp); el.getparent().remove(el)

def _crop(bf, w, h, path):
    from PIL import Image
    old = bf.find(qn("a:srcRect"))
    if old is not None: bf.remove(old)
    iw, ih = Image.open(path).size
    fa, ia = w / h, iw / ih
    src = etree.Element(qn("a:srcRect"))
    if ia > fa:
        c = int((1 - fa / ia) / 2 * 100000); src.set("l", str(c)); src.set("r", str(c))
    else:
        c = int((1 - ia / fa) / 2 * 100000); src.set("t", str(c)); src.set("b", str(c))
    bf.find(qn("a:blip")).addnext(src)

def fill_photo(slide, shape, path):
    """New photo into an existing frame: a picture (p:pic) or a shape with a picture fill; cropped to fill it."""
    _, rId = slide.part.get_or_add_image_part(str(path))
    el = shape._element
    bf = el.find(qn("p:blipFill")) if el.tag == qn("p:pic") else el.find(qn("p:spPr")).find(qn("a:blipFill"))
    bf.find(qn("a:blip")).set(qn("r:embed"), rId)
    _crop(bf, shape.width, shape.height, path)

def blank_fill(shape, caption):
    """Shape with a picture fill -> grey fill with a caption."""
    sppr = shape._element.find(qn("p:spPr"))
    bf = sppr.find(qn("a:blipFill"))
    fill = etree.Element(qn("a:solidFill")); etree.SubElement(fill, qn("a:schemeClr")).set("val", "bg2")
    if bf is not None: bf.addprevious(fill); sppr.remove(bf)
    _caption_body(shape._element, caption)

def photo(slide, shape, path, caption):
    if path: fill_photo(slide, shape, path)
    elif shape._element.tag == qn("p:pic"): blank_picture(shape, caption)
    else: blank_fill(shape, caption)

def swap_logo(slide, pic, image_path, text):
    l, t, w, h = pic.left, pic.top, pic.width, pic.height
    remove(pic)
    if image_path and Path(image_path).exists():
        from PIL import Image
        iw, ih = Image.open(image_path).size
        sc = min(w / iw, h / ih); nw, nh = int(iw * sc), int(ih * sc)
        slide.shapes.add_picture(str(image_path), l + (w - nw) // 2, t + (h - nh) // 2, nw, nh)
    else:
        tb = slide.shapes.add_textbox(l, t, w, h); tf = tb.text_frame; tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT; r = p.add_run(); r.text = text
        r.font.bold = True; r.font.size = Pt(20 if len(text) < 14 else 14); paint(r.font.color, DK1)

def series_fmt(chart, idx, fmt):
    """Number format of one series' data labels (per-point label overrides are dropped so the format applies)."""
    sers = list(chart._chartSpace.iter(qn("c:ser")))
    if idx >= len(sers): return
    for dls in sers[idx].findall(qn("c:dLbls")):
        for dl in dls.findall(qn("c:dLbl")):
            if dl.find(qn("c:delete")) is None: dls.remove(dl)
        nf = dls.find(qn("c:numFmt"))
        if nf is None:
            nf = etree.Element(qn("c:numFmt")); dls.insert(0, nf)
        nf.set("formatCode", fmt); nf.set("sourceLinked", "0")

def hide_tiny(chart, frac=0.01):
    """Hide labels of bars far too small to read (they would print as 0.0k and overlap)."""
    sers = list(chart.plots[0].series)
    mx = max((v or 0) for s in sers for v in s.values) or 1
    for si, s in enumerate(sers):
        dls = list(chart._chartSpace.iter(qn("c:ser")))[si].find(qn("c:dLbls"))
        if dls is None: continue
        for i, v in enumerate(s.values):
            if (v or 0) < frac * mx:
                dl = etree.Element(qn("c:dLbl"))
                etree.SubElement(dl, qn("c:idx")).set("val", str(i))
                etree.SubElement(dl, qn("c:delete")).set("val", "1")
                dls.insert(0, dl)

def set_label_value(shape, label, value):
    """In a 'Label: value' paragraph, replace the value runs (keeps the label's and value's formatting)."""
    for p in shape.text_frame.paragraphs:
        if p.text.strip().startswith(label):
            runs = p.runs
            i = next((k for k, r in enumerate(runs) if ":" in r.text), None)
            if i is None: continue
            head = runs[i].text.split(":", 1)[0]
            if i + 1 < len(runs):
                runs[i].text = head + ": "
                runs[i + 1].text = value
                for r in runs[i + 2:]: r._r.getparent().remove(r._r)
            else:
                runs[i].text = f"{head}: {value}"
            return

def match_font(tb, row, src_col, dst_col):
    """Give a table cell the font of its neighbour (template cells left empty have no run formatting)."""
    src = tb.cell(row, src_col).text_frame.paragraphs[0].runs
    dst = tb.cell(row, dst_col).text_frame.paragraphs[0].runs
    if src and dst:
        dst[0].font.size = src[0].font.size; dst[0].font.bold = src[0].font.bold
        rpr = src[0]._r.find(qn("a:rPr"))
        if rpr is not None:
            old = dst[0]._r.find(qn("a:rPr"))
            if old is not None: dst[0]._r.remove(old)
            dst[0]._r.insert(0, copy.deepcopy(rpr))

# ------------------------------------------------------------------ photos
IMAGES = []                                   # (owner key, asset text, path)
if IMG_DIR and IMG_DIR.is_dir():
    for f in sorted(IMG_DIR.iterdir()):
        if f.suffix.lower() in (".jpg", ".jpeg", ".png") and " - " in f.stem:
            who, what = f.stem.split(" - ", 1)
            IMAGES.append((norm(who), what.strip(), f))

def images_for(sponsor, assets, n=4):
    """Photos of this sponsor (file owner equals, or starts with, the sponsor name), best match per asset."""
    key = norm(sponsor)
    pool = [(w, f) for o, w, f in IMAGES if key and (o == key or o.startswith(key) or key.startswith(o))]
    pool.sort(key=lambda t: 0 if norm(t[1]) else 1)
    words = lambda s: set(re.findall(r"[a-z0-9]+", s.lower()))
    out = []
    for a in assets[:n]:
        best = max(pool, key=lambda t: len(words(a) & words(t[0])), default=None)
        if best and words(a) & words(best[0]):
            out.append((a, best[1])); pool.remove(best)
        else:
            out.append((a, None))
    for i, (lab, f) in enumerate(out):
        if f is None and pool:
            w, f2 = pool.pop(0); out[i] = (w, f2)
    while len(out) < n and pool:
        w, f2 = pool.pop(0); out.append((w, f2))
    return out

def general_image(key):
    g = CFG.get("general_images", {})
    if g.get(key) and IMG_DIR and (IMG_DIR / g[key]).exists():
        return IMG_DIR / g[key]
    return None

def logo_path(sp): return (OUT_DIR / sp["logo"]) if sp.get("logo") else None

# ------------------------------------------------------------------ derived data
mw = EV["monitoring_window"]
bdays = sorted(rows("broadcast-by-day"), key=lambda r: r["k"])
peak_day = max(bdays, key=lambda r: r.get("aud", 0))["k"] if bdays else mw[0]
if CFG.get("event_dates"):
    EV_START, EV_END = CFG["event_dates"][0], CFG["event_dates"][-1]
else:
    EV_END = peak_day
    prev = (iso(peak_day) - dt.timedelta(days=1)).isoformat()
    EV_START = prev if any(r["k"] == prev for r in bdays) else peak_day
def date_range(a, b, ordinal=True):
    """'12th – 13th September 2026' (title) or '12 – 13 September 2026' (season table), as in the template."""
    a, b = iso(a), iso(b)
    day = (lambda d: dlong(d).split(" ")[0]) if ordinal else (lambda d: str(d.day))
    if a == b: return f"{day(b)} {b:%B %Y}"
    if (a.month, a.year) == (b.month, b.year): return f"{day(a)} – {day(b)} {b:%B %Y}"
    return f"{day(a)} {a:%B} – {day(b)} {b:%B %Y}"
DATES = CFG.get("dates") or EV.get("dates") or date_range(EV_START, EV_END)
SEASON_DATES = CFG.get("dates") or EV.get("dates") or date_range(EV_START, EV_END, ordinal=False)
bc_tot = total("broadcast-by-country") or {"aud": K["audience"], "dur": K["coverage_hours"] * 3600, "n": K["programmes"]}
AUD, DUR, NB = bc_tot.get("aud", 0), bc_tot.get("dur", 0), bc_tot.get("n", 0)
NEWS_AUD = D["media"].get("Broadcast News", {}).get("aud", 0)
VBM = K["value_by_media"]
SOCIAL_VALUE = VBM.get("Social Media", 0) + VBM.get("Social Video", 0)

def all_days(series_rows, keys):
    """Every day of the monitoring window (zeros where nothing was posted), so the line charts read evenly."""
    by = {r["k"]: r for r in series_rows}
    d0, d1 = iso(mw[0]), iso(mw[1])
    out = []
    while d0 <= d1:
        r = by.get(d0.isoformat(), {})
        out.append((d0, [float(r.get(k, 0) or 0) for k in keys])); d0 += dt.timedelta(days=1)
    return out

def move_event_marker(slide, label_id, line_ids, days):
    """Put the dashed event-day lines and label over the event dates on a by-date line chart."""
    n = len(days)
    if not n: return
    x0, x1 = 0.88, 12.33                              # first / last category centre on these full-width charts (in)
    pos = lambda i: x0 + (x1 - x0) * i / max(n - 1, 1)
    idx = {d.isoformat(): i for i, d in enumerate(days)}
    i0, i1 = idx.get(EV_START), idx.get(EV_END)
    if i0 is None or i1 is None:
        for i in (label_id, *line_ids): remove(sid(slide, i))
        return
    a, b = pos(i0) - 0.06, pos(i1) + 0.06 + (0.25 if i0 == i1 else 0)
    l1, l2 = sid(slide, line_ids[0]), sid(slide, line_ids[1])
    l1.left, l2.left = Inches(a), Inches(b)
    lab = sid(slide, label_id)                         # label sits left of the lines, clear of the peak label
    lab.left = Inches(a - 0.08) - lab.width
    set_text(lab, GP)
    lab.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT

# ------------------------------------------------------------------ build
prs = Presentation(TEMPLATE)
T = list(prs.slides)
S = lambda n: T[n - 1]
assert len(T) == 38, "expects the 38-slide E1 Series report (Luanda 2026 v2) as template"

# --- structure first (python-pptx names a new slide by the slide count, so duplicate before deleting anything)
partner_slides, prev = [S(15)], S(15)
for _ in SP[1:]:
    prev = dup_slide(prs, S(15), prev); partner_slides.append(prev)

PER_TABLE = 13
audit_chunks = []
for kind, tid in (("Country / Region", "broadcast-by-country"), ("Broadcaster", "broadcast-by-network")):
    lst = top(tid, "aud")
    audit_chunks += [(kind, lst[i:i + PER_TABLE]) for i in range(0, len(lst), PER_TABLE)]
last_chunk = audit_chunks.pop() if audit_chunks else ("Broadcaster", [])
audit_slides, prev = [S(30), S(31)], S(31)
while len(audit_slides) * 2 < len(audit_chunks):
    prev = dup_slide(prs, S(31), prev); audit_slides.append(prev)

for n in range(16, 24):
    delete_slide(prs, S(n))

def num(t):
    t = re.sub(r"[^0-9.]", "", t or "")
    return float(t) if t not in ("", ".") else None

# ================================================================ 34 RACE BROADCAST SUMMARY (season table) - first,
# because the slide-4 season averages are read from it
s = S(34)
tb = sid(s, 5).table
cell(tb.cell(0, 0), f"{YEAR} Grand Prix")
reach = bc_tot.get("reach1", 0)
t3 = [r["k"] for r in top("broadcast-by-country", "aud", 3, excl=("Global",))]
mine = [CITY, SEASON_DATES, f"{AUD/1e6:.1f}", n0(NB), f"{DUR/3600:,.0f}", f"{reach/1e6:.1f}" if reach else "–"]
trs = tb._tbl.findall(qn("a:tr"))
body = trs[1:]
if YEAR != OLD_YEAR:                                    # a new season: start the table again
    for tr in body[1:]: tb._tbl.remove(tr)
    body = body[:1]; idx = 1
else:
    idx = next((i for i, tr in enumerate(body, 1) if norm(tb.cell(i, 0).text) == norm(CITY)), None)
    if idx is None:                                     # a race not in the table yet: add a row
        new = copy.deepcopy(body[-1]); body[-1].addnext(new); idx = len(body) + 1
    elif not reach and num(tb.cell(idx, 5).text):       # 1-minute reach isn't in the JSON: keep the table's figure
        mine[5] = tb.cell(idx, 5).text
for j, v in enumerate(mine):
    cell(tb.cell(idx, j), v)
set_text(tb.cell(idx, 6), *t3 or ["–"])
n_races = len(tb.rows) - 1
if n_races > 5:                                          # keep a full season on the slide
    for r in list(tb.rows)[1:]:
        r.height = Inches(4.3 / n_races)
fn = sid(s, 11).text_frame
for p in list(fn.paragraphs):
    if "Total Audience" in p.text and len(fn.paragraphs) > 1:
        p._p.getparent().remove(p._p)

season =[[num(tb.cell(i, j).text) for j in (2, 3, 4)] for i in range(1, len(tb.rows))]
def season_avg(j):
    v = [r[j] for r in season if r[j] is not None]
    return sum(v) / len(v) if v else None

# ================================================================ 1 TITLE
s = S(1)
set_text(sid(s, 3), f"{CITY} Grand Prix")
set_text(sid(s, 5), DATES)
photo(s, sid(s, 9), general_image("title"), f"Add {GP} race photo")

# ================================================================ 2 CONTENTS / CONTACT
s = S(2)
cell(sid(s, 9).table.cell(0, 1), f"{CITY} {YEAR} GP Media Report")
if CFG.get("contact"):
    ct = sid(s, 2).table
    for i, line in enumerate(CFG["contact"][:3], start=1):
        cell(ct.cell(i, 0), line)

# ================================================================ 4 KEY MEDIA METRICS
s = S(4)
set_text(sid(s, 10), m(AUD))
set_text(sid(s, 9), n0(NB))
set_text(sid(s, 32), f"{DUR/3600:,.0f} hrs")
set_text(sid(s, 6), usd(K["sponsor_value"]))
set_text(sid(s, 13), usd(VBM.get("Broadcast", 0)))
set_text(sid(s, 24), usd(SOCIAL_VALUE))
set_text(sid(s, 20), usd(VBM.get("Online Press", 0)))
set_text(sid(s, 21), usd(VBM.get("Broadcast News", 0)))
set_text(sid(s, 27), CUR)
set_text(sid(s, 28), "Total Posts:", n0(K["social_posts"]))
plat = {r["k"].lower(): r["static"] + r["video"] for r in SOC["by_platform"]}
for shape_id, key in ((22, "x"), (18, "facebook"), (26, "instagram"), (53, "youtube"), (66, "tiktok")):
    set_text(sid(s, shape_id), n0(plat.get(key, 0)))
set_text(sid(s, 38), "Total Articles:", n0(K["articles"]))
pc = top("online-press-by-country", "n", 3)
set_text(sid(s, 43), *[f"{r['k']}: {n0(r['n'])}" for r in pc] or ["–"])
set_text(sid(s, 68), f"Notes\vAll figures shown below (including all broadcasts, live and non-live and secondary media) "
                     f"are reflective of the monitoring period, between {dlong(mw[0])} and {dlong(mw[1])} {YEAR}.")
for k, r in enumerate(sid(s, 68).text_frame.paragraphs[0].runs):
    if k: r.font.underline = False                      # only the "Notes" heading is underlined

def vs(shape_id, value, avg, fmt):
    """'+22% vs. 2026 Av. (2.8m)' under a KPI; removed when there is no season average to compare with."""
    if not avg:
        remove(sid(s, shape_id)); return
    set_text(sid(s, shape_id), f"{(value / avg - 1) * 100:+.0f}% vs. {YEAR} Av. ({fmt(avg)})")
vs(91, AUD, (season_avg(0) or 0) * 1e6, m)
vs(98, NB, season_avg(1), n0)
vs(93, DUR / 3600, season_avg(2), n0)
SA = CFG.get("season_averages") or {}                   # value averages are not in the data: config only
for shape_id, key, value in ((73, "total_value", K["sponsor_value"]), (78, "broadcast_value", VBM.get("Broadcast", 0)),
                             (80, "social_value", SOCIAL_VALUE), (84, "press_value", VBM.get("Online Press", 0)),
                             (86, "news_value", VBM.get("Broadcast News", 0))):
    vs(shape_id, value, SA.get(key), usd)
if not EXCLUDED_ASSETS:                                 # the ** note only holds when those assets are left out
    fnt = sid(s, 89).text_frame
    for p in list(fnt.paragraphs):
        if p.text.strip().startswith("**"): p._p.getparent().remove(p._p)
    set_runs(sid(s, 50), [("**", "")]); set_runs(sid(s, 72), [("**", "")])

# ================================================================ 5 KEY MEDIA METRICS (viewership)
s = S(5)
set_text(sid(s, 9), m(AUD + NEWS_AUD))
set_text(sid(s, 32), m(AUD))
set_text(sid(s, 71), m(NEWS_AUD))
photo(s, sid(s, 8), general_image("summary"), f"Add {GP} photo")

# ================================================================ 7 TOP BROADCAST MARKETS + CONTINENTS
s = S(7)
mk = top("broadcast-by-country", "aud", 10)
tb = sid(s, 10).table
resize_rows(tb, len(mk), first_body=2, keep_tail=1)
fill_rows(tb, [[r["k"], n0(r["aud"]), pct(r["aud"], AUD), hms(r["dur"]), pct(r["dur"], DUR)] for r in mk], start=2)
fill_rows(tb, [["Total", n0(AUD), "-", hms(DUR), "-"]], start=2 + len(mk))
ct = top("broadcast-by-continent", "aud")
ch = sid(s, 18).chart
replace(ch, [r["k"] for r in ct], [("Audience", [r["aud"] for r in ct]), ("Coverage Hours", [r["dur"] / 3600 for r in ct])])
series_fmt(ch, 0, FMT_AUD); series_fmt(ch, 1, "#,##0")
photo(s, sid(s, 6), general_image("markets"), f"Add {GP} photo")
dom = next((r for r in rows("broadcast-by-country") if r.get("domestic")), None)
top3 = mk[:3]
bullets(sid(s, 5),
        f"The {YEAR} {GP} drew an overall broadcast audience of {m(AUD)} across {n0(NB)} broadcasts and "
        f"{DUR/3600:,.0f} hours of coverage. {top3[0]['k']} was the largest market with {m(top3[0]['aud'])} viewers "
        f"({pct(top3[0]['aud'], AUD)} of the total)." if top3 else "",
        (f"{top3[1]['k']} and {top3[2]['k']} followed with {m(top3[1]['aud'])} and {m(top3[2]['aud'])} viewers; "
         f"{ct[0]['k']} was the leading continent ({pct(ct[0]['aud'], AUD)} of audience)."
         + (f" Host market {dom['k']} delivered {m(dom['aud'])} viewers." if dom else "")) if len(top3) >= 3 and ct else "")

# ================================================================ 8 TOP BROADCASTERS + CORE DAYS
s = S(8)
nw = top("broadcast-by-network", "aud", 10)
tb = sid(s, 10).table
resize_rows(tb, len(nw), first_body=2, keep_tail=1)
fill_rows(tb, [[r["k"], n0(r["aud"]), pct(r["aud"], AUD), hms(r["dur"]), pct(r["dur"], DUR)] for r in nw], start=2)
fill_rows(tb, [["Total", n0(AUD), "-", hms(DUR), "-"]], start=2 + len(nw))
CORE_DAYS = int(CFG.get("core_days", 9))                # race weekend onwards, as in the template
core = [r for r in bdays if r["k"] >= EV_START][:CORE_DAYS] or bdays[:CORE_DAYS]
ch = sid(s, 6).chart
replace(ch, [iso(r["k"]).strftime("%d/%m/%Y") for r in core],
        [("Audience", [r["aud"] for r in core]), ("Coverage Hours", [r["dur"] / 3600 for r in core])])
series_fmt(ch, 0, FMT_AUD); series_fmt(ch, 1, "#,##0.0")
# event marker over the race days (bar chart: category i spans x0 + i*w .. x0 + (i+1)*w)
ix = {r["k"]: i for i, r in enumerate(core)}
if EV_START in ix and EV_END in ix and core:
    x0, w = 0.63, 12.25 / len(core)
    a, b = x0 + ix[EV_START] * w + 0.25, x0 + (ix[EV_END] + 1) * w - 0.25
    sid(s, 9).left, sid(s, 12).left = Inches(a), Inches(b)
    lab = sid(s, 7); lab.left = Inches((a + b) / 2) - lab.width // 2; set_text(lab, GP)
else:
    for i in (7, 9, 12): remove(sid(s, i))
photo(s, sid(s, 1026), general_image("broadcasters"), f"Add {GP} photo")
pk = max(bdays, key=lambda r: r["aud"]) if bdays else None
two = nw[:2]
bullets(sid(s, 5),
        f"{two[0]['k']} and {two[1]['k']} delivered {pct(two[0]['aud'] + two[1]['aud'], AUD)} of the total audience "
        f"from {pct(two[0]['dur'] + two[1]['dur'], DUR)} of overall coverage." if len(two) == 2 else "",
        f"Audience ({m(pk['aud'])}) and coverage ({pk['dur']/3600:,.0f} hours) peaked on {dlong(pk['k'])}, representing "
        f"{pct(pk['aud'], AUD)} and {pct(pk['dur'], DUR)} of the overall figures." if pk else "")

# ================================================================ 9 PROGRAMME + BROADCASTER TYPES
s = S(9)
TYPE_NAMES = CFG.get("channel_type_names", {"Digital Streaming (OTT)": "Digital", "FTA": "Free-to-Air"})
pt = top("broadcast-by-programme-type", "aud")
cty = [dict(r, k=TYPE_NAMES.get(r["k"], r["k"])) for r in top("broadcast-by-channel-type", "aud")]
for table_id, lst in ((10, pt), (19, cty)):
    tb = sid(s, table_id).table
    resize_rows(tb, len(lst), first_body=2, keep_tail=1)
    fill_rows(tb, [[r["k"], hms(r["dur"]), n0(r["aud"])] for r in lst], start=2)
    fill_rows(tb, [["Total", hms(DUR), n0(AUD)]], start=2 + len(lst))
for chart_id, lst, key, name in ((6, pt, "aud", "Audience"), (79, pt, "dur", "Coverage"),
                                 (14, cty, "aud", "Audience"), (20, cty, "dur", "Coverage")):
    vals = [r[key] / (3600 if key == "dur" else 1) for r in lst]
    replace(sid(s, chart_id).chart, [r["k"] for r in lst], [(name, vals)])
    hide_small_labels(sid(s, chart_id).chart, vals, 0.02)
live = next((r for r in pt if r["k"].lower() == "live"), None)
bullets(sid(s, 8),
        f"{pt[0]['k']} broadcasts drew the greatest share of viewership ({pct(pt[0]['aud'], AUD)}) for the {YEAR} {GP}"
        + (f", with live coverage accounting for {pct(live['dur'], DUR)} of broadcast hours." if live else ".") if pt else "",
        f"{cty[0]['k']} broadcasters accounted for the largest audience share ({pct(cty[0]['aud'], AUD)}) and "
        f"{pct(cty[0]['dur'], DUR)} of coverage." if cty else "")

# ================================================================ 10 VALUE BY ASSET
s = S(10)
assets = top("broadcast-by-asset", "value", 10)
bc_value = sum(r.get("value", 0) for r in rows("broadcast-by-asset")) or VBM.get("Broadcast", 1)
bc_exp = sum(r.get("exp", 0) for r in rows("broadcast-by-asset")) or 1
asc = list(reversed(assets))                                       # bar charts draw bottom-up
ch = sid(s, 18).chart
replace(ch, [r["k"] for r in asc], [("Sponsor Value", [r["value"] for r in asc])])
plot = ch.plots[0]; plot.has_data_labels = True
for i, r in enumerate(asc):
    tf = plot.series[0].points[i].data_label.text_frame
    tf.text = f"{usd(r['value'])}  {pct(r.get('exp', 0), bc_exp)}"
    for p in tf.paragraphs:
        for run in p.runs: run.font.size = Pt(11); run.font.bold = True
for i in (32, 43):
    remove(sid(s, i))
cap = sid(s, 44); cap.left, cap.top = Inches(4.9), Inches(6.35)
set_text(cap, "% = share of total broadcast brand exposure")
gfx = sum(r["value"] for r in rows("broadcast-by-asset") if "graphic" in r["k"].lower())
old_pct = next((r.text for p in sid(s, 26).text_frame.paragraphs for r in p.runs if re.fullmatch(r"\s*\d+%\s*", r.text)), None)
if old_pct: set_runs(sid(s, 26), [(old_pct.strip(), pct(gfx, bc_value))])
photo(s, sid(s, 6), general_image("assets"), f"Add {GP} broadcast screenshot")
if assets:
    a0 = assets[0]
    low = min(assets, key=lambda r: r.get("value", 0) / max(r.get("exp", 0), 1))
    bullets(sid(s, 8),
            f"During the {GP}, the broadcast-facing asset with the highest Sponsor Value was the {a0['k']} "
            f"({usd(a0['value'])}, {pct(a0['value'], bc_value)} of broadcast value) from {a0.get('exp', 0)/3600:,.0f} hours "
            f"of brand exposure.",
            f"On-screen graphics generated {pct(gfx, bc_value)} of broadcast Sponsor Value. The {low['k']} returned the "
            f"lowest value per hour of exposure and may benefit from more visible placement.")

# ================================================================ 12 SOCIAL: POSTS BY DATE / PLATFORM / COUNTRY
static_n, video_n = K["social_static_posts"], K["social_video_posts"]
s = S(12)
set_text(sid(s, 27), f"{n0(K['social_posts'])} Total Posts: {n0(static_n)} Static & {n0(video_n)} Videos")
sd = all_days(SOC["by_day"], ["static", "video"])
ch = sid(s, 13).chart
ch.replace_data(chart_data([d for d, _ in sd], [("Static", [v[0] for _, v in sd]), ("Videos", [v[1] for _, v in sd])]))
drop_axis_bounds(ch); peak_labels(ch, ["#,##0", "#,##0"])
ch.value_axis.maximum_scale = max(max(v) for _, v in sd) * 1.2 or 1          # headroom for the peak label
move_event_marker(s, 22, (23, 24), [d for d, _ in sd])
bp = SOC["by_platform"]
replace(sid(s, 14).chart, [r["k"] for r in bp], [("Static", [r["static"] for r in bp]), ("Videos", [r["video"] for r in bp])], FMT_INT_NZ)
cn = {}
for tid in ("social-media-by-country", "social-media-video-by-country"):
    for r in rows(tid): cn[r["k"]] = cn.get(r["k"], 0) + r.get("n", 0)
cn5 = sorted(cn.items(), key=lambda t: -t[1])[:5]
replace(sid(s, 26).chart, [k for k, _ in cn5], [("Posts", [v for _, v in cn5])], "#,##0")
pks = max(sd, key=lambda t: t[1][0]); pkv = max(sd, key=lambda t: t[1][1])
plat_top = max(bp, key=lambda r: r["static"] + r["video"]) if bp else None
bullets(sid(s, 7),
        f"Social media coverage of the {GP} peaked on {dlong(pks[0])} for static posts ({n0(pks[1][0])}) and on "
        f"{dlong(pkv[0])} for videos ({n0(pkv[1][1])}).",
        f"{plat_top['k']} was the most active platform with {n0(plat_top['static'] + plat_top['video'])} posts "
        f"({pct(plat_top['static'] + plat_top['video'], K['social_posts'])} of the total)"
        + (f"; {cn5[0][0]} produced the most posts ({n0(cn5[0][1])})." if cn5 else ".") if plat_top else "")

# ================================================================ 13 ONLINE PRESS
s = S(13)
set_text(sid(s, 19), f"{n0(K['articles'])} Articles")
pd_ = all_days(rows("online-press-by-day"), ["n"])
ch = sid(s, 13).chart
ch.replace_data(chart_data([d for d, _ in pd_], [("Articles", [v[0] for _, v in pd_])]))
drop_axis_bounds(ch); peak_labels(ch, ["#,##0"])
ch.value_axis.maximum_scale = max(v[0] for _, v in pd_) * 1.2 or 1
move_event_marker(s, 45, (47, 51), [d for d, _ in pd_])
pm = top("online-press-by-country", "n", 6)
replace(sid(s, 6).chart, [r["k"] for r in pm], [("Articles", [r["n"] for r in pm])], "#,##0")
for i in (27, 31): remove(sid(s, i))                     # publication logo strips above the clippings
blank_picture(sid(s, 25), "Add press clipping")
blank_picture(sid(s, 29), "Add press clipping")
domp = next((r for r in rows("online-press-by-country") if r.get("domestic")), None)
ppk = max(pd_, key=lambda t: t[1][0])
bullets(sid(s, 60),
        f"{pm[0]['k']} accounted for the highest number of articles ({n0(pm[0]['n'])}, {pct(pm[0]['n'], K['articles'])} of "
        f"the total)" + (f"; host nation {domp['k']} published {n0(domp['n'])}." if domp and domp['k'] != pm[0]['k'] else ".") if pm else "",
        f"Coverage peaked on {dlong(ppk[0])} with {n0(ppk[1][0])} articles.")

# ================================================================ PARTNER SLIDES (one per reported sponsor)
MEDIA = [("Broadcast", ("Broadcast",)), ("Online Press", ("Online Press",)),
         ("Social Media", ("Social Media", "Social Video")), ("Broadcast News", ("Broadcast News",))]
for x, s in zip(SP, partner_slides):
    swap_logo(s, sid(s, 9), logo_path(x), x["name"])
    b = x["broadcast"]
    set_text(sid(s, 46), usd(x["total_ave"]))
    set_text(sid(s, 47), usd(x["total_value"]))
    set_text(sid(s, 48), hms(b["exposure_secs"]))
    set_text(sid(s, 8), mmss(b["exposure_per_hr_secs"]))
    vals = [max(0, sum(x["by_media"].get(k, {}).get("value", 0) for k in ks)) for _, ks in MEDIA]
    dch = sid(s, 33).chart
    replace(dch, [n for n, _ in MEDIA], [("Value", vals)], "0%")     # the template labels these as shares
    hide_small_labels(dch, vals, 0.04)
    for table_id, lst, empty in ((32, x["assets"], "No broadcast assets"),
                                 (43, x.get("broadcast_countries") or x["countries"], "No broadcast exposure")):
        lst = [r for r in lst if r.get("value", 0) > 0][:6]
        tb = sid(s, table_id).table
        resize_rows(tb, max(len(lst), 1), first_body=2, keep_tail=0)
        if lst:
            fill_rows(tb, [[r["k"], hms(r.get("exp", 0)), money(r.get("ave", 0)), money(r.get("value", 0))] for r in lst], start=2)
        else:
            fill_rows(tb, [[empty, "–", "–", "–"]], start=2)
    arows = [a for a in x["assets"] if a.get("value", 0) > 0 and norm(a["k"]) != "allassets"]   # skip the catch-all row
    photos = images_for(x["raw_name"], [a["k"] for a in arows])
    photos += [("Add asset", None)] * (4 - len(photos))
    for lab_id, pic_id, (lab, f) in zip((38, 14, 26, 27), (31, 29, 23, 21), photos):
        set_text(sid(s, lab_id), lab.upper())
        photo(s, sid(s, pic_id), f, f"Add {x['name']} image: {lab}" if lab != "Add asset" else f"Add {x['name']} image")
    top_media = MEDIA[max(range(4), key=lambda i: vals[i])][0]
    a0 = arows[0] if arows else None
    mk0 = next((r for r in (x.get("broadcast_countries") or []) if r.get("value", 0) > 0), None)
    bullets(sid(s, 35),
            f"{x['name']} received {usd(x['total_ave'])} in AVE and {usd(x['total_value'])} in Sponsor Value at the {GP}, "
            f"with {top_media} contributing {pct(max(vals), sum(vals) or 1)} of the total.",
            (f"The {a0['k']} was the most valuable location, generating a broadcast Sponsor Value of {money(a0['value'])} "
             f"from {hms(a0.get('exp', 0))} of brand exposure" + (f"; {mk0['k']} was the strongest market." if mk0 else "."))
            if a0 else "Value was generated through secondary media rather than broadcast assets.")

# ================================================================ 26 PARTNER VALUES (ranked)
s = S(26)
MIN_LIST = float(CFG.get("partner_values_min", 100))
ranked = [x for x in SP if x["total_value"] >= MIN_LIST]
tl, tr = sid(s, 10).table, sid(s, 6).table
per_col = max(10, -(-len(ranked) // 2))
left, right = ranked[:per_col], ranked[per_col:]
row = lambda i, x: [str(i), x["name"], money(x["total_ave"]), money(x["total_value"])]
resize_rows(tl, max(len(left), 1), first_body=1, keep_tail=0)
fill_rows(tl, [row(i, x) for i, x in enumerate(left, 1)])
if right:
    resize_rows(tr, len(right), first_body=1, keep_tail=0)
    fill_rows(tr, [row(i, x) for i, x in enumerate(right, len(left) + 1)])
else:
    remove(sid(s, 6))
set_text(sid(s, 9), f"Partners with a value of over {CUR}{MIN_LIST:,.0f} shown above")

# ================================================================ 30-32 BROADCAST AUDIT (countries, then broadcasters)
HEAD = lambda kind: [kind, "Broadcasts", "Coverage", "Average Audience", "Audience %", "Sponsor Value"]
arow = lambda r: [r["k"], n0(r["n"]), hms(r["dur"], pad=False), n0(r["aud"]), pct(r["aud"], AUD, 1), money(r["value"])]
tables = []
for sl in audit_slides:
    tables += [(sl, t) for t in sorted([sh for sh in sl.shapes if sh.has_table], key=lambda sh: sh.left)]
for (sl, tshape), chunk in zip(tables, audit_chunks + [None] * len(tables)):
    if chunk is None:
        remove(tshape); continue
    kind, lst = chunk
    tb = tshape.table
    fill_rows(tb, [HEAD(kind)], start=0)
    cell(tb.cell(0, 0), kind, size=10)                   # "Broadcaster" wraps at the template's header size
    resize_rows(tb, len(lst), first_body=1, keep_tail=0)
    fill_rows(tb, [arow(r) for r in lst])
for sl in audit_slides + [S(32)]:
    for sh in list(sl.shapes):
        if sh.has_text_frame and "Total Audience =" in sh.text_frame.text: remove(sh)
for sl in audit_slides:
    if not any(sh.has_table for sh in sl.shapes):
        delete_slide(prs, sl)
s = S(32)
tb = sid(s, 5).table
fill_rows(tb, [HEAD(last_chunk[0])], start=0)
cell(tb.cell(0, 0), last_chunk[0], size=10)
resize_rows(tb, len(last_chunk[1]), first_body=1, keep_tail=1)
fill_rows(tb, [arow(r) for r in last_chunk[1]])
fill_rows(tb, [["Total", n0(NB), hms(DUR, pad=False), n0(AUD), "100%",
                money(sum(r.get("value", 0) for r in rows("broadcast-by-country")))]], start=len(last_chunk[1]) + 1)
match_font(tb, len(last_chunk[1]) + 1, 4, 5)

# ================================================================ text clean-up across the deck
# slides 28 and 34 list the season's other races by name, so the old race name is left alone there
season_slides = (S(28), S(34))
pairs = [(f"{OLD} {OLD_YEAR} GP", f"{CITY} {YEAR} GP"), (f"{OLD} Grand Prix", f"{CITY} Grand Prix"),
         (f"{OLD} GP", GP), (f"E1 {OLD_YEAR} SEASON", f"E1 {YEAR} SEASON"), (OLD, CITY)]
replace_in_runs(prs, [(a, b) for a, b in pairs if a and a != b], skip=season_slides)
old_date = CFG.get("template_report_date", "24 November 2026")
replace_in_runs(prs, [(old_date, REPORT_DATE), ("€ ", CUR), ("€", CUR)])

OUT.parent.mkdir(parents=True, exist_ok=True)
prs.save(OUT)
print("saved", OUT, len(prs.slides), "slides;", len(partner_slides), "partner slides;",
      len(audit_chunks) + 1, "audit tables;", sum(1 for _ in IMAGES), "photos available;",
      "slide 28 (season exposure per race) kept from the template")
