"""Refill a previous ATP 500 tournament report (the 50-slide "ATP template", Terra Wortmann Open 2026) with another
tournament's Report Builder data.

Usage: python build_atp_pptx.py TEMPLATE.pptx CONFIG.json OUT_DIR [IMAGES_DIR]
Reads OUT_DIR/data.json (from extract_rb_json.py) and OUT_DIR/logos/, writes OUT_DIR/<event> <year> Media Report.pptx.

Year-on-year: config "previous_data" = the previous edition's Report Builder JSON (same format). Without it every
"+/- %" shows N/A, the 2025 bars are dropped and the yearly-trend slide is removed. "previous_totals" can override
headline previous-year figures measured elsewhere (e.g. {"linear_audience": .., "digital_audience": ..}).
Secondary media (social, online press, TV news): slides are filled when the export has them and removed when it
doesn't (the section is renumbered). Match-level and post-level content (most-watched matches, top posts) is left as
"[add]" for the team. Template slide map: reference/atp-template.md.
"""
import copy, datetime as dt, json, math, re, sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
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
EV, K, TB, SP, SOC, DOM = D["event"], D["kpi"], D["tables"], D["sponsors"], D["social"], D.get("domestic", {})

def clean_event(n):
    n = re.sub(r"_UPDATE$", "", (n or "").strip()).strip()
    n = re.sub(r"\s*\([^)]*\)\s*$", "", n).strip()
    return re.sub(r"^(ATP|WTA)\s*-\s*", "", n).strip()
NAME = clean_event(CFG.get("event_name") or EV["name"])          # e.g. "Kinoshita Group Japan Open Tennis Championships"
CITY = CFG.get("city") or EV.get("city", "")
SHORT = CFG.get("short_name") or (NAME if len(NAME) <= 24 else (CITY or NAME))   # footer / tight spots
HOST = CFG.get("host_market") or EV.get("domestic_market", "")
VENUE = CFG.get("venue_name", "")
YEAR = str(CFG.get("year", "2026"))
PREV_YEAR = str(int(YEAR) - 1)
CUR = CFG.get("currency_symbol", "$")
OLD = CFG.get("template_event_name", "Terra Wortmann Open")
OLD_MONTH = CFG.get("template_month", "June 2026")
OUT = OUT_DIR / f"{NAME} {YEAR} Media Report.pptx"
IMG_DIR = Path(sys.argv[4]) if len(sys.argv) > 4 else (Path(CFG["images_dir"]) if CFG.get("images_dir") else None)
_today = dt.date.today()
REPORT_DATE = CFG.get("report_date") or f"{_today.day} {_today:%B %Y}"
PLATFORMS = CFG.get("platform_networks", ["Tennis TV", "Watch & Bet"])     # digital platforms reported on their own
DOMESTIC_NETWORKS = CFG.get("domestic_networks", [])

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

# ------------------------------------------------------------------ ATP helpers
GREEN, RED, GREY = RGBColor(0x00, 0xA8, 0x4F), RGBColor(0xE0, 0x1B, 0x1B), RGBColor(0xA6, 0xA6, 0xB5)

def hrs(secs): return f"{float(secs or 0)/3600:,.0f} hrs"
def bhms(secs):                                         # long brand-exposure durations: 5692:37:25
    s = int(round(float(secs or 0))); return f"{s//3600}:{s%3600//60:02d}:{s%60:02d}"
def yoy(cur, prev):
    return f"{(cur / prev - 1) * 100:+.1f}%" if prev else "N/A"
def colour_yoy(c, text, fill=False):
    """Green for a rise, red for a fall, grey for N/A (text colour, or cell fill when the template fills the cell)."""
    col = GREY if text.startswith("N/A") else (GREEN if text.startswith("+") else RED)
    if fill:
        c.fill.solid(); c.fill.fore_color.rgb = col
    else:
        for r in c.text_frame.paragraphs[0].runs: r.font.color.rgb = col

def drop_series(chart, idx):
    """Remove one series (e.g. the previous year when there is no previous-year data); the rest keep their colours."""
    sers = list(chart._chartSpace.iter(qn("c:ser")))
    if idx < len(sers): sers[idx].getparent().remove(sers[idx])

def remove_boxes(slide, pred):
    for sh in list(slide.shapes):
        if sh.has_text_frame and pred(sh): remove(sh)

FMT_CUR_SHORT = f'[>=1000000]"{CUR}"0.0,,"m";[>=1000]"{CUR}"0,"k";"{CUR}"0'
SHORT_COUNTRY = {"United States": "US", "United States of America": "USA", "United Kingdom": "UK", "United Arab Emirates": "UAE"}
SHORT_COUNTRY.update(CFG.get("short_names", {}))
sc = lambda k: SHORT_COUNTRY.get(k, k)

def set_paras(shape, first, *rest):
    """Headline paragraph in the template's first-paragraph style, the rest in the style of its last text paragraph."""
    ps = [p for p in shape.text_frame.paragraphs]
    proto0 = ps[0]._p
    proto1 = next((p._p for p in reversed(ps) if p.text.strip()), proto0)
    body = shape.text_frame._txBody
    def make(proto, text):
        p = copy.deepcopy(proto)
        runs = p.findall(qn("a:r"))
        for ch in list(p):
            if ch.tag in (qn("a:r"), qn("a:br"), qn("a:fld")): p.remove(ch)
        r = copy.deepcopy(runs[0]) if runs else etree.SubElement(p, qn("a:r"))
        if r.find(qn("a:t")) is None: etree.SubElement(r, qn("a:t"))
        r.find(qn("a:t")).text = text
        end = p.find(qn("a:endParaRPr"))
        (end.addprevious(r) if end is not None else p.append(r))
        return p
    for p in list(body.findall(qn("a:p"))): body.remove(p)
    body.append(make(proto0, first))
    for t in rest:
        if t: body.append(make(proto1, t))

def replace_collapsed_shape(sh, pattern):
    for p in sh.text_frame.paragraphs:
        full = "".join(r.text for r in p.runs)
        new = pattern.sub("", full)
        if new != full and p.runs:
            p.runs[0].text = new
            for r in p.runs[1:]: r._r.getparent().remove(r._r)

def replace_collapsed(prs, pairs, skip=()):
    """Like replace_in_runs, for text split over several runs (e.g. footers): the paragraph's runs are merged."""
    masters = list(prs.slide_masters)                     # templates can carry more than one master
    for c in [x for x in prs.slides if x not in skip] + [l for mm in masters for l in mm.slide_layouts] + masters:
        for s in walk(c.shapes):
            if not s.has_text_frame: continue
            for p in s.text_frame.paragraphs:
                full = "".join(r.text for r in p.runs)
                new = full
                for a, b_ in pairs: new = new.replace(a, b_)
                if new != full and p.runs:
                    p.runs[0].text = new
                    for r in p.runs[1:]: r._r.getparent().remove(r._r)
                for fld in p._p.findall(qn("a:fld")):          # date / slide-number fields keep cached text
                    at = fld.find(qn("a:t"))
                    if at is not None and at.text:
                        t = at.text
                        for a, b_ in pairs: t = t.replace(a, b_)
                        at.text = t

def strip_user_shapes(chart):
    """Annotations drawn inside a chart (c:userShapes) describe the template's event: drop them."""
    cs = chart._chartSpace
    for us in list(cs.findall(qn("c:userShapes"))):
        rid = us.get(qn("r:id"))
        cs.remove(us)
        try: chart.part.drop_rel(rid)
        except Exception: pass

PCT_BOX = lambda sh: bool(re.fullmatch(r"\s*[+\-–]?[\d,]+(\.\d+)?%\s*|\s*N/A\s*", sh.text_frame.text))

# ------------------------------------------------------------------ previous year (optional)
def load_prev(path):
    keys = {"Average Audience": "aud", "Duration": "dur", "Sponsor Value": "value", "Data Count": "n", "AVE": "ave",
            "Brand Exposure": "exp"}
    j = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    out = {}
    for tab in j["MediaTabs"]:
        for tb in tab["Tables"]:
            rows = {}
            for r in tb.get("Rows") or []:
                rows[r["Segment"]] = {keys[k]: float(v or 0) for k, v in (r.get("Values") or {}).items() if k in keys}
            out[tb["Id"]] = rows
    dm = j.get("DomesticMarket") or {}
    out["_domestic"] = {r["Segment"]: {keys[k]: float(v or 0) for k, v in r["Values"].items() if k in keys}
                        for r in ((dm.get("MediaTypes") or {}).get("Rows") or [])}
    return out
PREV = load_prev(CFG["previous_data"]) if CFG.get("previous_data") else None
PT = CFG.get("previous_totals") or {}
HAS_PREV = bool(PREV or PT)
def prev(tid, seg, key="aud"):
    if not PREV: return 0
    t = PREV.get(tid, {})
    hit = t.get(seg) or next((v for k, v in t.items() if norm(k) == norm(seg)), None)
    return (hit or {}).get(key, 0)
def prev_total(tid, key="aud"):
    return sum(v.get(key, 0) for v in (PREV or {}).get(tid, {}).values())

# ------------------------------------------------------------------ derived data
mw = EV["monitoring_window"]
bdays = sorted(rows("broadcast-by-day"), key=lambda r: r["k"])
bc_tot = total("broadcast-by-country") or {}
AUD, DUR, NB = bc_tot.get("aud", K["audience"]), bc_tot.get("dur", K["coverage_hours"] * 3600), bc_tot.get("n", K["programmes"])
N_MARKETS = len([r for r in rows("broadcast-by-country") if r["k"] != "Global"])
VBM, ABM = K["value_by_media"], K["ave_by_media"]
BVAL, BAVE = VBM.get("Broadcast", 0), ABM.get("Broadcast", 0)
BEXP = D["media"].get("Broadcast", {}).get("exp", 0)
SOCIAL_VALUE = VBM.get("Social Media", 0) + VBM.get("Social Video", 0)
ctype = rows("broadcast-by-channel-type")
is_dig = lambda k: any(w in k.lower() for w in ("digital", "stream", "ott", "online"))
LIN = {k: sum(r.get(k, 0) for r in ctype if not is_dig(r["k"])) for k in ("aud", "dur", "value", "n")}
DIG = {k: sum(r.get(k, 0) for r in ctype if is_dig(r["k"])) for k in ("aud", "dur", "value", "n")}
P_LIN_AUD = PT.get("linear_audience") or sum(v["aud"] for k, v in (PREV or {}).get("broadcast-by-channel-type", {}).items() if not is_dig(k))
P_DIG_AUD = PT.get("digital_audience") or sum(v["aud"] for k, v in (PREV or {}).get("broadcast-by-channel-type", {}).items() if is_dig(k))
P_LIN_DUR = PT.get("linear_coverage_secs") or sum(v["dur"] for k, v in (PREV or {}).get("broadcast-by-channel-type", {}).items() if not is_dig(k))
P_DIG_DUR = PT.get("digital_coverage_secs") or sum(v["dur"] for k, v in (PREV or {}).get("broadcast-by-channel-type", {}).items() if is_dig(k))
P_AUD, P_DUR = (P_LIN_AUD + P_DIG_AUD), (P_LIN_DUR + P_DIG_DUR)
pt = top("broadcast-by-programme-type", "aud")
LIVE = next((r for r in pt if r["k"].lower() == "live"), {"aud": 0, "dur": 0, "value": 0})
NONLIVE = {k: sum(r.get(k, 0) for r in pt if r["k"].lower() != "live") for k in ("aud", "dur", "value")}
net = {norm(r["k"]): r for r in rows("broadcast-by-network")}
plat = {p: net.get(norm(p), {"aud": 0, "dur": 0, "value": 0}) for p in PLATFORMS}
PLAT_AUD, PLAT_DUR = sum(v["aud"] for v in plat.values()), sum(v["dur"] for v in plat.values())
dom_row = next((r for r in rows("broadcast-by-country") if r.get("domestic")), {"k": HOST, "aud": 0, "dur": 0, "value": 0})
EV_END = (max(bdays, key=lambda r: r["aud"])["k"] if bdays else mw[1])
_end = dt.date.fromisoformat(CFG["event_dates"][-1]) if CFG.get("event_dates") else dt.date.fromisoformat(EV_END)
MONTH = CFG.get("month") or f"{_end:%B %Y}"

# secondary media present?  Social comes from a Hookit export when one was supplied (tennis), else from the JSON.
HK = D.get("hookit")
if HK:
    t_ = HK["totals"]
    SOC2 = {"source": "hookit", "posts": t_["posts"], "impressions": t_["impressions"], "video_views": t_["video_views"],
            "interactions": t_["interactions"],
            "by_platform": [(r["k"], r["posts"], r["impressions"], r["video_views"], r["interactions"]) for r in HK["by_platform"]],
            "by_day": [(r["k"], r["posts"], r["impressions"], r["interactions"]) for r in HK["by_day"]],
            "accounts": [({"ATP": "ATP Tour", "Other": "Others"}.get(r["k"], r["k"]), r["interactions"]) for r in HK["by_owner"]],
            "top_views": HK["top_video_views"], "top_inter": HK["top_interactions"]}
    SOCIAL_VALUE = K.get("social_value", 0)            # AAV of the matched sponsors
else:
    _sv = {r["k"]: r for r in rows("social-media-video-by-platform")}
    _st = {r["k"]: r for r in rows("social-media-by-platform")}
    _pl = sorted(set(_sv) | set(_st), key=lambda p: -(_sv.get(p, {}).get("n", 0) + _st.get(p, {}).get("n", 0)))
    _acc, _day = {}, {}
    for tid in ("social-media-by-account", "social-media-video-by-account"):
        for r in rows(tid): _acc[r["k"]] = _acc.get(r["k"], 0) + r.get("eng", 0)
    for tid in ("social-media-by-day", "social-media-video-by-day"):
        for r in rows(tid):
            d_ = _day.setdefault(r["k"], [0, 0, 0]); d_[0] += r.get("n", 0); d_[1] += r.get("aud", 0); d_[2] += r.get("eng", 0)
    _top3 = sorted(_acc.items(), key=lambda t: -t[1])[:3]
    SOC2 = {"source": "json", "posts": K["social_posts"], "impressions": K["social_audience"], "video_views": K["video_views"],
            "interactions": K["social_engagement"],
            "by_platform": [(p, _st.get(p, {}).get("n", 0) + _sv.get(p, {}).get("n", 0),
                             _st.get(p, {}).get("aud", 0) + _sv.get(p, {}).get("aud", 0), _sv.get(p, {}).get("aud", 0),
                             _st.get(p, {}).get("eng", 0) + _sv.get(p, {}).get("eng", 0)) for p in _pl],
            "by_day": [(k, *_day[k]) for k in sorted(_day)],
            "accounts": _top3 + [("Others", sum(_acc.values()) - sum(v for _, v in _top3))],
            "top_views": [], "top_inter": []}
HAS_SOCIAL = SOC2["posts"] > 0
SOC_RANGE = (SOC2["by_day"][0][0], SOC2["by_day"][-1][0]) if (HK and SOC2["by_day"]) else (mw[0], mw[1])
SOC_NOTE = (f"Social media (Hookit) covers {dlong(SOC_RANGE[0])} – {dlong(SOC_RANGE[1])}." if HK else "")
PU, TU = D.get("press_upload"), D.get("tvnews_upload")    # raw press / TV-news exports (tennis)
HAS_PRESS = K["articles"] > 0
NEWS = D["media"].get("Broadcast News", {})
HAS_NEWS = NEWS.get("n", 0) > 0
HAS_SECONDARY = HAS_SOCIAL or HAS_PRESS or HAS_NEWS

def days_between(rows_, keys):
    by = {r["k"]: r for r in rows_}
    ks = sorted(by)
    if not ks: return []
    d0, d1, out = iso(ks[0]), iso(ks[-1]), []
    while d0 <= d1:
        r = by.get(d0.isoformat(), {}); out.append((d0, [float(r.get(k, 0) or 0) for k in keys])); d0 += dt.timedelta(days=1)
    return out

# ------------------------------------------------------------------ build
prs = Presentation(TEMPLATE)
T = list(prs.slides)
S = lambda n: T[n - 1]
static = [S(n) for n in (44, 45, 46, 48, 49)]          # regional breakdown and methodology are reference pages
assert len(T) == 50, "expects the 50-slide ATP 500 report (Terra Wortmann Open 2026) as template"

# --- structure first: duplicate (partner slides, tile grids, audit pages), then delete
partner_slides, prev_sl = [S(26)], S(26)
for _ in SP[1:]:
    prev_sl = dup_slide(prs, S(26), prev_sl); partner_slides.append(prev_sl)

TILES = 10
glob_slides, prev_sl = [S(22)], S(22)
for _ in range(max(0, math.ceil(len(SP) / TILES) - 1)):
    prev_sl = dup_slide(prs, S(22), prev_sl); glob_slides.append(prev_sl)
excl = {norm(n) for n in D.get("excluded_sponsors", [])}
dom_sp = [r for r in DOM.get("sponsors", []) if r.get("value", 0) > 0 and norm(r["k"]) not in excl]
dom_slides, prev_sl = [S(24)], S(24)
for _ in range(max(0, math.ceil(len(dom_sp) / TILES) - 1)):
    prev_sl = dup_slide(prs, S(24), prev_sl); dom_slides.append(prev_sl)

PER = 24
def chunks(lst): return [lst[i:i + PER] for i in range(0, len(lst), PER)]
mk_chunks = chunks(top("broadcast-by-country", "aud"))
nw_chunks = chunks(top("broadcast-by-network", "aud"))
mk_slides, prev_sl = [S(39), S(40)], S(40)
while sum(len([s for s in sl.shapes if s.has_table]) for sl in mk_slides) < len(mk_chunks):
    prev_sl = dup_slide(prs, S(39), prev_sl); mk_slides.append(prev_sl)
nw_slides, prev_sl = [S(41), S(42)], S(42)
while sum(len([s for s in sl.shapes if s.has_table]) for sl in nw_slides) < len(nw_chunks):
    prev_sl = dup_slide(prs, S(41), prev_sl); nw_slides.append(prev_sl)

for n in range(27, 36):
    delete_slide(prs, S(n))
if not HAS_PREV:
    delete_slide(prs, S(6))                             # yearly trend slide is all year-on-year
drop_secondary = [13, 14, 15, 16, 17, 18, 19] if not HAS_SECONDARY else \
    ([15, 16, 17] if not HAS_SOCIAL else []) + ([18] if not HAS_PRESS else []) + ([19] if not HAS_NEWS else [])
for n in drop_secondary:
    delete_slide(prs, S(n))

# ================================================================ 1 TITLE
s = S(1)
set_text(sid(s, 6), NAME)
set_text(sid(s, 11), *[x for x in (VENUE, ", ".join(x for x in (CITY, HOST) if x), MONTH) if x])
photo(s, sid(s, 8), general_image("title"), f"Add {NAME} photo")
logo = general_image("logo")
swap_logo(s, sid(s, 5), logo, "") if logo else blank_picture(sid(s, 5), "Add tournament logo")

# ================================================================ 2 CONTENTS
s = S(2)
toc = sid(s, 7).table
if not HAS_SECONDARY:                                    # drop "3 Secondary Media" and renumber 4 -> 3, 5 -> 4
    for i, r in enumerate(list(toc.rows)):
        if "Secondary" in r.cells[1].text: toc._tbl.remove(r._tr); break
    for r in toc.rows:
        for c in r.cells:
            t = c.text.strip()
            m_ = re.fullmatch(r"([45])(\.\d)?", t)
            if m_: cell(c, f"{int(m_.group(1)) - 1}{m_.group(2) or ''}")
if CFG.get("contact"):
    ct = sid(s, 11).table
    for i, line in enumerate(CFG["contact"][:3], start=1): cell(ct.cell(i, 0), line)
if not HAS_SECONDARY:
    for n, old_new in ((20, ("4", "3")), (23, ("4.1", "3.1")), (25, ("4.2", "3.2")), (36, ("4.3", "3.3")), (38, ("5", "4"))):
        for sh in S(n).shapes:
            if sh.has_text_frame and sh.text_frame.text.strip() == old_new[0]: set_text(sh, old_new[1])

# ================================================================ 4 TOPLINE SUMMARY
s = S(4)
set_text(sid(s, 33), m(AUD)); set_text(sid(s, 39), hrs(DUR)); set_text(sid(s, 46), hrs(BEXP)); set_text(sid(s, 53), usd(BVAL))
nw_top = top("broadcast-by-network", "aud", 3)
ct = top("broadcast-by-continent", "aud")
top_sp = SP[:3]
a_top = top("broadcast-by-asset", "value", 1)
set_text(sid(s, 68),
         f"Cumulative audience at the {NAME} totalled {m(AUD)}. {pct(LIN['aud'], AUD)} of this audience came from linear TV "
         f"({m(LIN['aud'])} viewers) and {m(DIG['aud'])} from digital streaming.",
         f"{pct(LIVE['aud'], AUD)} of the total audience came from live broadcasts ({m(LIVE['aud'])}).",
         f"Host market {HOST} delivered {m(dom_row['aud'])} viewers ({pct(dom_row['aud'], AUD)}); "
         f"{ct[0]['k']} was the largest region with {m(ct[0]['aud'])}." if ct else "")
set_text(sid(s, 72),
         f"The {NAME} showed {hrs(DUR)} of coverage across {N_MARKETS} markets in {YEAR}.",
         f"{pct(LIVE['dur'], DUR)} of coverage was live match programming ({hrs(LIVE['dur'])}); digital streaming "
         f"platforms carried {pct(DIG['dur'], DUR)} ({hrs(DIG['dur'])}).",
         f"{nw_top[0]['k']} was the largest broadcaster by audience ({m(nw_top[0]['aud'])})." if nw_top else "")
set_text(sid(s, 77),
         f"Broadcast partner value totalled {usd(BVAL)}, with linear TV providing {pct(LIN['value'], LIN['value'] + DIG['value'])} "
         f"({usd(LIN['value'])}).",
         f"Live broadcasts produced {pct(LIVE['value'], BVAL)} of partner value ({usd(LIVE['value'])}).",
         ("The top partners were " + ", ".join(f"{x['name']} ({usd(x['broadcast']['value'])})" for x in top_sp)
          + (f"; the {a_top[0]['k']} was the top performing asset." if a_top else ".")) if top_sp else "")

# ================================================================ 5 KEY MEDIA METRICS
s = S(5)
def kpi_rows(tid, rows_):
    tb = sid(s, tid).table
    cell(tb.cell(0, 1), YEAR)
    for i, (label, cur, prv, fmt) in enumerate(rows_, start=1):
        cell(tb.cell(i, 0), label); cell(tb.cell(i, 1), fmt(cur))
        if len(tb.columns) > 2:
            t = yoy(cur, prv); cell(tb.cell(i, 2), t); colour_yoy(tb.cell(i, 2), t)
kpi_rows(40, [("Linear TV", LIN["aud"], P_LIN_AUD, m), ("Streaming", DIG["aud"], P_DIG_AUD, m)])
kpi_rows(41, [("Live", LIVE["aud"], prev("broadcast-by-programme-type", "Live"), m),
              ("Non-Live", NONLIVE["aud"], prev_total("broadcast-by-programme-type") - prev("broadcast-by-programme-type", "Live"), m)])
kpi_rows(42, [("Linear TV", LIN["dur"], P_LIN_DUR, hrs), ("Streaming", DIG["dur"], P_DIG_DUR, hrs)])
kpi_rows(43, [("Live", LIVE["dur"], prev("broadcast-by-programme-type", "Live", "dur"), hrs),
              ("Non-Live", NONLIVE["dur"], prev_total("broadcast-by-programme-type", "dur") - prev("broadcast-by-programme-type", "Live", "dur"), hrs)])
tb = sid(s, 44).table
fill_rows(tb, [[f"By Platform", YEAR], ["Linear TV", usd(LIN["value"])], ["Streaming", usd(DIG["value"])],
               ["Social", usd(SOCIAL_VALUE) if HAS_SOCIAL else "–"], ["Total", usd(BVAL + SOCIAL_VALUE)]], start=0)
dash = lambda ok, v: v if ok else "–"
fill_rows(sid(s, 45).table, [["Metric", YEAR], ["Impressions", dash(HAS_SOCIAL, m(SOC2["impressions"]))],
                             ["Interactions", dash(HAS_SOCIAL, m(SOC2["interactions"]))],
                             ["No. Posts", dash(HAS_SOCIAL, n0(SOC2["posts"]))]], start=0)
tp = sid(s, 47).table
drop_links(sid(s, 47))
tpost = SOC2["top_inter"][0] if SOC2["top_inter"] else None
cell(tp.cell(0, 0), f"Top Post: {tpost['posted_by']} · {tpost['platform']}" if tpost else "Top Post: [add]")
if tpost and tpost.get("url"):
    tp.cell(0, 0).text_frame.paragraphs[0].runs[0].hyperlink.address = tpost["url"]
cell(tp.cell(1, 1), m(tpost["impressions"]) if tpost else "[add]")
cell(tp.cell(1, 3), m(tpost["interactions"]) if tpost else "[add]")
fill_rows(sid(s, 52).table, [["Metric", YEAR], ["No. Articles", dash(HAS_PRESS, n0(K["articles"]))],
                             ["Potential Reach", dash(HAS_PRESS, m(K["press_reach"]))]], start=0)
tb = sid(s, 53).table
cell(tb.cell(0, 1), YEAR)
for i, (cur, prv) in enumerate(((NB, prev_total("broadcast-by-country", "n")), (N_MARKETS, len([k for k in (PREV or {}).get("broadcast-by-country", {}) if k != "Global"]))), 1):
    cell(tb.cell(i, 1), n0(cur)); t = yoy(cur, prv); cell(tb.cell(i, 2), t); colour_yoy(tb.cell(i, 2), t)
tb = sid(s, 54).table
cell(tb.cell(0, 1), YEAR)
resize_rows(tb, max(1, len(PLATFORMS)), first_body=1, keep_tail=0)
for i, p in enumerate(PLATFORMS, 1):
    cell(tb.cell(i, 0), p); cell(tb.cell(i, 1), m(plat[p]["aud"]) if plat[p]["aud"] else "–")
    t = yoy(plat[p]["aud"], prev("broadcast-by-network", p)); cell(tb.cell(i, 2), t); colour_yoy(tb.cell(i, 2), t)
fill_rows(sid(s, 56).table, [["Metric", YEAR], ["No. Broadcast", dash(HAS_NEWS, n0(NEWS.get("n", 0)))],
                             ["Potential Household Reach", dash(HAS_NEWS, m(NEWS.get("aud", 0)))]], start=0)
set_text(sid(s, 5), "*Year-on-year change needs the previous edition's data." if not HAS_PREV else
         f"*{PREV_YEAR} figures from the previous edition's data.")

# ================================================================ 6 YEARLY TREND (only with previous-year data)
if HAS_PREV:
    s = S(6)
    ch = sid(s, 14).chart
    ch.replace_data(chart_data([PREV_YEAR, YEAR], [("Linear TV", [P_LIN_AUD, LIN["aud"]]), ("Digital Streaming", [P_DIG_AUD, DIG["aud"]]),
                                                    ("TOTAL", [P_AUD, AUD])]))
    set_label_fmt(ch, FMT_AUD)
    for sid_, (cur, prv, lab) in zip((8, 11, 12), ((AUD, P_AUD, "Total"), (DIG["aud"], P_DIG_AUD, "Digital"), (LIN["aud"], P_LIN_AUD, "TV"))):
        set_text(sid(s, sid_), yoy(cur, prv), lab)
    for sh in walk(s.shapes):                            # how each year was measured
        if sh.has_text_frame and "MEASUREMENT" in sh.text_frame.text.upper() and "YOUGOV" in sh.text_frame.text.upper():
            set_text(sh, CFG.get("previous_source", "GSIQ MEASUREMENT"))
    d = AUD - P_AUD
    set_paras(sid(s, 13), f"Global viewership at the {NAME} {'rose' if d >= 0 else 'dropped'} by {m(abs(d))}",
             f"Overall viewership in {YEAR} changed by {yoy(AUD, P_AUD)} on {PREV_YEAR}.",
             f"Digital streaming audiences changed by {yoy(DIG['aud'], P_DIG_AUD)} and linear TV by {yoy(LIN['aud'], P_LIN_AUD)}.")

# ================================================================ 8 GLOBAL BROADCAST AUDIENCE
s = S(8)
tb = sid(s, 28).table
for i, (label, cur, prv) in enumerate((("Total Broadcast Audience", AUD, P_AUD), ("TV Audience", LIN["aud"], P_LIN_AUD),
                                       *[(f"{p} Audience", plat[p]["aud"], prev("broadcast-by-network", p)) for p in PLATFORMS[:2]])):
    if i >= len(tb.rows): break
    cell(tb.cell(i, 0), label); cell(tb.cell(i, 1), m(cur)); t = yoy(cur, prv); cell(tb.cell(i, 2), t); colour_yoy(tb.cell(i, 2), t)
replace(sid(s, 41).chart, [r["k"] for r in pt], [("Audience", [r["aud"] for r in pt])])
hide_small_labels(sid(s, 41).chart, [r["aud"] for r in pt], 0.01)
plat_cats = ["Linear TV", "Digital Streaming"] + PLATFORMS
plat_aud = [LIN["aud"], max(0, DIG["aud"] - PLAT_AUD)] + [plat[p]["aud"] for p in PLATFORMS]
replace(sid(s, 42).chart, plat_cats, [("Audience", plat_aud)])
hide_small_labels(sid(s, 42).chart, plat_aud, 0.01)
ch = sid(s, 20).chart
replace(ch, [r["k"] for r in ct], [(PREV_YEAR, [prev("broadcast-by-continent", r["k"]) for r in ct]), (YEAR, [r["aud"] for r in ct])], FMT_AUD)
if not PREV: drop_series(ch, 0)
fill_rows(sid(s, 15).table, [["GLOBAL BROADCAST VIEWERSHIP", ""], [YEAR, m(AUD)], [PREV_YEAR, m(P_AUD) if P_AUD else "N/A"]], start=0)
remove_boxes(s, PCT_BOX)
set_paras(sid(s, 2),
         f"{'Viewership changed by ' + yoy(AUD, P_AUD) + ' year-on-year.' if HAS_PREV else f'The {NAME} drew a cumulative audience of {m(AUD)}.'}",
         f"{pct(LIN['aud'], AUD)} of the global broadcast audience came from linear TV, with {pct(LIVE['aud'], AUD)} of all "
         f"viewers watching live match programming.",
         f"{ct[0]['k']} was the largest region with {m(ct[0]['aud'])} viewers ({pct(ct[0]['aud'], AUD)})." if ct else "")
set_text(sid(s, 14), "*Global accounts for broadcasting where a market/region split is unavailable.")

# ================================================================ 9 AUDIENCE BY MARKET
s = S(9)
for tid, cur, prv in ((28, AUD, P_AUD), (29, LIN["aud"], P_LIN_AUD)):
    tb = sid(s, tid).table
    cell(tb.cell(1, 0), PREV_YEAR); cell(tb.cell(1, 1), m(prv) if prv else "N/A")
    cell(tb.cell(2, 0), YEAR); cell(tb.cell(2, 1), m(cur))
    t = yoy(cur, prv); cell(tb.cell(3, 1), t); colour_yoy(tb.cell(3, 1), t, fill=True)
mk10 = top("broadcast-by-country", "aud", 10, excl=("Global",))
ch = sid(s, 8).chart
replace(ch, [r["k"] for r in mk10], [(PREV_YEAR, [prev("broadcast-by-country", r["k"]) for r in mk10]), (YEAR, [r["aud"] for r in mk10])], FMT_AUD)
if not PREV: drop_series(ch, 0)
tb = sid(s, 19).table
cell(tb.cell(0, 0), PREV_YEAR); cell(tb.cell(1, 0), YEAR)
for j in range(1, len(tb.columns)):
    r = mk10[j - 1] if j - 1 < len(mk10) else None
    cell(tb.cell(0, j), (m(prev("broadcast-by-country", r["k"])) if PREV else "N/A") if r else "")
    cell(tb.cell(1, j), m(r["aud"]) if r else "")
if PREV:
    chg = [(r["k"], r["aud"] - prev("broadcast-by-country", r["k"]), r["aud"], prev("broadcast-by-country", r["k"]))
           for r in rows("broadcast-by-country") if r["k"] != "Global"]
    ups = sorted([c for c in chg if c[1] > 0], key=lambda c: -c[1])[:5]
    downs = sorted([c for c in chg if c[1] < 0], key=lambda c: c[1])[:5][::-1]
    replace(sid(s, 18).chart, [c[0] for c in ups] or ["–"], [("Total", [c[1] for c in ups] or [0])], FMT_AUD)
    replace(sid(s, 39).chart, [c[0] for c in downs] or ["–"], [("Total", [c[1] for c in downs] or [0])], '#,##0,"k"')
else:
    for i in (2, 18, 39): remove(sid(s, i))
remove_boxes(s, PCT_BOX)
set_paras(sid(s, 21),
         f"{mk10[0]['k']} was the largest market with {m(mk10[0]['aud'])} viewers ({pct(mk10[0]['aud'], AUD)} of the total)." if mk10 else "",
         f"{mk10[1]['k']} ({m(mk10[1]['aud'])}) and {mk10[2]['k']} ({m(mk10[2]['aud'])}) followed." if len(mk10) > 2 else "",
         f"Host market {HOST} delivered {m(dom_row['aud'])} viewers." if dom_row.get("aud") else "")

# ================================================================ 10 COVERAGE
s = S(10)
for tid, cur, prv in ((49, DUR, P_DUR), (50, LIN["dur"], P_LIN_DUR)):
    tb = sid(s, tid).table
    cell(tb.cell(1, 0), PREV_YEAR); cell(tb.cell(1, 1), hrs(prv) if prv else "N/A")
    cell(tb.cell(2, 0), YEAR); cell(tb.cell(2, 1), hrs(cur))
    t = yoy(cur, prv); cell(tb.cell(3, 1), t); colour_yoy(tb.cell(3, 1), t, fill=True)
ctd = top("broadcast-by-continent", "dur")
ch = sid(s, 8).chart
replace(ch, [r["k"] for r in ctd], [(PREV_YEAR, [prev("broadcast-by-continent", r["k"], "dur") / 3600 for r in ctd]),
                                    (YEAR, [r["dur"] / 3600 for r in ctd])], '#,##0" hrs"')
if not PREV: drop_series(ch, 0)
replace(sid(s, 28).chart, [r["k"] for r in pt], [("Coverage", [r["dur"] / 3600 for r in pt])])
hide_small_labels(sid(s, 28).chart, [r["dur"] for r in pt], 0.01)
plat_dur = [LIN["dur"] / 3600, max(0, DIG["dur"] - PLAT_DUR) / 3600] + [plat[p]["dur"] / 3600 for p in PLATFORMS]
replace(sid(s, 29).chart, plat_cats, [("Coverage", plat_dur)])
hide_small_labels(sid(s, 29).chart, plat_dur, 0.01)
remove_boxes(s, PCT_BOX)
set_paras(sid(s, 42),
         f"{'Global coverage changed by ' + yoy(DUR, P_DUR) + ' on ' + PREV_YEAR + '.' if HAS_PREV else f'The {NAME} delivered {hrs(DUR)} of broadcast coverage.'}",
         f"{pct(LIVE['dur'], DUR)} of coverage was live match programming ({hrs(LIVE['dur'])}); digital streaming platforms "
         f"showed {pct(DIG['dur'], DUR)} ({hrs(DIG['dur'])}).",
         f"{ctd[0]['k']} had the most coverage with {hrs(ctd[0]['dur'])}." if ctd else "")
set_text(sid(s, 17), "*Global accounts for broadcasting where a market/region split is unavailable.")

# ================================================================ 12 DOMESTIC
s = S(12)
dom_prev_aud = sum(v.get("aud", 0) for v in (PREV or {}).get("_domestic", {}).values())
dom_prev_dur = prev("broadcast-by-country", dom_row["k"], "dur")
for tid, cur, prv, f in ((25, dom_row["aud"], dom_prev_aud, m), (26, dom_row["dur"], dom_prev_dur, hrs)):
    tb = sid(s, tid).table
    cell(tb.cell(1, 0), PREV_YEAR); cell(tb.cell(1, 1), f(prv) if prv else "N/A")
    cell(tb.cell(2, 0), YEAR); cell(tb.cell(2, 1), f(cur))
    t = yoy(cur, prv); cell(tb.cell(3, 1), t); colour_yoy(tb.cell(3, 1), t, fill=True)
dn = [net[norm(n)] for n in DOMESTIC_NETWORKS if norm(n) in net]
if dn:
    replace(sid(s, 42).chart, [r["k"] for r in dn], [(PREV_YEAR, [prev("broadcast-by-network", r["k"]) for r in dn]),
                                                      (YEAR, [r["aud"] for r in dn])], FMT_AUD)
    if not PREV: drop_series(sid(s, 42).chart, 0)
else:                                                    # networks aren't split by market in the export
    remove(sid(s, 42)); set_text(sid(s, 38), "BROADCAST VIEWERSHIP BY NETWORK · [add]")
remove_boxes(s, PCT_BOX)
mt = sid(s, 8).table
for i in range(1, len(mt.rows)):
    for j in range(1, len(mt.columns)): cell(mt.cell(i, j), "[add]" if j == 1 and i == 1 else "–")
dd = sorted(DOM.get("broadcast_days", []), key=lambda r: r["k"])
ch = sid(s, 13).chart
if dd:
    ch.replace_data(chart_data([iso(r["k"]) for r in dd], [("Audience", [r.get("aud", 0) for r in dd])]))
    drop_axis_bounds(ch)
    ch.value_axis.tick_labels.number_format = "#,##0"; ch.value_axis.tick_labels.number_format_is_linked = False
keep = {5, 12, 35, 38, 41}                               # titles and commentary; the rest are match annotations
for sh in list(walk(s.shapes)):
    if sh.has_text_frame and sh.shape_id not in keep and len(sh.text_frame.text.strip()) > 20 and not sh.is_placeholder:
        remove(sh)
pk = max(dd, key=lambda r: r.get("aud", 0)) if dd else None
set_paras(sid(s, 35),
         f"Host market {HOST} delivered {m(dom_row['aud'])} viewers",
         f"The {NAME} gained an audience of {m(dom_row['aud'])} in {HOST} across {hrs(dom_row['dur'])} of coverage, "
         f"{pct(dom_row['aud'], AUD)} of the global total.",
         f"{dlong(pk['k'])} was the most watched day in {HOST} ({m(pk['aud'])})." if pk else "")

# ================================================================ 14 SECONDARY MEDIA OVERVIEW
if HAS_SECONDARY:
    s = S(14)
    byday = {}
    for tid in ("online-press-by-day", "broadcast-news-by-day"):
        for r in rows(tid): byday[r["k"]] = byday.get(r["k"], 0) + r.get("n", 0)
    for k, n_, *_ in SOC2["by_day"]: byday[k] = byday.get(k, 0) + n_
    sd = days_between([{"k": k, "n": v} for k, v in byday.items()], ["n"])
    ch = sid(s, 11).chart
    ch.replace_data(chart_data([d.strftime("%d/%m") for d, _ in sd], [("Items", [v[0] for _, v in sd])])); drop_axis_bounds(ch)
    pkd = max(sd, key=lambda t: t[1][0])
    items = {"Online Press": K["articles"], "Social Media": SOC2["posts"], "TV News": NEWS.get("n", 0)}
    tot_items = sum(items.values())
    set_text(sid(s, 13), f"PEAK {dlong(pkd[0]).upper()} {n0(pkd[1][0])} ITEMS"); set_text(sid(s, 14), f"TOTAL COVERAGE ITEMS {n0(tot_items)}")
    remove(sid(s, 15))
    replace(sid(s, 26).chart, list(items), [("Items", list(items.values()))])
    hide_small_labels(sid(s, 26).chart, list(items.values()), 0.08)    # keep colours; thin slices' labels collide (the table has them)
    fill_rows(sid(s, 28).table, [[k, n0(v)] for k, v in items.items()] + [["Total", n0(tot_items)]], start=1)
    big = max(items, key=items.get)
    set_text(sid(s, 4), f"Secondary media coverage peaked on {dlong(pkd[0])} with {n0(pkd[1][0])} items.",
             f"{big} accounted for {pct(items[big], tot_items)} of all secondary media items.")
    _sp = [u["span"] for u in (PU, TU) if u and u.get("span")]
    if _sp: _w = (min(a for a, _ in _sp), max(b for _, b in _sp))
    else: _w = (mw[0], mw[1])
    set_text(sid(s, 22), (f"{'Online press and TV news' if _sp else 'Secondary media'} is representative of {dlong(_w[0])} – {dlong(_w[1])}. " + SOC_NOTE).strip()
             if (HAS_PRESS or HAS_NEWS) else (SOC_NOTE or f"Secondary media is representative of {dlong(mw[0])} – {dlong(mw[1])}."))

# ================================================================ 15 SOCIAL MEDIA SUMMARY
if HAS_SOCIAL:
    s = S(15)
    plats = SOC2["by_platform"][:5]
    tb = sid(s, 7).table
    resize_rows(tb, len(plats), first_body=1, keep_tail=1)
    fill_rows(tb, [[p] + [n0(x) for x in v] for p, *v in plats])
    fill_rows(tb, [["Total", n0(SOC2["posts"]), n0(SOC2["impressions"]), n0(SOC2["video_views"]), n0(SOC2["interactions"])]],
              start=len(plats) + 1)
    acc = [(k, v) for k, v in SOC2["accounts"] if v > 0]
    replace(sid(s, 34).chart, [k for k, _ in acc], [("Interactions", [v for _, v in acc])])
    hide_small_labels(sid(s, 34).chart, [v for _, v in acc], 0.03)
    ks = SOC2["by_day"]
    replace(sid(s, 16).chart, [iso(k).strftime("%d/%m") for k, *_ in ks],
            [("Average Impressions", [im / n_ if n_ else 0 for _, n_, im, _i in ks]),
             ("Average Interactions", [it / n_ if n_ else 0 for _, n_, _m, it in ks])], "#,##0")
    remove(sid(s, 10))
    for sh in list(walk(s.shapes)):                     # dashed "End of Tournament" line
        if sh.shape_type == 9 and sh.height > sh.width: remove(sh)
    p0 = plats[0] if plats else None
    a0 = max(acc, key=lambda t: t[1]) if acc else None
    set_text(sid(s, 35), (f"{p0[0]} carried the most social traffic with {n0(p0[1])} posts ({pct(p0[1], SOC2['posts'])} of all posts), "
                          f"{m(p0[2])} impressions and {m(p0[4])} interactions.") if p0 else "",
             f"Posts generated {m(SOC2['impressions'])} impressions, {m(SOC2['video_views'])} video views and "
             f"{m(SOC2['interactions'])} interactions.",
             f"{a0[0]} accounts produced the most interactions ({m(a0[1])}, {pct(a0[1], SOC2['interactions'])})." if a0 else "")
    set_text(sid(s, 8), SOC_NOTE or f"Secondary media is representative of {dlong(mw[0])} – {dlong(mw[1])}.")

    def fill_top_posts(slide, posts, metric):
        """Three panels: header ACCOUNT · PLATFORM (linked to the post), followers [add], the metric, blank screenshot."""
        panels = sorted([g for g in slide.shapes if g.shape_type == 6 and any(
            t.has_text_frame and "·" in t.text_frame.text for t in walk(g.shapes))], key=lambda g: g.left)
        tbls = sorted([t for t in slide.shapes if t.has_table], key=lambda t: t.left)
        pics = [sh for sh in slide.shapes if sh.shape_type == 13]
        big = max((p.width * p.height for p in pics), default=0)
        for sh in pics:                                  # main screenshot -> blank frame; caption overlays -> removed
            if sh.width * sh.height >= 0.5 * big: blank_picture(sh, "Add post screenshot")
            else: remove(sh)
        for i, g in enumerate(panels):
            p = posts[i] if i < len(posts) else None
            head = next(t for t in walk(g.shapes) if t.has_text_frame and "·" in t.text_frame.text)
            drop_links(head)
            set_text(head, f"{p['posted_by']} · {p['platform']}".upper() if p else "[ACCOUNT · PLATFORM]")
            if p and p.get("url"):
                head.text_frame.paragraphs[0].runs[0].hyperlink.address = p["url"]
            for t in tbls[2 * i:2 * i + 2]:
                lab = t.table.cell(0, 0).text.upper()
                cell(t.table.cell(1, 0), "[add]" if ("FOLLOW" in lab or not p) else m(p[metric]))
    if SOC2["top_views"] or SOC2["top_inter"]:
        fill_top_posts(S(16), SOC2["top_views"], "video_views")
        fill_top_posts(S(17), SOC2["top_inter"], "interactions")
    else:
        for n in (16, 17):                               # no post-level data: chosen by hand
            fill_top_posts(S(n), [], "interactions")

# ================================================================ 18 ONLINE PRESS
if HAS_PRESS:
    s = S(18)
    pc = top("online-press-by-country", "n", 10)[::-1]
    replace(sid(s, 11).chart, [sc(r["k"]) for r in pc], [("Articles", [r["n"] for r in pc])], "#,##0")
    fill_rows(sid(s, 13).table, [["Total Articles", n0(K["articles"])], ["Global Potential Readership Reach", m(K["press_reach"])]], start=0)
    pubs = top("online-press-by-publication", "aud", 6)   # highest potential reach (export: outlet average final reach), with their articles
    replace(sid(s, 18).chart, [r["k"] for r in pubs], [("Potential Reach", [r["aud"] for r in pubs]), ("No. of Articles", [r["n"] for r in pubs])])
    pdays = days_between(rows("online-press-by-day"), ["n"])
    cum, run = [], 0
    for _, v in pdays: run += v[0]; cum.append(run)
    ch = sid(s, 16).chart
    ch.replace_data(chart_data([d.strftime("%d/%m") for d, _ in pdays], [("Cumulative Articles", cum), ("Daily Articles", [v[0] for _, v in pdays])]))
    drop_axis_bounds(ch)
    if len(pdays) > 14: peak_labels(ch, ["#,##0", "#,##0"])                  # a label on every day of a long window is unreadable
    set_text(sid(s, 22), n0(K["articles"])); remove(sid(s, 17))
    if PU:
        nc_ = f" {n0(PU['no_country'])} without a country are not shown by country." if PU["no_country"] else ""
        set_text(sid(s, 10), f"*Articles {dlong(PU['span'][0])} – {dlong(PU['span'][1])}; reach = sum of outlet average reach.{nc_}")
    else:
        set_text(sid(s, 10), f"*Total Articles refers to all articles across the monitoring period ({dlong(mw[0])} – {dlong(mw[1])}).")

# ================================================================ 19 TV NEWS
if HAS_NEWS:
    s = S(19)
    nc = top("broadcast-news-by-country", "n")
    tb = sid(s, 30).table
    top10, rest = nc[:10], nc[10:]
    resize_rows(tb, len(top10), first_body=1, keep_tail=1)
    fill_rows(tb, [[str(i), r["k"], n0(r["n"]), m(r["aud"])] for i, r in enumerate(top10, 1)])
    fill_rows(tb, [["-", "Others", n0(sum(r["n"] for r in rest)), m(sum(r["aud"] for r in rest))]], start=len(top10) + 1)
    nd = days_between(rows("broadcast-news-by-day"), ["n"])
    cum, run = [], 0
    for _, v in nd: run += v[0]; cum.append(run)
    ch = sid(s, 32).chart
    ch.replace_data(chart_data([d.strftime("%d/%m") for d, _ in nd], [("Cumulative Broadcasts", cum), ("Broadcasts Per Day", [v[0] for _, v in nd])]))
    drop_axis_bounds(ch)
    if len(nd) > 14: peak_labels(ch, ["#,##0", "#,##0"])
    set_text(sid(s, 51), m(NEWS.get("aud", 0))); set_text(sid(s, 44), n0(NEWS.get("n", 0))); remove(sid(s, 6))
    if TU:
        set_text(sid(s, 9), f"TV news broadcasts from {dlong(TU['span'][0])} – {dlong(TU['span'][1])} ({' / '.join(TU['by_source'])}). "
                            f"Potential household reach counts each broadcaster once.")
    else:
        set_text(sid(s, 9), f"Secondary media is representative of {dlong(mw[0])} – {dlong(mw[1])}.")

# ================================================================ 21 PARTNER EVENT SUMMARY
s = S(21)
bv = lambda x: x["broadcast"]["value"]
spb = sorted(SP, key=lambda x: -bv(x))
t10 = spb[:10]
replace(sid(s, 112).chart, [x["name"] for x in t10], [("Partner Value", [bv(x) for x in t10])], FMT_CUR_SHORT)
for sh in list(s.shapes):                              # dashed "tours" divider
    if sh.shape_type == 9 and sh.height > sh.width: remove(sh)
assets8 = top("broadcast-by-asset", "value", 8)
replace(sid(s, 113).chart, [r["k"] for r in assets8], [("Partner Value", [r["value"] for r in assets8])], FMT_CUR_SHORT)
fill_rows(sid(s, 114).table, [["Broadcast AVE", usd(BAVE)], ["Broadcast Partner Value", usd(BVAL)], ["Brand Exposure Hours", n0(BEXP / 3600)]], start=0)
topc = top("broadcast-by-country", "value", 1, excl=("Global",))
tb = sid(s, 116).table
fill_rows(tb, [["Top Brand", spb[0]["name"] if spb else "–", usd(bv(spb[0])) if spb else "–"],
               ["Top Asset", assets8[0]["k"] if assets8 else "–", usd(assets8[0]["value"]) if assets8 else "–"],
               ["Top Country", topc[0]["k"] if topc else "–", usd(topc[0]["value"]) if topc else "–"]], start=1)
fill_rows(sid(s, 11).table, [["Social Value", usd(SOCIAL_VALUE) if HAS_SOCIAL else "N/A"],
                             ["Broadcast & Social Value", usd(BVAL + SOCIAL_VALUE)]], start=0)
set_text(sid(s, 4), "PARTNER VALUE · TOP 10")
set_text(sid(s, 16),
         f"The {NAME} returned a total broadcast partner value of {usd(BVAL)} from {n0(BEXP/3600)} brand exposure hours"
         + (f", with a further {usd(SOCIAL_VALUE)} in social value." if HAS_SOCIAL else "."),
         f"{spb[0]['name']} returned the highest partner value at {usd(bv(spb[0]))} ({pct(bv(spb[0]), BVAL)} of the total)." if spb else "",
         f"The {assets8[0]['k']} produced {usd(assets8[0]['value'])} ({pct(assets8[0]['value'], BVAL)} of broadcast value)." if assets8 else "",
         f"{topc[0]['k']} was the primary market for partner value ({usd(topc[0]['value'])})." if topc else "")

# ================================================================ 22 / 24 PARTNER TILE GRIDS (global, domestic)
def tile_map(slide):
    """Partner tiles in reading order: (table, logo shape above it); the first wide navy tile is the total tile."""
    tbls = sorted([sh for sh in slide.shapes if sh.has_table and len(sh.table.rows) == 3 and len(sh.table.columns) == 2],
                  key=lambda sh: (round(sh.top / 91440), sh.left))
    logos = [sh for sh in slide.shapes if sh.shape_type == 13 or (sh.has_text_frame and sh.name.startswith("Title 44") and sh.top > Inches(2))]
    out = []
    for t in tbls:
        cands = [l for l in logos if t.left - Inches(0.2) <= l.left + l.width // 2 <= t.left + t.width + Inches(0.2)
                 and t.top - Inches(1.4) <= l.top + l.height // 2 <= t.top]
        cands.sort(key=lambda l: -(l.width * l.height))
        for extra in cands[1:]: remove(extra)              # e.g. a picture logo and a text logo in the same tile
        out.append((t, cands[0] if cands else None))
    return out

def fill_grid(slides, items, total, title=None, note=None, flag=None):
    for k, sl in enumerate(slides):
        tiles = tile_map(sl)
        tot_tile = next(((t, l) for t, l in tiles if t.shape_id == 38), None)
        rest = [(t, l) for t, l in tiles if t.shape_id != 38]
        if tot_tile and flag and tot_tile[1] is not None and tot_tile[1].shape_type == 13:
            swap_logo(sl, tot_tile[1], flag, "")
        if tot_tile:
            fill_rows(tot_tile[0].table, [["Brand Exposure", bhms(total[0])], ["AVE", usd(total[1])], ["Partner Value", usd(total[2])]], start=0)
        chunk = items[k * TILES:(k + 1) * TILES]
        for (t, l), it in zip(rest, chunk + [None] * len(rest)):
            if it is None:
                remove(t)
                if l is not None: remove(l)
                continue
            name, exp, ave, val, logo_file = it
            fill_rows(t.table, [["Brand Exposure", bhms(exp)], ["AVE", usd(ave)], ["Partner Value", usd(val)]], start=0)
            if l is not None:
                swap_logo(sl, l, logo_file, name)
        # empty tile frames (rounded rectangles behind removed tables) stay; drop frames with nothing in them
        if title: set_text(sid(sl, 45), title)
        if note is not None: set_text(sid(sl, 47), note)

logo_by_name = {norm(x["raw_name"]): logo_path(x) for x in SP}
fill_grid(glob_slides, [(x["name"], x["broadcast"]["exposure_secs"], x["broadcast"]["ave"], bv(x), logo_path(x)) for x in spb],
          (BEXP, BAVE, BVAL))
dom_items = [(r["k"], r.get("exp", 0), r.get("ave", 0), r.get("value", 0), logo_by_name.get(norm(r["k"]))) for r in dom_sp]
fill_grid(dom_slides, dom_items, (sum(r.get("exp", 0) for r in dom_sp), sum(r.get("ave", 0) for r in dom_sp), sum(r.get("value", 0) for r in dom_sp)),
          flag=(OUT_DIR / DOM["flag"]) if DOM.get("flag") else None, title=f"{HOST}*", note=f"Partner performance in {HOST}, the host market, varied by brand, with differences driven by "
                                f"exposure duration and broadcast visibility.")
for sl in glob_slides + dom_slides:                    # tile frames left empty when the last page isn't full
    for sh in list(sl.shapes):
        if sh.shape_type != 1 or (sh.has_text_frame and sh.text_frame.text.strip()):
            continue
        if not (Inches(2.5) < sh.width < Inches(3.4) and sh.height > Inches(1.5)):
            continue
        x0, y0, x1, y1 = sh.left, sh.top, sh.left + sh.width, sh.top + sh.height
        filled = any(o is not sh and (o.has_table or o.shape_type == 13 or (o.has_text_frame and o.text_frame.text.strip()))
                     and x0 <= o.left + o.width // 2 <= x1 and y0 <= o.top + o.height // 2 <= y1 for o in sl.shapes)
        if not filled: remove(sh)

# ================================================================ PARTNER SLIDES
for x, s in zip(SP, partner_slides):
    swap_logo(s, sid(s, 13), logo_path(x), x["name"])
    b = x["broadcast"]
    sv = x.get("social_value", 0) if HK else sum(x["by_media"].get(k, {}).get("value", 0) for k in ("Social Media", "Social Video"))
    fill_rows(sid(s, 9).table, [["Brand Exposure", hrs(b["exposure_secs"])], ["Brand Exposure Per Hour", mmss(b["exposure_per_hr_secs"])],
                                ["AVE", usd(b["ave"])], ["SIQ+", f"{b.get('siq', 0):.2f}"], ["Partner Value", usd(b["value"])],
                                ["Social Partner Value*", usd(sv) if sv else "N/A"], ["Combined Partner Value*", usd(b["value"] + sv)]], start=0)
    arows = [a for a in x["assets"] if a.get("value", 0) > 0 and norm(a["k"]) != "allassets"][:7]
    tb = sid(s, 23).table
    resize_rows(tb, max(1, len(arows)), first_body=2, keep_tail=0)
    fill_rows(tb, [[a["k"], bhms(a.get("exp", 0)), mmss(a.get("exp_hr", 0)), f"{a.get('siq', 0):.2f}", usd(a.get("ave", 0)), usd(a.get("value", 0))]
                   for a in arows] or [["No broadcast assets", "–", "–", "–", "–", "–"]], start=2)
    remove(sid(s, 27))
    host = next((r for r in x.get("broadcast_countries", []) if norm(r["k"]) == norm(HOST)), None)
    tb = sid(s, 38).table
    fill_rows(tb, [[HOST, bhms(host.get("exp", 0)) if host else "–", usd(host.get("ave", 0)) if host else "–",
                    usd(host.get("value", 0)) if host else "–"]], start=2)
    regs = [r for r in x["regions"] if r.get("value", 0) > 0][:5]
    for tid, r in zip((41, 45, 46, 47, 48), regs + [None] * 5):
        if r is None: remove(sid(s, tid)); continue
        fill_rows(sid(s, tid).table, [[r["k"], bhms(r.get("exp", 0)), usd(r.get("ave", 0)), usd(r.get("value", 0))]], start=0)
    cell(tb.cell(0, 0), f"HOST MARKET VALUE & TOP {len(regs)} REGIONS")
    ptv = sorted(x["programme_types"], key=lambda r: -r.get("value", 0))
    if ptv:
        replace(sid(s, 11).chart, [r["k"] for r in ptv], [("Value", [r.get("value", 0) for r in ptv])])
        hide_small_labels(sid(s, 11).chart, [r.get("value", 0) for r in ptv], 0.01)
    xd = days_between(x["days"], ["value"])
    cum, run = [], 0
    for _, v in xd: run += v[0]; cum.append(run)
    if xd:
        ch = sid(s, 39).chart
        ch.replace_data(chart_data([d.strftime("%d/%m/%Y") for d, _ in xd], [("Cumulative Value", cum), ("Value per Day", [v[0] for _, v in xd])]))
        drop_axis_bounds(ch)
    remove(sid(s, 6))
    m5 = [r for r in x.get("broadcast_countries", []) if r.get("value", 0) > 0 and r["k"] != "Global"][:5][::-1]
    if m5: replace(sid(s, 12).chart, [sc(r["k"]) for r in m5], [("Value", [r["value"] for r in m5])], FMT_CUR_SHORT)
    for sh in s.shapes:
        if sh.has_text_frame and "inclusive of" in sh.text_frame.text and "Europe total" in sh.text_frame.text:
            replace_collapsed_shape(sh, re.compile(r"\s*Europe total inclusive of [^.]*\."))

# ================================================================ 37 EVENT GALLERY
s = S(37)
pics = sorted([sh for sh in s.shapes if sh.shape_type == 13], key=lambda sh: (round(sh.top / 91440), sh.left))
labels = []
for g in sorted([sh for sh in s.shapes if sh.shape_type == 6], key=lambda sh: sh.top):
    subs = sorted([c for c in g.shapes if c.shape_type == 6], key=lambda c: c.left)
    for c in subs:
        tb_ = next((t for t in walk(c.shapes) if t.has_text_frame and t.text_frame.text.strip()), None)
        if tb_ is not None: labels.append(tb_)
for sh in list(walk(s.shapes)):                         # yellow highlight boxes drawn on the old photos
    if sh.shape_type == 1 and not (sh.has_text_frame and sh.text_frame.text.strip()): remove(sh)
gal = []
for x in SP:                                           # one photo per sponsor, most valuable first
    ph = images_for(x["raw_name"], [a["k"] for a in x["assets"] if a.get("value", 0) > 0], n=1)
    if ph and ph[0][1]: gal.append((x["name"], ph[0][0], ph[0][1]))
for i, pic in enumerate(pics):
    g_ = gal[i] if i < len(gal) else None
    photo(s, pic, g_[2] if g_ else None, "Add partner photo")
    if i < len(labels): set_text(labels[i], f"{g_[0]} · {g_[1]}".upper() if g_ else "[PARTNER · ASSET]")

# ================================================================ 39-42 BROADCAST AUDIT (markets, then networks)
def fill_audit(slides, chunks_, head, title):
    tables = []
    for sl in slides:
        tables += [(sl, t) for t in sorted([sh for sh in sl.shapes if sh.has_table], key=lambda sh: sh.left)]
        for sh in sl.shapes:
            if sh.has_text_frame and "AUDIT" in sh.text_frame.text.upper(): set_text(sh, title)
    for (sl, tshape), ch_ in zip(tables, chunks_ + [None] * len(tables)):
        if ch_ is None: remove(tshape); continue
        tb_ = tshape.table
        fill_rows(tb_, [head], start=0, size=10)
        resize_rows(tb_, len(ch_), first_body=1, keep_tail=0)
        fill_rows(tb_, [[r["k"], n0(r["n"]), m(r["aud"]), hms(r["dur"], pad=False), usd(r["value"]), pct(r["aud"], AUD, 1)] for r in ch_])
    for sl in slides:
        if not any(sh.has_table for sh in sl.shapes): delete_slide(prs, sl)
fill_audit(mk_slides, mk_chunks, ["Market", "Broadcasts", "Audience", "Coverage", "Partner Value", "Audience %"], "BROADCAST AUDIT · MARKETS")
fill_audit(nw_slides, nw_chunks, ["Network", "Broadcasts", "Audience", "Coverage", "Partner Value", "Audience %"], "BROADCAST AUDIT · NETWORKS")

for n in (14, 15, 18, 19):                              # dashed "End of Tournament" lines mark the template's dates
    for sh in list(walk(S(n).shapes)):
        if sh.shape_type == 9 and sh.height > sh.width: remove(sh)
for s in partner_slides:
    for sh in list(walk(s.shapes)):
        if sh.shape_type == 9 and sh.height > sh.width: remove(sh)
for sl in prs.slides:                                   # charts refilled from this event's data
    if sl in static: continue
    for sh in sl.shapes:
        if getattr(sh, "has_chart", False) and sh.has_chart: strip_user_shapes(sh.chart)

# ================================================================ text clean-up across the deck
pairs = [(OLD.upper(), SHORT.upper()), (OLD, NAME), (OLD_MONTH.upper(), MONTH.upper()), (OLD_MONTH, MONTH)]
replace_in_runs(prs, [(a, b) for a, b in pairs if a and a != b], skip=static)
replace_collapsed(prs, [(OLD.upper(), SHORT.upper()), (OLD, SHORT), (OLD_MONTH.upper(), MONTH.upper()), (OLD_MONTH, MONTH)])
old_date = CFG.get("template_report_date", "17 November 2026")
replace_collapsed(prs, [(old_date, REPORT_DATE), ("November 17, 2026", REPORT_DATE)] + ([("$", CUR)] if CUR != "$" else []))

OUT.parent.mkdir(parents=True, exist_ok=True)
prs.save(OUT)
print("saved", OUT, len(prs.slides), "slides;", len(partner_slides), "partner slides;",
      "previous-year data:", "yes" if HAS_PREV else "no", "; secondary media:",
      ", ".join(n for n, ok in (("social", HAS_SOCIAL), ("press", HAS_PRESS), ("TV news", HAS_NEWS)) if ok) or "none (section removed)")
