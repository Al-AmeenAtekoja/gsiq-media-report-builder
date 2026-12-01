"""Shared python-pptx helpers for filling GSIQ report templates.

Used by build_pptx.py (GSIQ audit-workbook flow) and padel/build_padel_pptx.py (report-builder JSON flow).
Shapes are addressed by shape_id (stable across duplicates of a template slide).
"""
import copy
from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.parts.chart import ChartPart
from pptx.util import Pt, Inches, Emu

ACC1, ACC2, ACC3 = MSO_THEME_COLOR.ACCENT_1, MSO_THEME_COLOR.ACCENT_2, MSO_THEME_COLOR.ACCENT_3
ACC4, ACC5, ACC6 = MSO_THEME_COLOR.ACCENT_4, MSO_THEME_COLOR.ACCENT_5, MSO_THEME_COLOR.ACCENT_6
DK1 = MSO_THEME_COLOR.TEXT_1
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
FMT_INT = '#,##0'

def paint(color_format, c, brightness=None):
    if isinstance(c, RGBColor): color_format.rgb = c
    else: color_format.theme_color = c
    if brightness is not None: color_format.brightness = brightness

def walk(shapes):
    for s in shapes:
        yield s
        if s.shape_type == 6:
            yield from walk(s.shapes)

def sid(slide, shape_id):
    for s in walk(slide.shapes):
        if s.shape_id == shape_id:
            return s
    raise KeyError(f"shape {shape_id} not on slide")

def set_text(shape, *paras, size=None, bold=None, color=None):
    """Replace text keeping the first run's formatting; each arg is one paragraph; '\v' = line break."""
    tf = shape.text_frame
    ps = tf.paragraphs
    proto_p = ps[0]._p
    proto_r = proto_p.find(qn("a:r"))
    if proto_r is None:
        for p in ps:
            r = p._p.find(qn("a:r"))
            if r is not None:
                proto_r = r; break
    body = tf._txBody
    for p in list(body.findall(qn("a:p"))):
        body.remove(p)
    for text in paras:
        p = copy.deepcopy(proto_p)
        for ch in list(p):
            if ch.tag in (qn("a:r"), qn("a:br"), qn("a:fld")):
                p.remove(ch)
        end = p.find(qn("a:endParaRPr"))
        for i, line in enumerate(str(text).split("\v")):
            if i:
                br = etree.SubElement(p, qn("a:br"))
                if proto_r is not None and proto_r.find(qn("a:rPr")) is not None:
                    br.append(copy.deepcopy(proto_r.find(qn("a:rPr"))))
                if end is not None: end.addprevious(br)
            r = copy.deepcopy(proto_r) if proto_r is not None else etree.SubElement(p, qn("a:r"))
            if r.find(qn("a:t")) is None:
                etree.SubElement(r, qn("a:t"))
            r.find(qn("a:t")).text = line
            if end is not None: end.addprevious(r)
            else: p.append(r)
        body.append(p)
    if size or bold is not None or color:
        for p in tf.paragraphs:
            for r in p.runs:
                if size: r.font.size = Pt(size)
                if bold is not None: r.font.bold = bold
                if color: paint(r.font.color, color)

def remove(shape):
    el = shape._element
    el.getparent().remove(el)

def cell(c, text, bold=None, size=None, color=None):
    tf = c.text_frame
    p = tf.paragraphs[0]
    runs = p.runs
    if runs:
        runs[0].text = str(text)
        for r in runs[1:]: r._r.getparent().remove(r._r)
    else:
        r = p.add_run(); r.text = str(text)
    for extra in tf.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    r = p.runs[0]
    if bold is not None: r.font.bold = bold
    if size: r.font.size = Pt(size)
    if color: paint(r.font.color, color)

def resize_rows(table, n_body, first_body=1, keep_tail=1, proto_idx=None):
    """Make the table have exactly n_body rows between header rows and tail rows."""
    tbl = table._tbl
    trs = tbl.findall(qn("a:tr"))
    head, body, tail = trs[:first_body], trs[first_body:len(trs)-keep_tail], trs[len(trs)-keep_tail:]
    while len(body) > n_body:
        tbl.remove(body.pop())
    proto = body[proto_idx if proto_idx is not None else -1]
    while len(body) < n_body:
        new = copy.deepcopy(proto)
        (body[-1] if body else head[-1]).addnext(new)
        body.append(new)

def fill_rows(table, rows, start=1, **kw):
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            cell(table.cell(start + i, j), v, **kw)

def set_row_height(table, h_in):
    for r in table.rows: r.height = Inches(h_in)

def shrink_table(table, size):
    for r in table.rows:
        for c in r.cells:
            c.margin_top = c.margin_bottom = Emu(9000)
            for p in c.text_frame.paragraphs:
                for run in p.runs: run.font.size = Pt(size)

# ------------------------------------------------------------------ chart helpers
def chart_data(cats, series, fmt=None):
    cd = CategoryChartData(number_format=fmt) if fmt else CategoryChartData()
    cd.categories = cats
    for name, vals in series:
        cd.add_series(name, [float(v) for v in vals])
    return cd

def set_label_fmt(chart, fmt):
    cs = chart._chartSpace
    for dl in list(cs.iter(qn("c:dLbls"))) + list(cs.iter(qn("c:dLbl"))):
        nf = dl.find(qn("c:numFmt"))
        if nf is None:
            if dl.tag == qn("c:dLbl"): continue
            nf = etree.Element(qn("c:numFmt")); dl.insert(0, nf)
        nf.set("formatCode", fmt); nf.set("sourceLinked", "0")
    for ax in cs.iter(qn("c:valAx")):
        nf = ax.find(qn("c:numFmt"))
        if nf is not None:
            nf.set("formatCode", fmt); nf.set("sourceLinked", "0")

def drop_axis_bounds(chart):
    for sc in chart._chartSpace.iter(qn("c:scaling")):
        for tag in ("c:max", "c:min"):
            e = sc.find(qn(tag))
            if e is not None: sc.remove(e)

def replace(chart, cats, series, fmt=None):
    chart.replace_data(chart_data(cats, series, FMT_INT))
    drop_axis_bounds(chart)
    if fmt: set_label_fmt(chart, fmt)
    # labels read from a worksheet range ("value from cells") keep the template's old numbers: show the values instead
    cs = chart._chartSpace
    C15 = "{http://schemas.microsoft.com/office/drawing/2012/chart}"
    for ext in list(cs.iter(qn("c:ext"))):
        if any(ch.tag in (C15 + "datalabelsRange", C15 + "showDataLabelsRange") for ch in ext):
            dls = ext.getparent().getparent()
            ext.getparent().remove(ext)
            if dls.tag == qn("c:dLbls"):
                sv = dls.find(qn("c:showVal"))
                if sv is not None and not any(dls.find(qn(t)) is not None and dls.find(qn(t)).get("val") == "1"
                                              for t in ("c:showPercent", "c:showCatName", "c:showSerName")):
                    sv.set("val", "1")
    for el in list(cs.iter(C15 + "dlblRangeCache")) + list(cs.iter(C15 + "datalabelsRange")):
        el.getparent().remove(el)
    # drop point labels carrying their own typed text (they would keep showing the template's old numbers)
    for dl in list(chart._chartSpace.iter(qn("c:dLbl"))):
        if dl.find(qn("c:tx")) is not None:
            dl.getparent().remove(dl)
    # drop any stale per-point label overrides beyond the new category count
    for ser in chart._chartSpace.iter(qn("c:ser")):
        for dl in ser.iter(qn("c:dLbl")):
            idx = dl.find(qn("c:idx"))
            if idx is not None and int(idx.get("val")) >= len(cats):
                dl.getparent().remove(dl)
        for dpt in list(ser.findall(qn("c:dPt"))):
            idx = dpt.find(qn("c:idx"))
            if idx is not None and int(idx.get("val")) >= len(cats):
                ser.remove(dpt)

def hide_small_labels(chart, vals, thresh=0.03):
    tot = sum(vals) or 1
    ser = next(chart._chartSpace.iter(qn("c:ser")))
    dls = ser.find(qn("c:dLbls"))
    if dls is None: return
    for i, v in enumerate(vals):
        if v / tot < thresh:
            for old in dls.findall(qn("c:dLbl")):
                if old.find(qn("c:idx")).get("val") == str(i): dls.remove(old)
            dl = etree.Element(qn("c:dLbl"))
            etree.SubElement(dl, qn("c:idx")).set("val", str(i))
            etree.SubElement(dl, qn("c:delete")).set("val", "1")
            dls.insert(0, dl)

def point_color(chart, idx, color):
    chart.plots[0].series[0].points[idx].format.fill.solid()
    paint(chart.plots[0].series[0].points[idx].format.fill.fore_color, color)

# ------------------------------------------------------------------ slide duplication (charts are deep-cloned)
def clone_chart_part(part):
    el = copy.deepcopy(part._element)
    ext = el.find(qn("c:externalData"))
    if ext is not None: el.remove(ext)
    pkg = part.package
    new = ChartPart.load(pkg.next_partname(ChartPart.partname_template), part.content_type, pkg,
                         etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True))
    xl = part.chart_workbook.xlsx_part
    if xl is not None:
        new.chart_workbook.update_from_xlsx_blob(xl.blob)
    return new

def dup_slide(prs, src, after):
    new = prs.slides.add_slide(src.slide_layout)
    tree = new.shapes._spTree
    for s in list(new.shapes): remove(s)
    rmap = {}
    for rId, rel in src.part.rels.items():
        if rel.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE): continue
        if rel.is_external:
            rmap[rId] = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        elif rel.reltype == RT.CHART:
            rmap[rId] = new.part.relate_to(clone_chart_part(rel.target_part), RT.CHART)
        else:
            rmap[rId] = new.part.relate_to(rel.target_part, rel.reltype)
    for el in src.shapes._spTree:
        if el.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")): continue
        c = copy.deepcopy(el)
        for node in c.iter():
            for attr in list(node.attrib):
                if attr.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"):
                    if node.get(attr) in rmap: node.set(attr, rmap[node.get(attr)])
        tree.append(c)
    moved = list(prs.slides._sldIdLst)[-1]
    after_id(prs, after).addnext(moved)
    return new

def after_id(prs, slide):
    for sldId in prs.slides._sldIdLst:
        if prs.part.related_part(sldId.rId) is slide.part:
            return sldId



def peak_labels(chart, fmts=None):
    """Label only each series' highest point (line charts read badly with a label on every point)."""
    for si, ser in enumerate(chart._chartSpace.iter(qn("c:ser"))):
        for old in ser.findall(qn("c:dLbls")):
            ser.remove(old)
        val = ser.find(qn("c:val"))
        pts = [(int(p.get("idx")), float(p.find(qn("c:v")).text)) for p in val.iter(qn("c:pt"))] if val is not None else []
        if not pts:
            continue
        peak = max(pts, key=lambda t: t[1])[0]
        dls = etree.Element(qn("c:dLbls"))
        dl = etree.SubElement(dls, qn("c:dLbl"))
        etree.SubElement(dl, qn("c:idx")).set("val", str(peak))
        if fmts and si < len(fmts) and fmts[si]:
            nf = etree.SubElement(dl, qn("c:numFmt")); nf.set("formatCode", fmts[si]); nf.set("sourceLinked", "0")
        if etree.QName(ser.getparent()).localname in ("lineChart", "scatterChart"):   # area/bar charts reject "t"
            etree.SubElement(dl, qn("c:dLblPos")).set("val", "t")
        for tag, v in (("showLegendKey", "0"), ("showVal", "1"), ("showCatName", "0"), ("showSerName", "0"),
                       ("showPercent", "0"), ("showBubbleSize", "0")):
            etree.SubElement(dl, qn("c:" + tag)).set("val", v)
        for tag in ("showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"):
            etree.SubElement(dls, qn("c:" + tag)).set("val", "0")
        anchor = next((ser.find(qn(t)) for t in ("c:trendline", "c:errBars", "c:cat", "c:val") if ser.find(qn(t)) is not None), None)
        if anchor is not None: anchor.addprevious(dls)
        else: ser.append(dls)
