"""GSIQ Media Report Builder: internal Streamlit app for the known templates.

Run:  streamlit run app/streamlit_app.py
Upload the data file, the template and (optionally) photos, check the event details, and download the
PowerPoint, PDF and interactive HTML report.
"""
import json, re, sys, tempfile, time
from pathlib import Path

import streamlit as st

import importlib.util

# Load pipeline.py from this folder on every run. A plain `import pipeline` stays cached for the life of the
# server, so after an update the page could call functions the old copy doesn't have.
_spec = importlib.util.spec_from_file_location("gsiq_pipeline", Path(__file__).resolve().parent / "pipeline.py")
pl = importlib.util.module_from_spec(_spec)
sys.modules["gsiq_pipeline"] = pl  # dataclasses look the module up here while it loads
_spec.loader.exec_module(pl)

st.set_page_config(page_title="GSIQ Media Report Builder", page_icon="📊", layout="wide")

ACCENT = "#68003B"
st.markdown(f"""<style>
.block-container{{padding-top:2rem;max-width:1200px}}
h1{{color:#2A2E4B}} .stButton>button[kind=primary]{{background:{ACCENT};border-color:{ACCENT}}}
.kpi{{background:{ACCENT};color:#fff;border-radius:6px;padding:12px 14px}}
.kpi b{{display:block;font-size:24px}} .kpi span{{font-size:12px;opacity:.9}}
</style>""", unsafe_allow_html=True)

WORK = Path(tempfile.gettempdir()) / "gsiq_report_builder"
WORK.mkdir(exist_ok=True)
ss = st.session_state
ss.setdefault("run_id", None)
ss.setdefault("result", None)


def fm(v):
    v = float(v or 0)
    return f"{v/1e6:.2f}m" if v >= 1e6 else f"{v/1e3:.1f}k" if v >= 1e3 else f"{v:,.0f}"


def save_upload(up, folder: Path) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    p = folder / Path(up.name).name
    p.write_bytes(up.getbuffer())
    return p


# ---------------------------------------------------------------- header + sidebar
st.title("GSIQ Media Report Builder")
st.caption("Upload an event's data and photos, pick its template, and get the PowerPoint deck, PDF and interactive HTML report.")

with st.sidebar:
    st.subheader("Supported inputs")
    for k, f in pl.FLOWS.items():
        st.markdown(f"**{'Excel' if k == 'audit' else 'JSON'}** – {f['label']}")
    st.divider()
    st.markdown("**Rules applied automatically**")
    st.markdown("- Sponsors with no broadcast exposure are left out of every output\n"
                "- Every reported sponsor gets its own slide\n"
                "- Missing photos stay as blank, labelled frames\n"
                "- Totals are reconciled against the source data")
    st.divider()
    st.caption("Templates come from the shared library. A new template of a known kind can be uploaded and saved "
               "to the library from the page. An entirely new layout or data format needs adding to the skill first: "
               "ask the reporting team.")

# ---------------------------------------------------------------- 1. inputs
st.header("1 · Data, template and photos")
c1, c2 = st.columns(2)
data_up = c1.file_uploader("Data file", type=["xlsx", "json"], help="Report File_<event>.xlsx or a Report Builder JSON export")
img_up = c2.file_uploader("Photos (optional)", type=["zip", "jpg", "jpeg", "png"], accept_multiple_files=True,
                          help='A zip or images named "<Sponsor> - <Asset>.jpg"')

if not data_up:
    st.info("Add a data file to continue.")
    st.stop()

flow = pl.detect_flow(data_up.name)
if not flow:
    st.error("Unsupported data file. Use an .xlsx audit workbook or a Report Builder .json export.")
    st.stop()
st.markdown(f"**Detected:** {pl.FLOWS[flow]['label']}")

# stage the data file and photos once per combination of files
key = f"{data_up.name}:{data_up.size}|" + ",".join(f"{f.name}:{f.size}" for f in img_up or [])
if ss.get("upload_key") != key:
    run_dir = WORK / time.strftime("%Y%m%d-%H%M%S")
    ss.update(upload_key=key, run_dir=str(run_dir), result=None, tpl_up_key=None,
              data_path=str(save_upload(data_up, run_dir / "in")))
    imgs = pl.unpack_images([(f.name, f.getvalue()) for f in img_up or []], run_dir / "in" / "photos") if img_up else None
    ss["img_dir"] = str(imgs) if imgs else None
    ss["peek"] = pl.peek_data(flow, Path(ss["data_path"]))
    ss["pick_default_tpl"] = True                       # new data: preselect the template that matches it

run_dir, data_path = Path(ss["run_dir"]), Path(ss["data_path"])
img_dir = Path(ss["img_dir"]) if ss.get("img_dir") else None

# template: pick from the library, or upload a new one
NEW = "➕ Upload a new template…"
library = [e for e in pl.load_library() if e["flow"] == flow]
names = [e["name"] for e in library]
hint = pl.layout_hint(ss["peek"]) if flow == "rb" else None
matching = [e["name"] for e in library if e.get("layout") == hint] if hint else []
if "pending_tpl" in ss:  # set after adding a template to the library, before the selectbox exists
    ss["tpl_choice"] = ss.pop("pending_tpl")
elif ss.pop("pick_default_tpl", False) or ss.get("tpl_choice") not in names + [NEW]:
    ss["tpl_choice"] = (matching or names or [NEW])[0]
choice = st.selectbox("Template", names + [NEW], key="tpl_choice",
                      help="Templates in the shared library. Choose the last option to use a template that isn't listed yet.")

tpl_entry = None
if choice != NEW:
    tpl_entry = next(e for e in library if e["name"] == choice)
    tpl_path = pl.library_path(tpl_entry)
    tpl_ok, layout = True, tpl_entry.get("layout")
    kind = pl.LAYOUTS.get(layout, {}).get("label", "")
    st.success(f"Using **{choice}** from the template library" + (f" ({kind} layout)." if kind else "."))
else:
    if not library:
        st.caption("No templates of this kind are in the library yet. Upload one; you can then save it for next time.")
    tpl_up = st.file_uploader("New template (.pptx)", type=["pptx"],
                              help="A GSIQ-style master template (Excel data), or a Premier Padel or E1 Series "
                                   "report (JSON data)")
    if not tpl_up:
        st.info("Upload the template to continue.")
        st.stop()
    up_key = f"{tpl_up.name}:{tpl_up.size}"
    if ss.get("tpl_up_key") != up_key:
        p = save_upload(tpl_up, run_dir / "in" / "template")
        ok, msg, lay = pl.check(flow, p)
        ss.update(tpl_up_key=up_key, tpl_path=str(p), tpl_ok=ok, tpl_msg=msg, tpl_layout=lay)
    tpl_path, tpl_ok, layout = Path(ss["tpl_path"]), ss["tpl_ok"], ss.get("tpl_layout")
    (st.success if tpl_ok else st.error)(ss["tpl_msg"])
    if tpl_ok:
        with st.expander("Save this template to the library so it's in the list next time", expanded=True):
            with st.form("save_tpl"):
                a, b = st.columns(2)
                new_name = a.text_input("Template name", Path(tpl_up.name).stem,
                                        help="How it appears in the list, e.g. 'Premier Padel 2026' or 'EFL Media Report'")
                made_for = b.text_input("Event the template was made for", pl.LAYOUTS.get(layout, {}).get("made_for", ""),
                                        help="This name is replaced throughout the template, e.g. Germany P2 or Jeddah") \
                    if flow == "rb" else ""
                if st.form_submit_button("Add to template library"):
                    try:
                        e = pl.add_to_library(tpl_path, new_name, flow, made_for, layout)
                        ss["pending_tpl"] = e["name"]
                        st.rerun()
                    except ValueError as err:
                        st.error(str(err))

if tpl_ok and hint and layout and layout != hint:
    st.warning(f"This data looks like {pl.LAYOUTS[hint]['label'].replace(' report', '')} data, but the template is "
               f"a{'n' if pl.LAYOUTS[layout]['label'][0] in 'AEIOU' else ''} {pl.LAYOUTS[layout]['label']}. "
               "Check you picked the right template.")
if img_up:
    n = len(list(img_dir.iterdir())) if img_dir else 0
    (st.success if n else st.warning)(f"{n} photos ready." if n else "No .jpg/.png photos found in the upload.")
if not tpl_ok:
    st.stop()

# ---------------------------------------------------------------- 2. event details
st.header("2 · Event details")
pk = ss["peek"]
with st.form("details"):
    a, b, c = st.columns(3)
    event_name = a.text_input("Event name", pk.get("event_name", ""), help="e.g. Milano P1, LIV Golf Virginia")
    year = b.text_input("Year", pk.get("year", time.strftime("%Y")))
    currency = c.text_input("Currency symbol", "$")
    a, b = st.columns(2)
    venue = a.text_input("Venue / location", pk.get("venue", ""))
    dates = b.text_input("Event dates", "", help="Shown on the title slide, e.g. 12th October – 18th October",
                         placeholder=f"Monitoring window in data: {pk['window']}" if pk.get("window") else "")
    made_for_default = (tpl_entry or {}).get("template_event_name") or pl.LAYOUTS.get(layout, {}).get("made_for", "")
    if flow == "rb" and layout == "e1":
        a, b = st.columns(2)
        city = a.text_input("Race city", pk.get("city", ""), help="Shown as '<city> Grand Prix' / '<city> GP'")
        old_event = b.text_input("Race the template was made for", made_for_default or "Luanda",
                                 help="This city is replaced throughout the template (not in the season tables)")
        st.caption("Race dates left blank are taken as the peak broadcast day and the day before. This race is added "
                   "to the season summary table (or updated if it's already there). Value comparisons with the "
                   "season average need an Advanced override (\"season_averages\").")
    elif flow == "rb" and layout == "atp":
        a, b, c = st.columns(3)
        city = a.text_input("City", pk.get("city", ""))
        venue_name = b.text_input("Venue (title slide, optional)", "", help="e.g. Ariake Coliseum")
        short = c.text_input("Short name (footer)", "", help="Defaults to the city when the event name is long")
        a, b = st.columns(2)
        old_event = a.text_input("Event the template was made for", made_for_default or "Terra Wortmann Open",
                                 help="This name is replaced throughout the template")
        prev_up = b.file_uploader("Previous edition's Report Builder JSON (optional)", type=["json"],
                                  help="Fills every year-on-year figure; without it they show N/A")
        social_up = st.file_uploader("Hookit social data (.xlsx, optional)", type=["xlsx"],
                                     help="Social value per sponsor = Hookit AAV; total = JSON sponsor value + AAV. "
                                          "Its posts also fill the social media slides.")
        a, b = st.columns(2)
        press_up = a.file_uploader("Online press data (.xlsx, optional)", type=["xlsx"],
                                   help="Raw Muck Rack export (the 'Articles' sheet: URL, Media Outlet, DATE, final reach, "
                                        "Media Outlet Country). Fills the online press slides; without it they are left out.")
        tv_up = b.file_uploader("TV News data (.xlsx, optional)", type=["xlsx"],
                                help="Raw TV news rows (Source, Market, Date, Broadcaster) with the Market / Broadcaster / "
                                     "HH Reach lookup. Fills the TV news slides; without it they are left out.")
    elif flow == "rb":
        a, b, c = st.columns(3)
        tour = a.text_input("Tour / series name", "Qatar Airways Premier Padel Tour")
        old_event = b.text_input("Event the template was made for", made_for_default or "Germany P2",
                                 help="This name is replaced throughout the template")
        comp_days = c.number_input("Competition days", 1, 21, 7)
        min_value = st.number_input("Minimum sponsor value for a partner slide ($)", 0, 10_000_000, 0, step=10_000,
                                    help="0 = every reported sponsor gets a slide")
    else:
        a, b = st.columns(2)
        host = a.text_input("Host market", pk.get("host_market", "United States"))
        title = b.text_input("Report title", f"{event_name} {year}".strip())
        contact = st.text_input("Contact lines (comma separated)", "GSIQ Media Analytics, Media Evaluation Report, GSIQ.com")
    a, b = st.columns(2)
    excl = a.checkbox("Leave out sponsors with no broadcast exposure", True)
    make_pdf = b.checkbox("Export PDF", True)
    adv = st.file_uploader("Advanced: config overrides (.json, optional)", type=["json"],
                           help="E.g. sponsor_names / short_names mappings or general_images")
    go = st.form_submit_button("Generate report", type="primary", use_container_width=True)

if go:
    if not event_name.strip():
        st.error("Enter the event name.")
        st.stop()
    form = {"event_name": event_name.strip(), "year": year, "currency_symbol": currency, "venue": venue,
            "dates": dates, "exclude_zero_exposure": excl}
    if flow == "rb" and layout == "e1":
        form.update(city=city.strip(), template_event_name=old_event.strip())
    elif flow == "rb" and layout == "atp":
        form.update(city=city.strip(), venue_name=venue_name.strip(), short_name=short.strip(),
                    template_event_name=old_event.strip())
        if prev_up:
            form["previous_data"] = str(save_upload(prev_up, run_dir / "in" / "previous"))
        if social_up:
            form["social_file"] = str(save_upload(social_up, run_dir / "in" / "social"))
        if press_up:
            form["press_file"] = str(save_upload(press_up, run_dir / "in" / "press"))
        if tv_up:
            form["tvnews_file"] = str(save_upload(tv_up, run_dir / "in" / "tvnews"))
    elif flow == "rb":
        form.update(report_title=f"{tour} {year}".strip(), tour_name=tour, template_event_name=old_event,
                    event_tag=f"{tour.upper()} – {event_name.strip().upper()}", competition_days=int(comp_days),
                    partner_slide_min_value=float(min_value), host_market=pk.get("host_market", ""))
    else:
        form.update(report_title=title, host_market=host,
                    contact=[x.strip() for x in contact.split(",") if x.strip()][:3])
    override = json.loads(adv.getvalue().decode("utf-8-sig")) if adv else None
    cfg = pl.build_config(flow, form, override, layout)
    out_dir = run_dir / re.sub(r"[^\w .-]", "", f"{event_name} {year}").strip()

    with st.status("Building the report… (a few minutes; the PDF export is the slowest step)", expanded=True) as status:
        box = st.empty()
        lines = []

        def show(line):
            lines.append(line)
            box.code("\n".join(lines[-14:]), language=None)

        res = pl.run(flow, data_path, tpl_path, cfg, out_dir, img_dir, make_pdf, show, layout=layout)
        status.update(label="Report ready" if res.ok else "Build failed", state="complete" if res.ok else "error",
                      expanded=not res.ok)
    ss["result"] = res

# ---------------------------------------------------------------- 3. results
res = ss.get("result")
if res:
    st.header("3 · Download")
    if not res.ok:
        err, tb = pl.root_error(res.log)
        st.error(f"The report could not be built: {err}")
        st.caption("The step that failed (send this when reporting the problem):")
        st.code(tb)
        with st.expander("Full log"):
            st.code("\n".join(res.log[-300:]))
        st.stop()
    for w in res.warnings:
        st.warning(w)
    s = res.summary
    tiles = [(fm(s.get("audience")), "Broadcast audience"), (f"{s.get('coverage_hours', 0):,.0f} hrs", "Coverage"),
             (f"{s.get('articles', 0):,.0f}", "Online articles"),
             (f"{currency}{fm(s.get('sponsor_total'))}", f"Sponsor value ({s.get('sponsors', 0)} sponsors)"),
             (str(s.get("slides", "–")), "Slides")]
    for col, (v, k) in zip(st.columns(len(tiles)), tiles):
        col.markdown(f'<div class="kpi"><b>{v}</b><span>{k}</span></div>', unsafe_allow_html=True)
    st.write("")
    info = []
    hk = s.get("hookit")
    if hk:
        info.append(f"Social value from Hookit ({hk['source']}): {currency}{fm(hk['social_value'])} (all AAV), so broadcast + "
                    f"social = {currency}{fm(hk['combined_value'])}. Sponsor-level social values matched for "
                    f"{hk['matched']} of {hk['sponsors']} sponsors.")
        if hk["unmatched"]:
            st.warning("No Hookit row for: " + ", ".join(hk["unmatched"]) + ". Their social value is 0. If Hookit uses "
                       "another name, add it under Advanced as {\"social_aliases\": {\"<Hookit name>\": \"<JSON name>\"}}.")
    if s.get("tennis_media"):                           # tennis: press / TV news from the raw exports
        pr, tv = s.get("press"), s.get("tvnews")
        if pr:
            info.append(f"Online press ({pr['source']}): {pr['articles']:,} articles from {pr['outlets']:,} outlets, potential "
                        f"reach {fm(pr['reach'])} (sum of each outlet's average final reach)."
                        + (f" {pr['no_country']:,} articles with no country are counted in the total but left out of the "
                           f"country chart." if pr["no_country"] else ""))
        else:
            info.append("No online press file uploaded, so the online press slide was left out.")
        if tv:
            info.append(f"TV News ({tv['source']}): {tv['broadcasts']:,} broadcasts on {tv['broadcasters']} broadcasters in "
                        f"{tv['markets']} markets, potential household reach {fm(tv['reach'])} (each broadcaster counted once).")
            if tv["no_reach"]:
                st.warning(f"{len(tv['no_reach'])} broadcaster(s) have no HH Reach in the lookup, so they add no reach: "
                           + ", ".join(tv["no_reach"][:25]) + (" …" if len(tv["no_reach"]) > 25 else ""))
        else:
            info.append("No TV News file uploaded, so the TV news slide was left out.")
    if s.get("excluded"):
        info.append(f"{s['excluded']} sponsor(s) with no broadcast exposure were left out.")
    if s.get("empty_photos"):
        info.append(f"{s['empty_photos']} photo frame(s) are blank and ready to fill in PowerPoint.")
    info += s.get("notes", [])
    for i in info:
        st.info(i)

    d1, d2, d3, d4 = st.columns(4)
    d1.download_button("PowerPoint (.pptx)", res.pptx.read_bytes(), res.pptx.name, use_container_width=True, type="primary")
    if res.pdf:
        d2.download_button("PDF", res.pdf.read_bytes(), res.pdf.name, use_container_width=True)
    else:
        d2.button("PDF unavailable", disabled=True, use_container_width=True)
    import io, zipfile
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in res.html_dir.iterdir():
            zf.write(f, f"Interactive Report/{f.name}")
    d3.download_button("Interactive report (.zip)", buf.getvalue(), f"{res.out_dir.name} Interactive Report.zip",
                       use_container_width=True)
    d4.download_button("Everything (.zip)", res.zip_all.read_bytes(), res.zip_all.name, use_container_width=True)

    with st.expander("Top sponsors"):
        st.table([{"Sponsor": n, "Sponsor value": f"{currency}{fm(v)}"} for n, v in s.get("top", [])])
    with st.expander("Build log"):
        st.code("\n".join(res.log[-200:]))
    st.caption("Before sending: read the commentary and key findings, check the event dates and contact names, "
               "and fill any blank photo frames.")
