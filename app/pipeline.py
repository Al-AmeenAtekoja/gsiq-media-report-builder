"""Report pipeline used by the Streamlit app (no Streamlit imports, so it can be tested on its own).

Wraps scripts/run_report.py: works out the flow from the data file, checks the template is one the
skill knows, writes the event config, runs the build, exports the PDF and zips the outputs.
"""
from __future__ import annotations

import json, os, re, shutil, subprocess, sys, zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

SKILL = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL / "scripts"
PY = sys.executable

FLOWS = {
    "audit": {"label": "Excel audit workbook + GSIQ client template (GSIQ / EFL / F1 …)",
              "data": (".xlsx",), "example": SKILL / "config.example.json"},
    "rb": {"label": "Report Builder JSON + Premier Padel, E1 Series or ATP 500 template",
           "data": (".json",), "example": SKILL / "config.padel.example.json"},
}
# template layouts the builders know; the Report Builder (JSON) flow has two
LAYOUTS = {
    "gsiq": {"flow": "audit", "label": "GSIQ Media Report master", "example": SKILL / "config.example.json", "made_for": ""},
    "padel": {"flow": "rb", "label": "Premier Padel report", "example": SKILL / "config.padel.example.json",
              "made_for": "Germany P2"},
    "e1": {"flow": "rb", "label": "E1 Series report", "example": SKILL / "config.e1.example.json", "made_for": "Luanda"},
    "atp": {"flow": "rb", "label": "ATP 500 report", "example": SKILL / "config.atp.example.json",
            "made_for": "Terra Wortmann Open"},
}


def detect_flow(data_name: str) -> str | None:
    ext = Path(data_name).suffix.lower()
    return next((k for k, f in FLOWS.items() if ext in f["data"]), None)


def check_template(flow: str, template: Path) -> tuple[bool, str]:
    ok, msg, _ = check(flow, template)
    return ok, msg


def check(flow: str, template: Path) -> tuple[bool, str, str | None]:
    """(ok, message, layout): ok if the template has the slides and shape ids one of this flow's builders fills."""
    from pptx import Presentation
    try:
        prs = Presentation(str(template))
    except Exception as e:  # not a pptx, or corrupt
        return False, f"Could not open the template: {e}", None
    slides = list(prs.slides)

    def ids(n):  # every shape id on slide n, including shapes inside groups
        if len(slides) < n:
            return set()
        out, stack = set(), list(slides[n - 1].shapes)
        while stack:
            s = stack.pop()
            out.add(s.shape_id)
            if s.shape_type == 6:
                stack += list(s.shapes)
        return out
    has_table = lambda n: len(slides) >= n and any(s.has_table for s in slides[n - 1].shapes)
    if flow == "audit":
        if len(slides) >= 16 and {151, 207, 43, 61} <= ids(4) and 17 in ids(6) and 26 in ids(14):
            return True, f"GSIQ media report template recognised ({len(slides)} slides).", "gsiq"
        return False, (f"This template's layout ({len(slides)} slides) isn't one the app can build from an Excel "
                       "workbook. It needs the 16-slide GSIQ Media Report master (GSIQ / EFL / F1 versions), not a "
                       "finished report. A new layout has to be added to the skill first: ask the reporting team."), None
    if flow == "rb":
        if len(slides) == 66 and {32, 43, 46, 56} <= ids(17) and has_table(51):
            return True, "Premier Padel template recognised (66 slides).", "padel"
        if len(slides) == 38 and {32, 33, 43, 46, 47, 48} <= ids(15) and has_table(26) and has_table(30) and has_table(34):
            return True, "E1 Series template recognised (38 slides).", "e1"
        if len(slides) == 50 and {9, 11, 12, 23, 39} <= ids(26) and has_table(22) and has_table(39):
            return True, "ATP 500 template recognised (50 slides).", "atp"
        if len(slides) in (66, 38, 50):
            kind = {66: "Premier Padel", 38: "E1 Series", 50: "ATP 500"}[len(slides)]
            return False, (f"This has {len(slides)} slides like the {kind} template, but its slides don't match it "
                           f"(it may be a finished report that has been edited). Use the original {kind} template."), None
        return False, (f"This template's layout ({len(slides)} slides) isn't one the app can build yet. For JSON data "
                       "the app knows the Premier Padel (66 slides), E1 Series (38 slides) and ATP 500 (50 slides) layouts. A new layout "
                       "has to be added to the skill first: ask the reporting team."), None
    return False, "Unknown flow.", None


# ---------------------------------------------------------------- template library
# A folder of approved templates with an index (library.json) so people pick one from a list instead of
# uploading it every time. Set GSIQ_TEMPLATE_DIR to use a shared folder; default is app/templates.
LIB = Path(os.environ.get("GSIQ_TEMPLATE_DIR") or Path(__file__).resolve().parent / "templates")


def _index_path() -> Path:
    return LIB / "library.json"


def _save_index(items: list[dict]) -> None:
    LIB.mkdir(parents=True, exist_ok=True)
    _index_path().write_text(json.dumps(items, indent=2, ensure_ascii=False), encoding="utf-8")


def load_library() -> list[dict]:
    """Entries {name, file, flow, layout, template_event_name?}. Templates copied into the folder by hand are
    checked once and added to the index; entries whose file has gone are dropped."""
    LIB.mkdir(parents=True, exist_ok=True)
    try:
        items = json.loads(_index_path().read_text(encoding="utf-8-sig"))
    except (FileNotFoundError, ValueError):
        items = []
    items = [i for i in items if (LIB / i["file"]).exists()]
    known = {i["file"] for i in items}
    changed = False
    for i in items:                                   # older entries: record their layout once
        if not i.get("layout"):
            i["layout"] = check(i["flow"], LIB / i["file"])[2] or ("gsiq" if i["flow"] == "audit" else "padel")
            changed = True
    for p in sorted(LIB.glob("*.pptx")):
        if p.name in known or p.name.startswith("~$"):
            continue
        for flow in FLOWS:
            ok, _, layout = check(flow, p)
            if ok:
                items.append({"name": p.stem, "file": p.name, "flow": flow, "layout": layout,
                              **({"template_event_name": LAYOUTS[layout]["made_for"]} if flow == "rb" else {})})
                changed = True
                break
    if changed or not _index_path().exists():
        _save_index(items)
    return sorted(items, key=lambda i: i["name"].lower())


def library_path(entry: dict) -> Path:
    return LIB / entry["file"]


def add_to_library(src: Path, name: str, flow: str, template_event_name: str = "", layout: str | None = None) -> dict:
    """Copy an uploaded (already checked) template into the library and index it under `name`."""
    name = name.strip() or src.stem
    items = load_library()
    if any(i["name"].lower() == name.lower() for i in items):
        raise ValueError(f'A template called "{name}" is already in the library.')
    fname = re.sub(r'[<>:"/\\|?*]', "", name).strip() + ".pptx"
    n = 2
    while (LIB / fname).exists():
        fname = re.sub(r'[<>:"/\\|?*]', "", name).strip() + f" ({n}).pptx"; n += 1
    shutil.copyfile(src, LIB / fname)
    entry = {"name": name, "file": fname, "flow": flow, "layout": layout or check(flow, src)[2]}
    if flow == "rb":
        entry["template_event_name"] = template_event_name.strip()
    _save_index([i for i in items] + [entry])
    return entry


LAYOUT_HINTS = {"e1": ("e1 series", "e1 world", "e1 "), "padel": ("padel",), "atp": ("atp",)}


def layout_hint(peek: dict) -> str | None:
    """Which JSON layout the data belongs to, from its tournament / client / title (e.g. 'E1 Series' -> e1)."""
    text = " ".join(str(peek.get(k, "")) for k in ("tour_name", "client", "title", "event_name")).lower() + " "
    return next((lay for lay, words in LAYOUT_HINTS.items() if any(w in text for w in words)), None)


def peek_data(flow: str, data: Path) -> dict:
    """Best-effort defaults for the form, read from the data file."""
    out = {}
    if flow == "rb":
        try:
            d = json.loads(data.read_text(encoding="utf-8-sig"))["Details"]
            ev = (d.get("Events") or [{}])[0].get("Name", "")
            ev = re.sub(r"_UPDATE$", "", ev.strip()).strip()             # export suffixes and "ATP - " style prefixes
            ev = re.sub(r"^(ATP|WTA)\s*-\s*", "", ev)
            ev = re.sub(r"\s*\((%s)\)$" % re.escape(d.get("City", "") or "~"), "", ev).strip()
            out = {"event_name": ev, "tour_name": d.get("Tournaments", ""), "client": d.get("Client", ""),
                   "title": d.get("Title", ""), "city": d.get("City", ""), "venue": ", ".join(
                x for x in (d.get("City"), d.get("DomesticMarket")) if x), "window": d.get("DateRange", ""),
                "currency_code": d.get("CurrencyCode", "USD"), "host_market": d.get("DomesticMarket", "")}
            yr = re.search(r"(20\d\d)", d.get("Title", "") or d.get("DateRange", ""))
            out["year"] = yr.group(1) if yr else ""
        except Exception:
            pass
    else:
        m = re.search(r"Report File[_ ]?(.+)$", data.stem, re.I)
        out = {"event_name": (m.group(1) if m else data.stem).replace("_", " ").strip().title()}
    return out


def build_config(flow: str, form: dict, override: dict | None = None, layout: str | None = None) -> dict:
    """Start from the layout's (or flow's) example config, drop event-specific mappings, apply the form, then any
    uploaded JSON."""
    example = LAYOUTS[layout]["example"] if layout in LAYOUTS else FLOWS[flow]["example"]
    cfg = json.loads(example.read_text(encoding="utf-8-sig"))
    if flow == "audit":
        cfg["sponsor_names"], cfg["short_names"] = {}, {}
    cfg.pop("images_dir", None)
    cfg["general_images"] = {}
    cfg.update({k: v for k, v in form.items() if v not in (None, "")})
    if override:
        cfg.update(override)
    return cfg


@dataclass
class Result:
    ok: bool
    out_dir: Path
    pptx: Path | None = None
    pdf: Path | None = None
    html_dir: Path | None = None
    data_json: Path | None = None
    zip_all: Path | None = None
    log: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    summary: dict = field(default_factory=dict)


def _stream(cmd: list, log: list[str], on_line: Callable[[str], None] | None) -> int:
    p = subprocess.Popen([str(c) for c in cmd], stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                         text=True, encoding="utf-8", errors="replace")
    for line in p.stdout:
        line = line.rstrip()
        log.append(line)
        if on_line:
            on_line(line)
    return p.wait()


def root_error(log: list[str]) -> tuple[str, str]:
    """(error line, traceback) of the step that actually failed: the first traceback in the log. The run_report
    traceback after it ("CalledProcessError ... returned non-zero exit status 1") only says that a step failed."""
    starts = [i for i, l in enumerate(log) if l.startswith("Traceback (most recent call last)")]
    if not starts:
        return (log[-1] if log else "", "\n".join(log[-40:]))
    end = starts[1] if len(starts) > 1 else len(log)
    block = log[starts[0]:end]
    err = next((l for l in reversed(block) if l and not l.startswith((" ", "\t")) and ":" in l), block[-1])
    return err, "\n".join(block)


def run(flow: str, data: Path, template: Path, cfg: dict, out_dir: Path, images_dir: Path | None = None,
        make_pdf: bool = True, on_line: Callable[[str], None] | None = None, layout: str | None = None) -> Result:
    out_dir.mkdir(parents=True, exist_ok=True)
    cfg_path = out_dir / "event-config.json"
    cfg_path.write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8")
    res = Result(ok=False, out_dir=out_dir)
    cmd = [PY, SCRIPTS / "run_report.py", "--data", data, "--template", template, "--config", cfg_path,
           "--out", out_dir, "--flow", flow, "--no-pdf"]
    if images_dir:
        cmd += ["--images", images_dir]
    if flow == "rb" and layout in ("padel", "e1"):
        cmd += ["--layout", layout]
    if _stream(cmd, res.log, on_line) != 0:
        res.warnings.append("The build failed. See the log for the error.")
        return res
    decks = sorted(out_dir.glob("*.pptx"), key=lambda p: p.stat().st_mtime)
    res.pptx = decks[-1] if decks else None
    res.html_dir = out_dir / "Interactive Report"
    res.data_json = out_dir / "report-data.json"
    if make_pdf and res.pptx:
        if _stream([PY, SCRIPTS / "export_pdf.py", res.pptx], res.log, on_line) == 0 and res.pptx.with_suffix(".pdf").exists():
            res.pdf = res.pptx.with_suffix(".pdf")
        else:
            res.warnings.append("PDF export failed: this machine needs Microsoft PowerPoint or LibreOffice. "
                                "The PowerPoint deck is ready; use File → Save As → PDF.")
    res.summary = summarise(flow, res)
    res.zip_all = _zip(out_dir)
    res.ok = res.pptx is not None
    return res


def summarise(flow: str, res: Result) -> dict:
    if not (res.data_json and res.data_json.exists()):
        return {}
    d = json.loads(res.data_json.read_text(encoding="utf-8"))
    k, sp = d["kpi"], d["sponsors"]
    s = {"sponsors": len(sp), "sponsor_total": d.get("sponsor_total", 0),
         "excluded": len(d.get("excluded_sponsors", [])),
         "notes": [f"{x['name']}: {x['note']}" for x in sp if x.get("note")]}
    if d.get("hookit"):                                 # tennis: social values from a Hookit export
        h = d["hookit"]
        s["hookit"] = {"source": h["source"], "matched": h["matched"], "sponsors": h["sponsors"],
                       "unmatched": h["unmatched"], "social_value": k.get("social_value", 0),
                       "combined_value": k.get("combined_value", 0)}
    if "press_upload" in d or "tvnews_upload" in d:     # tennis: press / TV news from the raw exports
        pick = lambda u, keys: {x: u[x] for x in keys} if u else None
        s.update(tennis_media=True,
                 press=pick(d.get("press_upload"), ("source", "articles", "outlets", "reach", "no_country")),
                 tvnews=pick(d.get("tvnews_upload"), ("source", "broadcasts", "broadcasters", "markets", "reach", "no_reach")))
    if flow == "rb":
        s.update(audience=k["audience"], coverage_hours=k["coverage_hours"], posts=k["social_posts"],
                 articles=k["articles"], top=[(x["name"], x["total_value"]) for x in sp[:5]])
    else:
        s.update(audience=k["audience"], coverage_hours=k["hours"], posts=None,
                 articles=d["press"]["articles"], top=[(x["name"], x["total_value"]) for x in sp[:5]])
    if res.pptx:
        from pptx import Presentation
        prs = Presentation(str(res.pptx))
        s["slides"] = len(prs.slides)
        s["empty_photos"] = sum(1 for sl in prs.slides for sh in sl.shapes
                                if sh.has_text_frame and sh.text_frame.text.startswith("Add ") and "image" in sh.text_frame.text)
    return s


def _zip(out_dir: Path) -> Path:
    z = out_dir.parent / f"{out_dir.name}.zip"
    with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in out_dir.rglob("*"):
            if not f.is_file() or f.name == "event-config.json" or "logos" in f.parts:
                continue
            zf.write(f, f.relative_to(out_dir))
    return z


def unpack_images(files: list[tuple[str, bytes]], dest: Path) -> Path | None:
    """Photos arrive as a zip and/or loose images; flatten them into one folder."""
    dest.mkdir(parents=True, exist_ok=True)
    n = 0
    for name, blob in files:
        if name.lower().endswith(".zip"):
            tmp = dest / "_upload.zip"
            tmp.write_bytes(blob)
            with zipfile.ZipFile(tmp) as zf:
                for m in zf.infolist():
                    base = Path(m.filename).name
                    if not m.is_dir() and base.lower().endswith((".jpg", ".jpeg", ".png")) and not base.startswith("._"):
                        (dest / base).write_bytes(zf.read(m)); n += 1
            tmp.unlink()
        elif name.lower().endswith((".jpg", ".jpeg", ".png")):
            (dest / Path(name).name).write_bytes(blob); n += 1
    return dest if n else None
