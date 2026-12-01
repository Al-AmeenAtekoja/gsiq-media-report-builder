"""One-command pipeline: event data + GSIQ template -> PPTX, PDF and interactive HTML report.

Two flows, picked from the data file (override with --flow):
  audit  : "Report File_<event>.xlsx" audit workbook   + a GSIQ Media Report Template (GSIQ / EFL / F1 ...)
  rb     : GSIQ Report Builder JSON export (*.json)      + a previous report used as template, either
           Premier Padel (66 slides, --layout padel), E1 Series (38 slides, --layout e1) or ATP 500
           (50 slides, --layout atp); worked out automatically

Usage:
  python run_report.py --data "Report File_event.xlsx" --template "GSIQ Media Report Template.pptx" \
                       --config config.json --out "reports/Event 2026"
  python run_report.py --data export.json --template "Padel Template.pptx" --config padel.json \
                       --out "reports/Milano P1 2026" [--images "Milano P1 Sample Images"]
  add --no-pdf to skip the PDF.

Outputs in --out:
  <...> Media Report.pptx / .pdf
  Interactive Report/index.html, app.js, data.js   (open index.html in any browser; works offline)
  report-data.json                                  (every aggregate, for checking or reuse)
"""
import argparse, shutil, subprocess, sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ASSETS = HERE.parent / "assets"


def run(cmd):
    print("»", " ".join(str(c) for c in cmd))
    subprocess.run([str(c) for c in cmd], check=True)


def theme_palette(template):
    """The template's theme colours (dk1, accent1-6), used to re-skin the interactive report to match the deck."""
    import re, zipfile
    with zipfile.ZipFile(template) as z:
        themes = sorted(n for n in z.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n))
        x = z.read(themes[0]).decode("utf-8") if themes else ""
    return dict(re.findall(r'<a:(accent\d|dk1)>\s*<a:(?:srgbClr val|sysClr[^>]*lastClr)="([0-9A-Fa-f]{6})"', x))


def skin(index_html, template):
    import re
    pal = theme_palette(template)
    if not all(f"accent{i}" in pal for i in range(1, 7)):
        return
    t = index_html.read_text(encoding="utf-8")
    for i in range(1, 7):
        t = re.sub(rf"--a{i}:#[0-9A-Fa-f]{{6}}", f"--a{i}:#{pal[f'accent{i}']}", t, count=1)
    if pal.get("dk1"):
        t = re.sub(r"--dk:#[0-9A-Fa-f]{6}", f"--dk:#{pal['dk1']}", t, count=1)
    r, g, b = (int(pal["accent3"][i:i + 2], 16) / 255 for i in (0, 2, 4))
    if 0.2126 * r + 0.7152 * g + 0.0722 * b > 0.6:      # light accent: dark text reads better than white
        t = re.sub(r"--on3:#[0-9A-Fa-f]{3,6}", f"--on3:#{pal.get('dk1', '1A1A1A')}", t, count=1)
    index_html.write_text(t, encoding="utf-8")


def rb_layout(template):
    """Which Report Builder layout a template is: 'padel' (66 slides), 'e1' (38-slide E1 Series) or 'atp' (50-slide ATP 500)."""
    from pptx import Presentation
    return {66: "padel", 38: "e1", 50: "atp"}.get(len(Presentation(str(template)).slides))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--data", "--workbook", dest="data", required=True, type=Path)
    ap.add_argument("--template", required=True, type=Path)
    ap.add_argument("--config", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--images", type=Path, help="rb flow: folder of '<Sponsor> - <Asset>.jpg' photos")
    ap.add_argument("--flow", choices=["audit", "rb"])
    ap.add_argument("--layout", choices=["padel", "e1", "atp"], help="rb flow: template layout (default: worked out from the template)")
    ap.add_argument("--social", type=Path, help="rb flow, tennis: Hookit social export (.xlsx) with AAV per sponsor")
    ap.add_argument("--press", type=Path, help="rb flow, tennis: raw Online Press export (.xlsx, Muck Rack 'Articles' sheet)")
    ap.add_argument("--tvnews", type=Path, help="rb flow, tennis: raw TV News export (.xlsx: Source, Market, Date, Broadcaster + HH Reach lookup)")
    ap.add_argument("--no-pdf", action="store_true")
    a = ap.parse_args()
    flow = a.flow or ("rb" if a.data.suffix.lower() == ".json" else "audit")
    out = a.out
    out.mkdir(parents=True, exist_ok=True)
    py = sys.executable
    before = {p.name for p in out.glob("*.pptx")}

    if flow == "audit":
        run([py, HERE / "extract.py", a.data, a.config, out])
        run([py, HERE / "build_pptx.py", a.template, a.config, out])
        shell = ASSETS / "html"
    else:
        layout = a.layout or rb_layout(a.template)
        builder = {"padel": HERE / "padel" / "build_padel_pptx.py", "e1": HERE / "e1" / "build_e1_pptx.py",
                   "atp": HERE / "atp" / "build_atp_pptx.py"}.get(layout)
        if not builder:
            sys.exit(f"Template not recognised as a Premier Padel (66-slide), E1 Series (38-slide) or ATP 500 (50-slide) report: {a.template}")
        print(f"rb flow, {layout} layout")
        cfg_path = a.config
        if layout == "atp" or a.social or a.press or a.tvnews:   # uploads (tennis) merged into the event config
            import json
            cfg = json.loads(a.config.read_text(encoding="utf-8-sig"))
            cfg["layout"] = layout
            for key, f in (("social_file", a.social), ("press_file", a.press), ("tvnews_file", a.tvnews)):
                if f: cfg[key] = str(f.resolve())
            cfg_path = out / "_config_with_uploads.json"
            cfg_path.write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8")
        run([py, HERE / "extract_rb_json.py", a.data, cfg_path, out])
        run([py, builder, a.template, cfg_path, out] + ([a.images] if a.images else []))
        shell = ASSETS / "html-rb"

    html = out / "Interactive Report"
    html.mkdir(exist_ok=True)
    for f in ("index.html", "app.js"):
        shutil.copy2(shell / f, html / f)
    if flow == "rb":
        skin(html / "index.html", a.template)          # colours follow the template (Padel, E1, ...)
    shutil.move(str(out / "html" / "data.js"), html / "data.js")
    shutil.rmtree(out / "html", ignore_errors=True)
    shutil.move(str(out / "data.json"), out / "report-data.json")

    decks = sorted(out.glob("*.pptx"), key=lambda p: p.stat().st_mtime)
    pptx = decks[-1]
    if not a.no_pdf:
        run([py, HERE / "export_pdf.py", pptx])
    print(f"\nDone ({flow} flow): {out.resolve()}\n  deck: {pptx.name}")


if __name__ == "__main__":
    main()
