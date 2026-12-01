"""Export a .pptx to PDF (same folder, same name).

Usage: python export_pdf.py DECK.pptx [--png DIR]

Order of attempts:
  1. Microsoft PowerPoint (Windows, via PowerShell COM) - exact rendering, Poppins font as installed.
  2. LibreOffice (`soffice --headless --convert-to pdf`) - any OS; fonts may be substituted.
--png DIR also writes one PNG per slide (PowerPoint only) for visual QA.
"""
import shutil, subprocess, sys
from pathlib import Path


def via_powerpoint(pptx: Path, png_dir: Path | None) -> bool:
    if sys.platform != "win32":
        return False
    final_pdf = pptx.with_suffix(".pdf")
    if len(str(pptx)) > 180 or len(str(final_pdf)) > 180:      # PowerPoint refuses paths over 255 chars
        import hashlib, shutil, tempfile
        tmp = Path(tempfile.gettempdir()) / f"rpt_{hashlib.md5(str(pptx).encode()).hexdigest()[:8]}.pptx"
        shutil.copy2(pptx, tmp)
        ok = via_powerpoint(tmp, png_dir)
        if ok:
            shutil.move(str(tmp.with_suffix(".pdf")), final_pdf)
        tmp.unlink(missing_ok=True)
        return ok
    pdf = final_pdf
    ps = f"""
$pp = New-Object -ComObject PowerPoint.Application
try {{
  $p = $pp.Presentations.Open('{pptx}', $true, $false, $false)
  $p.SaveAs('{pdf}', 32)
  {"" if not png_dir else f"New-Item -ItemType Directory -Force '{png_dir}' | Out-Null; $i=1; foreach($s in $p.Slides){{ $s.Export((Join-Path '{png_dir}' ('s'+$i+'.png')),'PNG',1600,900); $i++ }}"}
  $p.Close()
}} finally {{ $pp.Quit() }}
"""
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], capture_output=True, text=True)
    if r.returncode != 0 or not pdf.exists():
        print("PowerPoint export failed:", r.stderr.strip()[:400])
        return False
    return True


def via_libreoffice(pptx: Path) -> bool:
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        return False
    r = subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", str(pptx.parent), str(pptx)],
                       capture_output=True, text=True, timeout=600)
    return r.returncode == 0 and pptx.with_suffix(".pdf").exists()


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    deck = Path(sys.argv[1]).resolve()
    png = Path(sys.argv[sys.argv.index("--png") + 1]).resolve() if "--png" in sys.argv else None
    if via_powerpoint(deck, png) or via_libreoffice(deck):
        print("PDF:", deck.with_suffix(".pdf"))
    else:
        sys.exit("No PDF exporter found: install Microsoft PowerPoint (Windows) or LibreOffice, "
                 "or open the .pptx and use File > Save As > PDF.")
