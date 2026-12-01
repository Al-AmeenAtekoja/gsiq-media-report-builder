# GSIQ Media Report Builder (v2): setup

Builds a GSIQ media evaluation report (PPTX + PDF + interactive HTML) from either:
- an **Excel audit workbook** (`Report File_<event>.xlsx`) + a GSIQ client template, or
- a **Report Builder JSON export** + a previous **Premier Padel**, **E1 Series** or **ATP 500** report as the template (with optional photo folder).

`SKILL.md` holds the instructions an AI assistant follows; `scripts/` does the work.

```
gsiq-media-report-builder/
├── SKILL.md                       instructions (the "skill")
├── README.md                      this file
├── config.example.json            audit flow settings (LIV Golf Virginia 2026 example)
├── config.padel.example.json      rb flow settings, Padel layout (Premier Padel Milano P1 2026 example)
├── config.e1.example.json         rb flow settings, E1 Series layout
├── config.atp.example.json        rb flow settings, ATP 500 layout
├── scripts/
│   ├── run_report.py              one-command pipeline (detects .xlsx vs .json)
│   ├── extract.py                 audit workbook   -> report-data.json / data.js
│   ├── extract_rb_json.py         Report Builder JSON -> report-data.json / data.js / logos
│   ├── build_pptx.py              GSIQ template    -> filled .pptx
│   ├── padel/build_padel_pptx.py  Padel report     -> refilled .pptx (+ photos)
│   ├── e1/build_e1_pptx.py        E1 Series report -> refilled .pptx (+ photos)
│   ├── atp/build_atp_pptx.py      ATP 500 report   -> refilled .pptx (+ photos, optional previous year)
│   ├── pptx_helpers.py            shared python-pptx helpers
│   └── export_pdf.py              .pptx -> .pdf (PowerPoint or LibreOffice) [+ PNGs for QA]
├── requirements.txt               Python packages (app and scripts)
├── packages.txt                   system packages for Streamlit Cloud (LibreOffice, for PDF export)
├── app/                           internal Streamlit app (streamlit_app.py, pipeline.py)
│   └── templates/                 template library for the app's dropdown (library.json + .pptx masters)
├── assets/html/                   interactive report shell, audit flow
├── assets/html-rb/                interactive report shell, rb flow
└── reference/                     data formats, template shape maps, colour rules
```

Templates are **not** bundled because the Padel report alone is 66 MB. Keep them in a shared folder and pass `--template`.

## 0. Internal app (Streamlit): upload, build, download

For the templates the skill already knows: GSIQ / EFL / F1 master templates with an Excel audit workbook, and Premier Padel, E1 Series or ATP 500 reports with a Report Builder JSON.

```bash
pip install -r requirements.txt
streamlit run app/streamlit_app.py      # opens http://localhost:8501
```

**Streamlit Community Cloud:** push this folder to a (private) GitHub repo, create an app with main file path `app/streamlit_app.py`. `requirements.txt` installs the Python packages and `packages.txt` installs LibreOffice, which makes the PDF (PowerPoint isn't available there; fonts such as Poppins may be substituted in the PDF). Templates must be committed under `app/templates/`; ones added through the app on the cloud are lost when it restarts.

1. Upload the data file and (optionally) photos as a zip or loose `"<Sponsor> - <Asset>.jpg"` files.
2. Pick the template from the **Template** list. It shows the library templates that match the data (Excel → GSIQ / EFL / F1, JSON → Premier Padel, E1 Series or ATP 500). For JSON data it preselects the template of the data's series (E1, Padel or ATP) and warns if you pick one that doesn't match.
3. For a template that isn't listed, choose **➕ Upload a new template…** and upload it. The app checks that its layout is one it can build (16-slide GSIQ master, 66-slide Padel report, 38-slide E1 Series report (Luanda 2026 v2) or 50-slide ATP 500 report) and rejects anything else with a clear message. Then **Add to template library** saves it under a name, so it's in the list next time. For a JSON template, also give the event it was made for (that name is replaced throughout). An entirely new layout must be added to the skill first (see `SKILL.md` → Adapting).
4. Check the event details. They're prefilled from the data where possible; the event dates have to be typed.
5. For an ATP (tennis) template the event details also offer an optional **Hookit social data (.xlsx)** upload: each sponsor's social value is its Hookit AAV and its total is JSON sponsor value + AAV. Sponsors with no Hookit row are listed after the build.
   It also offers optional **Online press data** and **TV News data** (.xlsx) uploads: for tennis templates these raw exports fill the online press and TV news slides (potential reach = sum of each outlet's average final reach; household reach = HH Reach of each broadcaster that aired, counted once). Without a file that slide is left out.
6. Click **Generate report**. A Padel report takes about 30–60 seconds, and the PDF export is the slowest step.
7. Download the PowerPoint, the PDF, the interactive report (zip) or everything (zip).

The same rules apply as in `SKILL.md`: no-exposure sponsors are excluded, every sponsor gets a slide, and missing photos stay as blank frames. An optional JSON upload under "Advanced" overrides any config value (for example `sponsor_names`, `short_names`, `general_images`).

**Template library**
- Templates live in `app/templates/` with an index, `library.json` (name, file, flow and, for Padel, the event the template was made for). To use a shared folder instead, set the environment variable `GSIQ_TEMPLATE_DIR` to it before starting the app.
- A `.pptx` copied into the folder by hand is checked and added to the list automatically, named after its file. To rename it or remove it, edit `library.json` or delete the file.
- The skill zip doesn't include the templates (the Padel one is 66 MB). On a new machine, upload each master once through the app, or copy them into the folder.

**Hosting it for the team**
- Run it on a Windows machine with Microsoft PowerPoint for an exact PDF. On other servers, install LibreOffice and the **Poppins** font; without either, the app still produces the deck and warns that the PDF is missing.
- Run `streamlit` from the `app/` folder so `.streamlit/config.toml` is used (1 GB upload limit, GSIQ theme).
- Put it behind company sign-in (for example a reverse proxy with SSO). Uploads are written to the server's temp folder (`gsiq_report_builder/`); clear it periodically.
- `app/pipeline.py` holds all the logic without Streamlit, so it can also be called from scripts or a future API.

## 1. Run it yourself (no AI needed)

```bash
pip install -r requirements.txt
python scripts/run_report.py --data "<data .xlsx or .json>" --template "<template.pptx>" \
  --config my-event.json --out "out/My Event" [--images "<photo folder>"]
```

## 2. Claude Code / Claude desktop (Code tab)

Copy the folder to `~/.claude/skills/gsiq-media-report-builder/` (or `.claude/skills/` in a project), then ask, for example:
*"Build the media report for this JSON using the Padel template and the photos in this folder."*

## 3. Claude.ai (Skills)

Zip the folder (or use `gsiq-media-report-builder.zip`) and upload it under **Settings → Capabilities → Skills**, with code execution on. Attach the data file, template and photos (zipped) in the chat.

## 4. ChatGPT (Custom GPT)

1. Create a GPT and turn on **Code Interpreter & Data Analysis**.
2. **Instructions:** paste the body of `SKILL.md` (below the `---` block) and add:
   *"The scripts are in your knowledge files. Copy them to /mnt/data keeping the folder layout (scripts/, scripts/padel/, scripts/e1/, scripts/atp/, assets/html/, assets/html-rb/) and run run_report.py with python. PowerPoint is not available: for the PDF try `soffice`; if it is missing, return the PPTX and ask the user to Save As PDF."*
3. **Knowledge:** upload every file in `scripts/`, `scripts/padel/`, `scripts/e1/`, `scripts/atp/`, `assets/html/`, `assets/html-rb/`, the four config examples and `reference/*.md`.
4. Users attach the data file, template and a zip of photos. The GPT returns the PPTX, the PDF (if possible) and a zip of `Interactive Report/`.

Note: ChatGPT's sandbox has neither PowerPoint nor the Poppins font, so check the PDF there.
