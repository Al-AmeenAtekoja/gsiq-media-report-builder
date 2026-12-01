---
name: gsiq-media-report-builder
description: Build a GSIQ event media evaluation report (PowerPoint deck, PDF and an interactive offline HTML/JS report) from either a GSIQ "Report File" Excel audit workbook or a GSIQ Report Builder JSON export, filled into a GSIQ client template (GSIQ, EFL, F1, or a previous Premier Padel, E1 Series or ATP 500 report). Use when someone asks for a media report, post-event report, broadcast/sponsor evaluation, partner valuation or "report like the last one" for a sports event.
---

# GSIQ Media Report Builder

Turns one event's data into three matching deliverables. Every number in all three comes from one `report-data.json`, so they always agree.

| Output | What it is |
|---|---|
| `<…> Media Report.pptx` | The client's template, refilled. Master, fonts and colours are kept and charts stay editable |
| `<…> Media Report.pdf` | Exported from the deck, so it matches it exactly |
| `Interactive Report/index.html` + `app.js` + `data.js` | Offline, interactive report (filters, sortable tables, search, partner drill-down) |
| `report-data.json` | Every aggregate used, so numbers can be checked |

## Two flows (picked automatically from the data file)

| Flow | Data | Template | Builder |
|---|---|---|---|
| **audit** | `Report File_<event>.xlsx` (AUDIT DATA, PRESS AUDIT, TV NEWS, EXPOSURE, per-sponsor tabs) | A GSIQ Media Report Template (GSIQ / EFL / F1 Abu Dhabi …), 16 sample slides | `extract.py` → `build_pptx.py` |
| **rb** | GSIQ Report Builder JSON export (`Details`, `MediaSummary`, `MediaTabs`, `SponsorTabs` …) | A previous report used as the template: **Premier Padel** (66 slides) or **E1 Series** (38 slides, the Luanda 2026 v2 report) or **ATP 500** (50 slides, Terra Wortmann Open 2026). The layout is worked out from the template (`--layout padel|e1|atp` to force it) | `extract_rb_json.py` → `padel/build_padel_pptx.py`, `e1/build_e1_pptx.py` or `atp/build_atp_pptx.py` |

## Inputs to collect (ask if missing)

1. **Data file**: the `.xlsx` workbook or the `.json` export.
2. **Template `.pptx`**: which client colourway or previous report to use.
3. **Photos (rb flow, optional)**: a folder of `"<Sponsor> - <Asset>.jpg"` images. They fill each partner slide's four asset photos and the title and broadcast photos.
4. **Config**: copy `config.example.json` (audit), `config.padel.example.json` (rb, Padel), `config.e1.example.json` (rb, E1) or `config.atp.example.json` (rb, ATP) and set:
   - **Both flows:** `exclude_zero_exposure` (default true, see Sponsor rules), `event_name`, `report_title`, `venue`, `dates`, `currency_symbol`, `sponsor_names` (raw → display), `short_names` (long → chart label)
   - **audit:** `host_market`, `contact`
   - **rb, Padel:** `year`, `event_tag` (footer), `tour_name`, `partner_slide_min_value` (default 0 = every reported sponsor gets a slide), `competition_days` (default 7), `images_dir`, `general_images` (`title`, `broadcast_markets`, `broadcasters`), `template_event_tags` (old event names to replace)
   - **rb, E1:** `city` (default: JSON `City`), `year`, `template_event_name` (the template's race, "Luanda"), `template_year`, `template_report_date`, `event_dates` (`["YYYY-MM-DD", "YYYY-MM-DD"]`; default = peak broadcast day and the day before), `value_excluded_assets` (default Postcard View, Verbal Mention), `season_averages` (`total_value`, `broadcast_value`, `social_value`, `press_value`, `news_value`; only then are the slide-4 value comparisons shown), `partner_values_min` (default 100), `core_days` (default 9), `channel_type_names`, `contact`, `report_date`, `images_dir`, `general_images` (`title`, `summary`, `markets`, `broadcasters`, `assets`)
   - **rb, ATP:** `event_name` (default: export name without "ATP - ", "_UPDATE" and "(City)"), `short_name` (footer), `city`, `venue_name`, `host_market`, `month`, `template_event_name` ("Terra Wortmann Open"), `template_month`, `previous_data`, `previous_totals`, `previous_source`, `platform_networks` (default Tennis TV, Watch & Bet), `domestic_networks`, `short_names`, `contact`, `images_dir`, `general_images` (`title`, `logo`), `social_file` (Hookit export), `social_aliases`, `press_file` (raw Online Press export), `tvnews_file` (raw TV News export)
5. **Ask before assuming:** the template; event dates if the data only gives a monitoring window; who receives the report; and what to do with sections that have no data (for example Social in the audit flow).

## Run it

Python 3.10+ with `pandas openpyxl python-pptx lxml pillow`. The PDF needs Microsoft PowerPoint (Windows) or LibreOffice.

```bash
pip install pandas openpyxl python-pptx lxml pillow
# audit flow
python scripts/run_report.py --data "Report File_virginia.xlsx" --template "GSIQ Media Report Template.pptx" \
  --config config.json --out "reports/LIV Golf Virginia 2026"
# rb flow
python scripts/run_report.py --data "GSIQ_..._Milano P1_2026.json" --template "Padel Template.pptx" \
  --config padel.json --images "Milano P1 Sample Images" --out "reports/Milano P1 2026"
```

Each step can also be run on its own. See the usage line at the top of every script.

**Team members without Python or an AI assistant** can use the internal app: `cd app && streamlit run streamlit_app.py` (see `README.md` → Internal app). It runs the same pipeline (`app/pipeline.py`) for the two known flows. Templates are picked from a library list (`app/templates/`), and a new template of a known kind can be uploaded, checked and saved to the library from the page.

## What the decks contain

- **audit (~34 slides):**
  - Executive summary: KPIs, audience by day, top TV-news and press markets, top partners
  - Broadcast: markets, top programmes, broadcasters, Live/Highlights/Repeat and Linear/Digital
  - TV news and online press
  - Partner leaderboard plus one slide per partner
  - Appendix: market detail and data notes

  Details: `reference/template-and-colours.md`.
- **rb (~60 slides):**
  - Key findings
  - Key media metrics: linear/digital audience, coverage, posts by platform, articles, value by media
  - Key sponsorship metrics: top assets, exposure share, value by day, top sponsors with logos
  - Broadcast: markets and continents, networks, programme and broadcaster types, by date
  - Social and press
  - One slide per reported sponsor (≥ `partner_slide_min_value`), with KPIs, media share, top 6 assets, regions, and 4 matched photos
  - "Other partners" table, only when the threshold leaves sponsors out (dropped otherwise)
  - Broadcast audit appendix (countries, then channels)
  - GSIQ methodology pages (unchanged)

  Details: `reference/padel-template.md`.
- **rb, E1 Series (~45–50 slides; template = Luanda 2026 v2, 38 slides):**
  - Key media metrics: posts by platform, articles and top press markets, sponsor values by media (excluding Postcard Views and Verbal Mentions), audience, broadcasts, coverage, each with "vs. <year> Av." worked out from the season table; viewership (broadcast + TV news)
  - Broadcast: top markets and continents, top broadcasters and core days (race weekend onwards), programme and broadcaster types, value by asset (top 10) with the share from on-screen graphics
  - Social (one slide): posts by date, platform and country. Online press: articles by date, top markets
  - One partner slide per reported sponsor: KPIs, value share by media type (%), top 6 assets and markets, 4 matched photos
  - Appendix: ranked partner values (over `partner_values_min`), season exposure per race (slide 28, an image: **kept as in the template, update it by hand**), broadcast audit (countries, then broadcasters, with totals), season race summary (this race's row updated, or added for a new race; other races kept), methodology
  - Left for the team to fill (captioned grey frames): event photos, press clippings

  Details: `reference/e1-template.md`.
- **rb, ATP 500 (~50–55 slides; template = Terra Wortmann Open 2026, 50 slides):**
  - Topline and key media metrics (linear vs streaming, live vs non-live, partner value by platform, platform audiences such as Tennis TV / Watch & Bet)
  - Global audience and coverage (programme and platform types, regions, top 10 markets), host-market audience
  - Secondary media (overview, social, online press, TV news) when the export has it; otherwise the section is removed and the rest renumbered
  - Partner event summary, global and host-market partner tiles, one partner slide per sponsor, event gallery
  - Broadcast audit (markets, then networks), regional breakdown and methodology (unchanged)
  - **Year-on-year** needs `previous_data` (last edition's Report Builder JSON); without it every "+/- %" is N/A and the trend slide is removed
  - Left for the team: most-watched matches, top posts, event photos, tournament logo, domestic network split (unless `domestic_networks` is set)

  Details: `reference/atp-template.md`.

**Tennis social values (Hookit).** For ATP reports the team supplies the Hookit export (`--social FILE`, or the optional upload in the app, shown only for tennis templates). `scripts/hookit.py` reads it:
- The sponsor sheet (header with `SPONSOR` and `AAV`) gives each brand's **AAV**. A JSON sponsor's **social value = its Hookit AAV**; its **total = JSON sponsor value + AAV** (what the team did with a VLOOKUP).
- Names are matched ignoring case and punctuation (`ASICS` = `Asics`); `social_aliases` covers real differences. JSON sponsors with no Hookit row get social value 0 and are listed (app warning, interactive-report notes).
- The report's **total social value is the sum of all AAV** in the Hookit sponsor sheet (every brand), and broadcast + social = JSON broadcast value + that sum. Matching only decides each sponsor's own social value.

**Tennis online press and TV news (raw exports).** For ATP reports the press and TV-news figures come from the team's raw exports (`--press FILE` / `--tvnews FILE`, or the optional uploads in the app, shown only for tennis templates), never from the Report Builder JSON; a medium with no file is left out. Other templates always use the JSON. `scripts/press_tv.py` reads them (sheets and columns found by header names):
- Online press (`URL`, `Media Outlet`, `DATE`, `final reach`, `Media Outlet Country`): articles = count of URL; by outlet = count of URL and average final reach; by date = count of URL; by country = count and average final reach. **Potential reach = sum of each outlet's average final reach** (each outlet once). Articles with no country count in the totals but are left out of the country chart (footnote gives the number). Outlet names differing only in spacing are merged.
- TV news (`Source`, `Market`, `Date`, `Broadcaster` rows + a `Market`, `Broadcaster`, `HH Reach` lookup): broadcasts = rows; **potential household reach = sum of HH Reach over each broadcaster that aired** (each once; the lookup's Grand Total). Broadcasters with no HH Reach add 0 and are listed in the app.
- `python scripts/press_tv.py PRESS.xlsx TV.xlsx` prints the pivots to check against the team's sheet.
- The posts sheet (`External Post ID`, `Platform`, `AAV`…) fills the social slides: totals, by platform/day, interactions by account owner (Tennis TV, ATP Tour, Tournament, Others) and the top 3 posts by video views and by interactions (account, platform, link; followers and screenshots stay "[add]").

Commentary is written from the numbers only. **Read it before sending**: it has no knowledge of match results, players or year-on-year context.

## Sponsor rules (agreed with the GSIQ team)

- **No broadcast brand exposure = not in the report.** A sponsor whose broadcast exposure is zero is removed from every output: deck, PDF and HTML, including tables, charts, the domestic-market list and the brand's own social accounts in `*-by-account` tables. Sponsor-value totals and the value-by-media split are recalculated from the sponsors that remain. Only the count is mentioned (HTML notes); names are kept solely in `report-data.json` → `excluded_sponsors` for audit. Both extractors apply this; set `exclude_zero_exposure: false` only if a client asks.
- **Every reported sponsor gets its own slide by default.** Do not cut small sponsors into a summary table unless the user asks for a threshold.
- **Missing photos stay blank.** Leave an empty, captioned picture frame ("Add <event> image") for the team to fill later. Never reuse another sponsor's photo or a stock image.
- Photos named after a brand that isn't a sponsor in the data (for example "Qatar Airways Premier Padel Tour - …") have no values to report; use them only for the general slots (title, broadcast) and say so.
- Contact names on the contents slide carry over from the template. Tell the user to check them.

## Data rules (learned the hard way)

- **audit:** don't trust `SPONSOR VALUES` or `<brand> (2)` tabs (often left over from an earlier event). Reconcile each sponsor tab's headline total against its own media-source Total row; when they differ by more than 1%, use the breakdown and note it.
- **audit:** normalise `RATED`, treat `Re-air` as Repeat, coerce numeric columns, and never sum `HOUSEHOLD REACH`.
- **rb:** the JSON is UTF-8 **with BOM**, and every number is a string. Days are `dd/mm/yyyy`. `IsDomestic` may be a string or a boolean. Broadcast audience = Σ Average Audience. Coverage = Duration (seconds). Exposure and exposure-per-hour are in seconds.
- **rb:** reconcile sponsor tabs against `SponsorSummaryTab` and `MediaSummary.Total`; `extract_rb_json.py` prints any mismatch.
- Check commentary against dates: a peak before the first live day is build-up, not the final.
- Template charts often carry typed-in data labels. `pptx_helpers.replace()` removes them, otherwise old numbers survive the data swap.
- Some template charts label from a worksheet range ("value from cells"). python-pptx doesn't update that range, so `replace()` now drops it and shows the values; otherwise the old numbers stay on the new chart.
- A number format with conditions (`[>=1000000]…;[>=1000]…;…`) can have at most three sections, or PowerPoint ignores it and prints raw numbers.
- **rb:** sponsor asset lists can contain a catch-all "All Assets" row. Keep it in tables but never call it the most valuable location or use it as a photo label.
- **rb, E1:** the JSON has no country × broadcaster rows and no household or 1-minute-reach figures. The audit lists countries, then broadcasters; "Total Broadcast & Broadcast News Viewership" = broadcast + TV-news audience; the season table keeps the template's 1-minute reach for a race already listed and shows "–" for a new one. Season averages come from the season table, so its other rows must be right.
- python-pptx names a new slide by slide count, so **duplicate slides before deleting any**, or part names collide.
- PowerPoint can't open paths over 255 characters. `export_pdf.py` copies to a temporary folder when needed.

## QA checklist (every time)

1. `python scripts/export_pdf.py deck.pptx --png qa/` and look at **every** slide. Check for overflow, wrapped labels, stale numbers in charts, leftover photos, and empty photo frames.
2. Search the deck text for the previous event's names (for example `Germany`, `P2`, `Sky Bet`, `EFL`), for `_x000B_`, and for mojibake (`Ã`, `â€`). A real market of the same name is fine.
3. Open `Interactive Report/index.html`, exercise every control, and confirm the console shows no errors and the numbers match the deck.
4. Tell the user about data-quality notes, inferred dates, how many sponsors were excluded for zero exposure, partners without photos, and placeholder slots left for screenshots.
5. Confirm no excluded sponsor name appears in the deck text, chart categories or `Interactive Report/data.js`.

## Adapting

- **New client colourway:** pass its template. Theme colours are used everywhere, so nothing else changes. In the rb flow the interactive report takes its colours from the template's theme automatically; for the audit flow, edit the CSS variables at the top of `assets/html/index.html`.
- **New template layout** (how E1 was added):
  1. Render the template to PNGs (`export_pdf.py --png`) and dump every slide's shape ids, tables and chart series.
  2. Map each slide to data. Note what the data can't fill; it becomes "[add]" text or a captioned blank frame.
  3. Write `scripts/<layout>/build_<layout>_pptx.py` modelled on `e1/build_e1_pptx.py`: duplicate the partner and audit slides before deleting any, then fill slide by slide with `pptx_helpers`.
  4. Register it in `run_report.py` (`rb_layout` and the builder map) and `app/pipeline.py` (`LAYOUTS` and `check`), and add `config.<layout>.example.json` and `reference/<layout>-template.md`.
  5. Build a real event, look at every slide, fix, and repeat.

See `README.md` for using this skill in Claude Code, Claude.ai or ChatGPT.
