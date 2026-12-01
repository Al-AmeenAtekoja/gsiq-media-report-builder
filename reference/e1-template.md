# E1 Series template (rb flow, `e1` layout)

The template is a finished 38-slide E1 Series race report, **"GSIQ_E1 Series Luanda 2026 Media Coverage Report - v2"**. `scripts/e1/build_e1_pptx.py` refills it from a Report Builder JSON. (It replaced the earlier 39-slide Jeddah 2026 report, which the app now rejects.) Shapes are addressed by `shape_id`. The numbers below are template slide numbers; ids are stable across duplicates.

Recognised by `app/pipeline.py → check()` when the deck has 38 slides, slide 15 has shapes {32, 33, 43, 46, 47, 48}, and slides 26, 30 and 34 hold tables.

| Slide | Content | Filled from | Shape ids |
|---|---|---|---|
| 1 | Title | "<city> Grand Prix"; dates ("12th – 13th September 2026"); race photo (`general_images.title`, else blank frame) | 3, 5, photo 9 |
| 2 | Contents + contact | Contents title "<city> <year> GP Media Report"; contact rows from `contact` (else the template's) | tables 9, 2 |
| 3, 6, 11, 14, 24, 25, 27, 29, 33, 35 | Section dividers | Unchanged (report date replaced) | |
| 4 | Key media metrics | posts per platform (22 X, 18 Facebook, 26 Instagram, 53 YouTube, 66 TikTok), total posts 28, articles 38, top 3 press markets 43, audience 10, broadcasts 9, coverage 32, sponsor values 6 total / 13 broadcast / 24 social / 20 press / 21 TV news, currency 27, note 68. "vs. <year> Av." lines: 91 audience, 98 broadcasts, 93 coverage (averages of the slide-34 season table, this race included); 73, 78, 80, 84, 86 values (only with `season_averages`, otherwise removed). Footnote 89: the "**" line is kept only while `value_excluded_assets` is set | |
| 5 | Viewership | 9 = broadcast + TV-news audience, 32 broadcast, 71 TV news; photo 8 | |
| 7 | Top broadcast markets + by continent | table 10 (top 10, total row); combo chart 18; photo 6 | |
| 8 | Top broadcasters + core days | table 10 (`broadcast-by-network` top 10); combo chart 6 = race weekend onwards (`core_days`, default 9); marker label 7 + lines 9, 12 over the race days; photo 1026 | |
| 9 | Programme / broadcaster types | tables 10, 19; doughnuts 6, 79, 14, 20 | |
| 10 | Value by asset (top 10) | bar chart 18 ("value  % of exposure" labels); "49%" run in 26 = share from on-screen graphics; % box 32 and arrow 43 removed; caption 44; photo 6 | |
| 12 | Social media | line chart 13 (every day of the window), marker 22 + 23/24; platform chart 14; posts by country 26; total 27; commentary 7 | |
| 13 | Online press | line chart 13, marker 45 + 47/51; top 6 markets 6; total 19; clippings 25, 29 blank, logo strips 27, 31 removed; commentary 60 | |
| 15 (16–23 deleted) | Partner master, duplicated per sponsor | logo 9; KPIs 46 AVE, 47 Sponsor Value, 48 exposure, 8 exposure per hour; doughnut 33 (shares, %); asset table 32 and market table 43 (top 6, rows 2+); photo labels 38, 14, 26, 27 over pictures 31, 29, 23, 21; commentary 35 | |
| 26 | Partner values | tables 10 and 6 (Rank, Partner, AVE, Sponsor Value), at least 10 per column; footnote 9 "Partners with a value of over <min> shown above" | |
| 28 | Season exposure per race, top 5 partners | **Unchanged**: an image plus a table of season totals. Update by hand after each race | |
| 30–32 | Broadcast audit | countries then broadcasters, 13 rows per table; slide 31 duplicated if needed; last chunk + total row in slide 32 table 5; "Total Audience =" footnotes removed | |
| 34 | Season race summary | table 5 (GP, dates, audience m, broadcasts, coverage h, 1-min reach m, top 3): this race's row updated if the city is listed, else a row is added; other races kept; a new `year` starts the table again; rows shrink past 5 races | |
| 36–38 | Methodology, end | Unchanged | |

Text replaced on every slide except 28 and 34 (they name earlier races) and in layouts and master: "<old> <old year> GP", "<old> Grand Prix", "<old> GP", "E1 <old year> SEASON", then "<old>" (old = `template_event_name`, default Luanda). The template's report date (`template_report_date`, "24 November 2026") → `report_date` or today; "€" → `currency_symbol`.

Values: with `value_excluded_assets` (default Postcard View, Verbal Mention) the extractor takes those assets' broadcast value and AVE off each sponsor and off the totals, so the deck, PDF and interactive report agree.

Photos: `"<Sponsor> - <Asset>.jpg"`; the owner part may be the sponsor followed by a team ("PIF Team Brady - Cockpit.jpg").
