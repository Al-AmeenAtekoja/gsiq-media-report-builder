# ATP 500 template (rb flow, `atp` layout)

The template is a finished 50-slide ATP 500 tournament report, **"Terra Wortmann Open-GSIQ-ATP-500-FULL"** (Halle, June 2026). `scripts/atp/build_atp_pptx.py` refills it from a Report Builder JSON. Recognised by `app/pipeline.py → check()` when the deck has 50 slides, slide 26 has shapes {9, 11, 12, 23, 39}, and slides 22 and 39 hold tables.

## What fills from the data, and what doesn't

| Content | Source |
|---|---|
| Audience, coverage, brand exposure, partner value, markets, broadcasts | JSON broadcast tables |
| Linear TV vs streaming | `broadcast-by-channel-type` (rows with "digital"/"stream"/"OTT" = streaming) |
| Tennis TV, Watch & Bet | networks named in `platform_networks` |
| Live vs non-live | `broadcast-by-programme-type` |
| Host market | the country flagged domestic; `DomesticMarket` days and sponsors; flag from the JSON |
| Year-on-year ("+/- %", the 2025 bars, the trend slide) | **`previous_data`** = last edition's Report Builder JSON. Without it: N/A, 2025 bars dropped, trend slide removed. `previous_totals` overrides headline figures measured elsewhere |
| Social media | **Hookit export** when supplied (`social_file`): posts, impressions, video views, interactions by platform/day/owner, top posts; total social value = sum of all AAV in the sheet. Otherwise the JSON social tables |
| Online press, TV news | **Raw exports** (`press_file`, `tvnews_file`; see SKILL.md), never the JSON for this layout. A medium with no file is dropped; the section is renumbered when there is no social, press or TV-news data at all |
| Domestic network split | `domestic_networks` (network names that broadcast in the host market); otherwise the chart is removed and the title says "[add]" |
| Most-watched matches, top posts, event photos, tournament logo | not in the data: "[add]" / captioned blank frames |

## Slide map (template numbering)

| Slide | Content | Shape ids |
|---|---|---|
| 1 | Title: name 6, venue/city/month 11, photo 8, tournament logo 5 (ATP logos kept) | |
| 2 | Contents (renumbered if secondary media is dropped), contact table 11 | 7, 11 |
| 4 | Topline: KPIs 33 audience, 39 coverage, 46 exposure, 53 value; commentary 68, 72, 77 | |
| 5 | Key media metrics tables 40–45, 47 (top post), 52 press, 53 broadcasts/markets, 54 platform audiences, 56 TV news; footnote 5 | |
| 6 | Yearly trend (stacked chart 14, % boxes 8, 11, 12, commentary 13) — only with previous-year data | |
| 8 | Global audience: table 28, doughnuts 41 (programme type) & 42 (platform), region chart 20, viewership table 15, commentary 2 | |
| 9 | Audience by market: tables 28, 29; top-10 chart 8 + table 19; increases 18 / decreases 39 (previous year only) | |
| 10 | Coverage: tables 49, 50; region chart 8; doughnuts 28, 29; commentary 42 | |
| 12 | Domestic: tables 25, 26; network chart 42; matches table 8; by-date chart 13 (annotations stripped); commentary 35 | |
| 14, 15, 16–17, 18, 19 | Secondary media overview, social summary, top posts (manual), online press, TV news | |
| 21 | Partner event summary: charts 112 (top 10), 113 (top assets), tables 114, 116, 11, commentary 16 | |
| 22 / 24 | Global / domestic partner tiles (total tile = table 38, 10 tiles per page, extra pages duplicated) | |
| 26 (27–35 deleted) | Partner master, one per sponsor: logo 13, KPI table 9, assets 23, host+regions 38 + 41/45/46/47/48, doughnut 11, value build 39, top markets 12 | |
| 37 | Event gallery: 12 photos (one per sponsor from `images_dir`) and labels | |
| 39–42 | Broadcast audit: markets then networks, 24 rows per table (pages duplicated as needed) | |
| 44–46, 48–49 | Regional breakdown and methodology: unchanged reference pages | |

Text replaced everywhere (all slide masters): the template's event name → `short_name` (footer; defaults to the city when the event name is long) / event name, "June 2026" → event month, the report date. Charts lose the template's in-chart annotations (`c:userShapes`) and its "End of Tournament" lines.

## Online press and TV news (raw exports)

Slide 18: chart 11 = top 10 countries by articles (blank countries left out, footnote counts them); table 13 = total articles and potential reach (sum of outlet average final reach); chart 18 = top 6 outlets by potential reach (outlet average final reach), with the No. of Articles of those outlets; chart 16 = daily and cumulative articles (peak labels only for long windows); group text 22 = total; footnote 10 = span and reach rule.
Slide 19: table 30 = top 10 markets by broadcasts with household reach (unique aired broadcasters in that market) + Others; chart 32 = broadcasts per day and cumulative; 44 = total broadcasts; 51 = potential household reach; footnote 9 = span and sources. Slide 5 tables 52 / 56 and slide 14 counts use the same totals.

## Social value (Hookit)

Partner slides: Social Partner Value* = the sponsor's Hookit AAV (N/A when it has no Hookit row); Combined Partner Value* = JSON partner value + AAV. Slide 5 Social = Σ all AAV in the Hookit sponsor sheet, Total = broadcast + social. Slide 21: Social Value and Broadcast & Social Value. Partner tiles stay broadcast-only, as the template's footnote says.
