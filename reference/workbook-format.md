# Workbook format expected by `extract.py`

The GSIQ "Report File_<event>.xlsx" workbook. Sheet names are matched exactly unless noted.

## AUDIT DATA (one row per programme × platform)
Columns used: `MARKET, NETWORK, CHANNEL, BROADCAST DATE, ROUND, MEDIA (Linear|Digital), PROGRAMME TYPE (Live|Repeat|Highlights|Re-air), PROGRAMME HOURS, PROGRAMME AVERAGE MINUTE AUDIENCE (AMA), PROGRAMME UNIQUE VIEWERS, FINAL AUDIENCE, PROGRAMME TOTAL WATCH TIME HOURS, SOURCE OF AUDIENCE, RATED`.
- Cumulative audience = Σ FINAL AUDIENCE. Viewer hours = Σ TOTAL WATCH TIME HOURS. Coverage = Σ PROGRAMME HOURS.
- `ROUND` values like `Day 1…Day N` sort numerically; anything else (for example `Multiple`) sorts after.

## PRESS AUDIT
`Country, Publication, Headline, Date, Reach, Url, Brands Present`. `Country = Global` is counted in totals but excluded from the by-country chart.

## TV NEWS
`source, title, startTime, endTime, country (ISO-2), market, Event period (Pre-Event|Event|Post-Event), Summary of contents, Audience, Spot (ad value), DATE`.

## EXPOSURE
`Project Name (DAY n), Clean Brand, Clean Asset, Location, Position/Hole, Exposure Seconds, CC`. Used to rebuild exposure for sponsor tabs that fail reconciliation.

## Season comparison (optional)
Any sheet containing the heading `AUDIENCE PER EVENT`, with event labels and values in adjacent columns below it.

## Sponsor tabs (auto-detected)
A tab is a sponsor tab when **B1** contains `<--- Enter Sponsor Name`; the brand name is **A1**. 0-based cell map (row, col):

| Field | Cells |
|---|---|
| Total broadcast world-feed exposure (secs) | (3,2) |
| Exposure per hour | (4,2) |
| AVE | (5,2) |
| Broadcast sponsor value | (6,2) |
| Press & TV news sponsor value | (7,2) |
| Total sponsor value | (8,2) |
| Top-5 assets (+ Other) | rows 5–10: name col 4, secs col 5, per-hr col 6, AVE col 7, partner value col 8 |
| Asset detail (placements) | from row 3: name col 10, AVE col 12, SIQ+ col 14, sponsor value col 15 |
| Media-source block | rows 3–6: source col 21, audience 22, AVE 23, count 24, SIQ+ 25, sponsor value 26; a row labelled `Total` |
| Press by market | from row 3: market col 29, count 30, audience 31, sponsor value col 33 (text like "$1,378,391") |

Ignored on purpose: `SPONSOR VALUES`, `<brand> (2)` / `<brand>(2)` tabs and numbered pivot sheets. They are often stale.
