# Report Builder JSON + Premier Padel template (rb flow)

## JSON export (GSIQ Report Builder)
UTF-8 with BOM, numbers as strings. Top level:

| Key | Use |
|---|---|
| `Details` | Event name, client, `DateRange` (monitoring window), `CurrencyCode`, `DomesticMarket`, sponsor and country lists |
| `MediaSummary.MediaSources` | One row per media type (Broadcast, Social Video, Social Media, Online Press) plus Total: audience, AVE, count, SIQ+, sponsor value, exposure, duration, engagement |
| `MediaTabs[].Tables[]` | `<media>-by-<segment>` tables: asset, channel, channel-type, continent, country, day, network, programme-type, sponsor, platform, account, publication. Empty tables are skipped |
| `SponsorSummaryTab` | Sponsor × media-type value table, plus `Sponsors[]` with `LogoBase64` |
| `DomesticMarket` | Media types, broadcast days and sponsors for the host country |
| `SponsorTabs[]` | Per sponsor: Overview (one row per media type), Assets, CountriesAllMedia/Broadcast, Continents(Broadcast), ProgrammeTypes, Channels, ChannelTypes, Days, MediaSources |

Metric keys are shortened in `report-data.json`:
- `aud` Average Audience
- `ave` AVE
- `n` Data Count (programmes / posts / articles)
- `siq` SIQ+
- `value` Sponsor Value
- `exp` Brand Exposure (secs)
- `exp_hr` Brand Exposure per hour (secs)
- `dur` Duration (secs)
- `eng` Engagement

## Template slide map (66-slide Premier Padel report; ids are shape_ids)
| Slide | Content | Filled |
|---|---|---|
| 1 | Title | 9 event name, 7 dates, 10 photo |
| 2 | Contents | table 11 row 1 |
| 3 | Recommendations → **Key findings** | text 34/27/35; photos removed; big number added |
| 5 | Key media metrics | 10 linear, 6 digital, 32 coverage, 38 posts, platforms 48 IG / 31 FB / 37 YT / 84 X / 40 TikTok, 112 articles, 115 top countries, 2/65/34/68 values |
| 6 | Key sponsorship metrics | chart 21 top assets, 14 exposure share doughnut, 18 value by competition day |
| 7 | Top sponsors | chart 11 top 5 + logos (pics 6/10/18/22/24), charts 26 (6–19) and 28 (20–32) |
| 9 | Markets | table 10, chart 15 continents, photo 11, text 5 |
| 10 | Broadcasters | table 10, chart 16, photo 11, text 5 |
| 11 | Programme & broadcaster types | doughnuts 7/79/14/20, tables 10/19, text 8 |
| 12 | By date | line 15 (audience + value), text 13 |
| 14 | Social | 27 headline, line 13, column 17, screenshots 21/19 (placeholders) |
| 15 | Online press | 19 headline, line 13, column 14, screenshots 16/18 (placeholders) |
| 17 | **Partner master** (duplicated per partner; 18–47 deleted) | logo pic 6; pills 46 AVE / 47 value / 48 exposure / 8 per hr; doughnut 56; assets BVATop 32 + BVA 4/9/11/12/13; regions 43 + 14/15/17/23/26; photo labels 60/64/65/66; photos 22/28/31/35; text 27 |
| 48 | Other partners | table 43; deleted when every reported sponsor has its own slide |
| 51–56 | Broadcast audit | two tables per slide (countries then channels, 12 rows each); unused slides deleted |
| 57–66 | Methodology, end | unchanged (footers only) |

Photos are matched by sponsor (case and punctuation ignored, so `betsson.sport` = `Betsson Sport`) and by word overlap between the asset name and the file name. Unused photos of the same sponsor fill the gaps. Slots with no photo become empty picture placeholders with a caption.

Sponsors with zero broadcast exposure are removed in `extract_rb_json.py` before anything is built (see SKILL.md → Sponsor rules), so the builders and the HTML never see them.
