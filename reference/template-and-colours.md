# GSIQ template & colour rules

## Template
All GSIQ client templates (GSIQ, EFL, F1 Abu Dhabi, …) share one master with 21 layouts and the same 16 sample slides. `build_pptx.py` addresses shapes by **shape id**, which is identical across these templates, so any of them works unchanged:

| Template slide | Used for | Key shape ids |
|---|---|---|
| 1 Title Slide B | Title | 4 title, 6 subtitle |
| 2 Contents | Contents/contact | 7 contents table, 10 contact table |
| 4 Executive summary | KPIs & panels | KPI values 151/10/14/18/320/326; charts 207 (host vs intl), 43 (by day), 61 (top partners) |
| 6 Reporting vertical A | Markets / leaderboard | 17 table (12 rows), 15 column chart, 6 commentary |
| 7 / 8 | Programmes / broadcasters / appendix | 14 or 17 table (14×5), 19 or 24 chart |
| 9 | Formats | doughnuts 65/67/68/69, tables 70/72 |
| 11 | TV news | table 22, line 24, column 25 |
| 12 | Online press | line 23, column 21, total table 22 |
| 14 Partner (vertical C) | Partner slides | pills 11/14/17/20/23, doughnut 31, asset table 26, market chart 38, photo 49 (removed) |

The master footer text "TYPE IN CLIENT DETAILS ON THE MASTER SLIDE…" is replaced with `<REPORT TITLE> · <SUBTITLE>`.

If a future template changes shape ids, print them with:
```python
from pptx import Presentation
for i, s in enumerate(Presentation("template.pptx").slides, 1):
    for sh in s.shapes: print(i, sh.shape_id, sh.name, sh.has_text_frame and sh.text_frame.text[:40])
```

## Colour mapping (from the DeskIQ colour-mapping sheet)
- Text/Background Dark 1, Light 1, Dark 2, Light 2: the same in every template. Do not brand them.
- **Accent 1**: primary brand colour (title boxes, dividers). **Accent 3**: secondary brand colour. Both carry **white text only**, so white must be readable on them.
- **Accent 2**: neutral grey (table headers). Never change it.
- **Accent 4, 5, 6**: chart-only colours from the brand. They must be distinguishable in sequence (no black next to navy). Never use them for template furniture.
- Hyperlink colours repeat Accent 1/3 (or the nearest blue).
- Chart series order is Accent 1, 2, 3, 4, 5, 6. Change line and marker styles for readability.

| Brand | Accent 1 | Accent 2 | Accent 3 | Accent 4 | Accent 5 | Accent 6 |
|---|---|---|---|---|---|---|
| GSIQ | #ED1C24 | #AAABB7 | #001ED4 | #CDABDF | #822CB0 | #171676 |

Dark 1/2 `#2A2E4B`, Light 2 `#D8D9DC`; font Poppins. The HTML report uses the same palette (CSS variables at the top of `assets/html/index.html`); change them there for another brand.
