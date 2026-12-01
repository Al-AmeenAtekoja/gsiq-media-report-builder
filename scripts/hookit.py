"""Read a Hookit social export (.xlsx) and match its brands to the Report Builder sponsors.

Hookit gives each brand an AAV (social value). For tennis reports the social value of a sponsor is its Hookit AAV, and
its total value is the JSON sponsor value + AAV (the team's former VLOOKUP sheet, done here). The report's total social
value is the sum of all AAV in the sheet.

Sheets are found by their header cells, not their names:
  sponsor sheet : a header row containing SPONSOR and AAV        (e.g. "ValuebySponsor_2026-11-10_1310")
  posts sheet   : a header row containing External Post ID, Platform and AAV   ("All Posts")
Columns the team adds to the right of the sponsor sheet (their own lookups) are ignored.

Usage on its own:  python hookit.py HOOKIT.xlsx [data.json]   prints the sponsor match.
"""
import datetime as dt
import json
import re
import sys
from pathlib import Path

norm = lambda s: re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def num(v):
    if v is None: return 0.0
    if isinstance(v, (int, float)): return float(v)
    s = str(v).strip().replace(",", "")
    try: return float(s)
    except ValueError: return 0.0          # "-", "n/a", "#N/A"


def _header(ws, want, max_scan=10):
    """(row index, {lower-case header: column}) of the first row that holds every header in `want`."""
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=max_scan, values_only=True), start=1):
        cols = {}
        for j, v in enumerate(row):
            if v is not None and str(v).strip() and str(v).strip().lower() not in cols:
                cols[str(v).strip().lower()] = j
        if all(w in cols for w in want):
            return i, cols
    return None, None


def _day(v):
    if isinstance(v, dt.datetime): return v.date().isoformat()
    if isinstance(v, dt.date): return v.isoformat()
    m = re.match(r"(\d{4}-\d{2}-\d{2})", str(v or ""))
    return m.group(1) if m else None


def load_hookit(path):
    import openpyxl
    wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    sponsors, posts = {}, []
    for ws in wb.worksheets:
        r, cols = _header(ws, ("sponsor", "aav"))
        if r and not sponsors:
            for row in ws.iter_rows(min_row=r + 1, values_only=True):
                name = row[cols["sponsor"]] if cols["sponsor"] < len(row) else None
                if not name or not str(name).strip(): continue
                g = lambda k: num(row[cols[k]]) if k in cols and cols[k] < len(row) else 0.0
                sponsors[str(name).strip()] = {"aav": g("aav"), "mav": g("mav"), "posts": g("branded_posts"),
                                               "interactions": g("interactions"), "video_views": g("video_views"),
                                               "impressions": g("impressions")}
            continue
        r, cols = _header(ws, ("external post id", "platform", "aav"))
        if r and not posts:
            pick = lambda row, k: row[cols[k]] if k in cols and cols[k] < len(row) else None
            for row in ws.iter_rows(min_row=r + 1, values_only=True):
                if not pick(row, "external post id"): continue
                posts.append({
                    "posted_by": str(pick(row, "posted by") or "").strip(),
                    "owner": str(pick(row, "owner") or "Other").strip() or "Other",
                    "platform": str(pick(row, "platform") or "").strip(),
                    "day": _day(pick(row, "date cleaned") or pick(row, "date posted")),
                    "url": str(pick(row, "post url") or ""),
                    "text": re.sub(r"\s+", " ", str(pick(row, "post description") or pick(row, "post title") or ""))[:140],
                    "interactions": num(pick(row, "interactions")), "video_views": num(pick(row, "video views")),
                    "impressions": num(pick(row, "impressions")), "aav": num(pick(row, "aav")),
                    "post_type": str(pick(row, "posttype") or ""),
                })
    if not sponsors and not posts:
        raise ValueError(f"No Hookit sponsor or posts sheet found in {path}")
    return {"sponsors": sponsors, "posts": posts}


def match_sponsors(json_names, hookit_sponsors, aliases=None):
    """{json name: hookit name} for every JSON sponsor that has a Hookit row (case/punctuation ignored, plus aliases
    {"Hookit name": "JSON name"}); also the JSON names with no match and the Hookit brands not used."""
    by_norm = {norm(h): h for h in hookit_sponsors}
    alias = {norm(j): h for h, j in (aliases or {}).items() if h in hookit_sponsors or norm(h) in by_norm}
    out, missing = {}, []
    for j in json_names:
        h = alias.get(norm(j))
        if h is not None and h not in hookit_sponsors: h = by_norm.get(norm(h))
        h = h or by_norm.get(norm(j))
        if h: out[j] = h
        else: missing.append(j)
    used = set(out.values())
    return out, missing, [h for h in hookit_sponsors if h not in used]


def summarise_posts(posts, top_n=3):
    """Totals, by platform / day / owner, and the top posts by video views and by interactions."""
    tot = {"posts": len(posts), **{k: sum(p[k] for p in posts) for k in ("impressions", "video_views", "interactions", "aav")}}
    def group(key):
        g = {}
        for p in posts:
            k = p[key] or "Other"
            a = g.setdefault(k, {"k": k, "posts": 0, "impressions": 0.0, "video_views": 0.0, "interactions": 0.0, "aav": 0.0})
            a["posts"] += 1
            for f in ("impressions", "video_views", "interactions", "aav"): a[f] += p[f]
        return g
    by_platform = sorted(group("platform").values(), key=lambda r: -r["posts"])
    by_day = sorted([r for r in group("day").values() if r["k"] != "Other"], key=lambda r: r["k"])
    by_owner = sorted(group("owner").values(), key=lambda r: -r["interactions"])
    slim = lambda p: {k: p[k] for k in ("posted_by", "owner", "platform", "day", "url", "text", "interactions", "video_views", "impressions")}
    return {"totals": tot, "by_platform": by_platform, "by_day": by_day, "by_owner": by_owner,
            "top_video_views": [slim(p) for p in sorted(posts, key=lambda p: -p["video_views"])[:top_n]],
            "top_interactions": [slim(p) for p in sorted(posts, key=lambda p: -p["interactions"])[:top_n]]}


if __name__ == "__main__":
    if len(sys.argv) < 2: sys.exit(__doc__)
    hk = load_hookit(sys.argv[1])
    print(f"{len(hk['sponsors'])} Hookit brands, {len(hk['posts'])} posts")
    if len(sys.argv) > 2:
        d = json.loads(Path(sys.argv[2]).read_text(encoding="utf-8"))
        vals = {s["raw_name"]: s["broadcast"]["value"] for s in d["sponsors"]}
        m, missing, _ = match_sponsors(list(vals), hk["sponsors"])
        for j, v in vals.items():
            a = hk["sponsors"][m[j]]["aav"] if j in m else 0
            print(f"  {j:40} {v:>16,.2f}  + AAV {a:>14,.2f}  = {v + a:>16,.2f}   {('<- ' + m[j]) if j in m else '(no Hookit row)'}")
        print("matched AAV total:", f"{sum(hk['sponsors'][h]['aav'] for h in m.values()):,.2f}", "| unmatched:", missing)
