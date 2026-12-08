/* GSIQ interactive media report for Report Builder JSON exports. Data: window.REPORT (data.js, written by extract_rb_json.py). No external libraries. */
(function () {
  "use strict";
  const R = window.REPORT;
  const C = { a1: "#ED1C24", a2: "#AAABB7", a3: "#001ED4", a4: "#CDABDF", a5: "#822CB0", a6: "#171676",
              ink: "#2A2E4B", ink2: "#5B5F78", muted: "#8A8DA0", grid: "#E6E7EC", surface: "#FFFFFF" };
  const SEQ = [C.a1, C.a2, C.a3, C.a4, C.a5, C.a6];
  const $ = (id) => document.getElementById(id);
  const NS = "http://www.w3.org/2000/svg";

  // ---------- formatting
  const fm = (v, d = 2) => { v = +v; const a = Math.abs(v);
    if (a >= 1e9) return (v / 1e9).toFixed(d) + "bn"; if (a >= 1e6) return (v / 1e6).toFixed(d) + "m";
    if (a >= 1e3) return (v / 1e3).toFixed(1) + "k"; return Math.round(v).toLocaleString("en-US"); };
  const usd = (v, d = 2) => ((window.REPORT.event || {}).currency || "$") + fm(v, d);
  const n0 = (v) => Math.round(+v).toLocaleString("en-US");
  const pct = (a, b) => (b ? (100 * a / b).toFixed(1) : "0.0") + "%";
  const hms = (h) => { const s = Math.round(h * 3600); return `${Math.floor(s / 3600)}:${String(Math.floor(s % 3600 / 60)).padStart(2, "0")}:${String(s % 60).padStart(2, "0")}`; };
  const dLab = (iso) => new Date(iso + "T00:00:00").toLocaleDateString("en-GB", { day: "numeric", month: "short" });
  const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

  // ---------- tooltip
  const tip = $("tip");
  function showTip(e, html) { tip.innerHTML = html; tip.style.opacity = 1; moveTip(e); }
  function moveTip(e) { const w = tip.offsetWidth; let x = e.clientX + 14; if (x + w > innerWidth - 8) x = e.clientX - w - 14;
    tip.style.left = x + "px"; tip.style.top = (e.clientY + 14) + "px"; }
  function hideTip() { tip.style.opacity = 0; }
  function hover(el, html) { el.addEventListener("mousemove", (e) => showTip(e, html)); el.addEventListener("mouseleave", hideTip);
    el.setAttribute("tabindex", "0"); el.addEventListener("focus", () => { const r = el.getBoundingClientRect(); showTip({ clientX: r.right, clientY: r.top }, html); });
    el.addEventListener("blur", hideTip); }

  function svg(w, h) { const s = document.createElementNS(NS, "svg"); s.setAttribute("viewBox", `0 0 ${w} ${h}`); s.setAttribute("role", "img"); return s; }
  function el(tag, attrs, parent) { const e = document.createElementNS(NS, tag); for (const k in attrs) e.setAttribute(k, attrs[k]); if (parent) parent.appendChild(e); return e; }
  function txt(parent, x, y, s, o = {}) { const t = el("text", { x, y, fill: o.fill || C.ink2, "font-size": o.size || 11, "text-anchor": o.anchor || "middle", "font-weight": o.weight || 400 }, parent); t.textContent = s; return t; }
  function niceMax(v) { if (v <= 0) return 1; const p = Math.pow(10, Math.floor(Math.log10(v))); const n = v / p; return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 5 ? 5 : 10) * p; }
  // bar with rounded data-end, square at baseline
  function barPath(x, y, w, h, r = 4) { r = Math.min(r, w / 2, Math.abs(h)); if (h <= 0) return "";
    return `M${x},${y + h}V${y + r}Q${x},${y} ${x + r},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h}Z`; }
  function hbarPath(x, y, w, h, r = 4) { r = Math.min(r, h / 2, w); if (w <= 0) return "";
    return `M${x},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h - r}Q${x + w},${y + h} ${x + w - r},${y + h}H${x}Z`; }

  // ---------- charts
  function columns(host, cats, vals, o = {}) {
    if (!cats.length || !vals.some((v) => +v > 0)) { host.innerHTML = '<div class="nodata">No data in this export</div>'; return; }
    const W = o.w || 560, H = o.h || 240, m = { t: 22, r: 8, b: o.rot ? 54 : 30, l: 8 };
    const s = svg(W, H); const iw = W - m.l - m.r, ih = H - m.t - m.b;
    const mx = niceMax(Math.max(...vals, 0)); const bw = iw / cats.length; const gap = Math.max(2, bw * 0.28);
    for (let i = 1; i <= 3; i++) { const y = m.t + ih - ih * i / 4; el("line", { x1: m.l, x2: W - m.r, y1: y, y2: y, stroke: C.grid, "stroke-width": 1 }, s); }
    el("line", { x1: m.l, x2: W - m.r, y1: m.t + ih, y2: m.t + ih, stroke: "#C9CAD3" }, s);
    const peak = vals.indexOf(Math.max(...vals));
    cats.forEach((c, i) => {
      const h = ih * vals[i] / mx, x = m.l + i * bw + gap / 2, y = m.t + ih - h;
      const fill = (o.colors && o.colors[i]) || o.color || C.a3;
      const p = el("path", { d: barPath(x, y, bw - gap, h), fill }, s);
      const hit = el("rect", { x: m.l + i * bw, y: m.t, width: bw, height: ih, fill: "transparent" }, s);
      hover(hit, `<b>${esc(c)}</b><br>${o.fmt ? o.fmt(vals[i]) : n0(vals[i])}${o.extra ? "<br>" + o.extra(i) : ""}`);
      hit.addEventListener("mouseenter", () => p.setAttribute("opacity", .8)); hit.addEventListener("mouseleave", () => p.setAttribute("opacity", 1));
      if (o.labels !== false && (cats.length <= 14 || i === peak)) txt(s, x + (bw - gap) / 2, y - 6, o.fmt ? o.fmt(vals[i]) : n0(vals[i]), { fill: C.ink, weight: 600, size: cats.length > 10 ? 9.5 : 11 });
      const lab = o.catFmt ? o.catFmt(c) : c;
      if (o.rot) { const t = txt(s, x + (bw - gap) / 2, m.t + ih + 12, lab.length > 16 ? lab.slice(0, 15) + "…" : lab, { anchor: "end", size: 10 });
        t.setAttribute("transform", `rotate(-35 ${x + (bw - gap) / 2} ${m.t + ih + 12})`); }
      else txt(s, x + (bw - gap) / 2, m.t + ih + 16, lab, { size: cats.length > 10 ? 9.5 : 11 });
    });
    host.replaceChildren(s); if (o.title) s.setAttribute("aria-label", o.title);
  }

  function hbars(host, cats, vals, o = {}) {
    if (!cats.length || !vals.some((v) => +v > 0)) { host.innerHTML = '<div class="nodata">No data in this export</div>'; return; }
    const rowH = o.rowH || 26, W = o.w || 560, lw = o.lw || 170, H = cats.length * rowH + 10;
    const s = svg(W, H); const mx = Math.max(...vals, 0) || 1; const iw = W - lw - 70;
    cats.forEach((c, i) => {
      const y = 5 + i * rowH, w = iw * vals[i] / mx, fill = (o.colors && o.colors[i]) || o.color || C.a3;
      txt(s, lw - 8, y + rowH / 2 + 4, c.length > 28 ? c.slice(0, 27) + "…" : c, { anchor: "end", size: 11, fill: C.ink });
      const p = el("path", { d: hbarPath(lw, y + 4, w, rowH - 8), fill }, s);
      txt(s, lw + w + 6, y + rowH / 2 + 4, o.fmt ? o.fmt(vals[i]) : n0(vals[i]), { anchor: "start", size: 11, fill: C.ink, weight: 600 });
      const hit = el("rect", { x: 0, y, width: W, height: rowH, fill: "transparent" }, s);
      hover(hit, `<b>${esc(c)}</b><br>${o.fmt ? o.fmt(vals[i]) : n0(vals[i])}${o.extra ? "<br>" + o.extra(i) : ""}`);
      hit.addEventListener("mouseenter", () => p.setAttribute("opacity", .8)); hit.addEventListener("mouseleave", () => p.setAttribute("opacity", 1));
      if (o.onClick) { hit.style.cursor = "pointer"; hit.addEventListener("click", () => o.onClick(i)); }
    });
    host.replaceChildren(s);
  }

  function line(host, cats, vals, o = {}) {
    if (!cats.length || !vals.some((v) => +v > 0)) { host.innerHTML = '<div class="nodata">No data in this export</div>'; return; }
    const W = o.w || 560, H = o.h || 240, m = { t: 22, r: 16, b: 30, l: 16 };
    const s = svg(W, H); const iw = W - m.l - m.r, ih = H - m.t - m.b; const mx = niceMax(Math.max(...vals, 0));
    for (let i = 1; i <= 3; i++) { const y = m.t + ih - ih * i / 4; el("line", { x1: m.l, x2: W - m.r, y1: y, y2: y, stroke: C.grid }, s); }
    el("line", { x1: m.l, x2: W - m.r, y1: m.t + ih, y2: m.t + ih, stroke: "#C9CAD3" }, s);
    const X = (i) => m.l + (cats.length === 1 ? iw / 2 : iw * i / (cats.length - 1)), Y = (v) => m.t + ih - ih * v / mx;
    el("path", { d: vals.map((v, i) => `${i ? "L" : "M"}${X(i)},${Y(v)}`).join(""), fill: "none", stroke: o.color || C.a3, "stroke-width": 2, "stroke-linejoin": "round" }, s);
    const peak = vals.indexOf(Math.max(...vals));
    const step = Math.ceil(cats.length / 9);
    cats.forEach((c, i) => { if (i % step === 0 || i === cats.length - 1) txt(s, X(i), m.t + ih + 16, o.catFmt ? o.catFmt(c) : c, { size: 10 }); });
    const cross = el("line", { y1: m.t, y2: m.t + ih, stroke: C.muted, "stroke-dasharray": "3 3", opacity: 0 }, s);
    const dot = el("circle", { r: 5, fill: o.color || C.a3, stroke: C.surface, "stroke-width": 2, opacity: 0 }, s);
    el("circle", { cx: X(peak), cy: Y(vals[peak]), r: 4, fill: o.color || C.a3, stroke: C.surface, "stroke-width": 2 }, s);
    txt(s, X(peak), Y(vals[peak]) - 9, (o.fmt || n0)(vals[peak]), { fill: C.ink, weight: 600 });
    const hit = el("rect", { x: m.l, y: m.t, width: iw, height: ih, fill: "transparent" }, s);
    hit.addEventListener("mousemove", (e) => { const r = s.getBoundingClientRect(); const px = (e.clientX - r.left) * W / r.width;
      const i = Math.max(0, Math.min(cats.length - 1, Math.round((px - m.l) / (iw / Math.max(1, cats.length - 1)))));
      cross.setAttribute("x1", X(i)); cross.setAttribute("x2", X(i)); cross.setAttribute("opacity", 1);
      dot.setAttribute("cx", X(i)); dot.setAttribute("cy", Y(vals[i])); dot.setAttribute("opacity", 1);
      showTip(e, `<b>${esc(o.catFmt ? o.catFmt(cats[i]) : cats[i])}</b><br>${(o.fmt || n0)(vals[i])} ${o.unit || ""}`); });
    hit.addEventListener("mouseleave", () => { hideTip(); cross.setAttribute("opacity", 0); dot.setAttribute("opacity", 0); });
    host.replaceChildren(s);
  }

  function donut(host, cats, vals, colors, legendHost, o = {}) {
    const W = 260, H = 220, cx = W / 2, cy = H / 2, R0 = 98, R1 = 58; const s = svg(W, H); const tot = vals.reduce((a, b) => a + b, 0) || 1;
    let a0 = -Math.PI / 2;
    vals.forEach((v, i) => {
      if (v <= 0) return; const a1 = a0 + 2 * Math.PI * v / tot; const large = a1 - a0 > Math.PI ? 1 : 0;
      const P = (r, a) => `${cx + r * Math.cos(a)},${cy + r * Math.sin(a)}`;
      const d = v / tot > 0.9999 ? `M${cx},${cy - R0}A${R0},${R0} 0 1 1 ${cx - .01},${cy - R0}L${cx - .01},${cy - R1}A${R1},${R1} 0 1 0 ${cx},${cy - R1}Z`
        : `M${P(R0, a0)}A${R0},${R0} 0 ${large} 1 ${P(R0, a1)}L${P(R1, a1)}A${R1},${R1} 0 ${large} 0 ${P(R1, a0)}Z`;
      const p = el("path", { d, fill: colors[i], stroke: C.surface, "stroke-width": 2 }, s);
      hover(p, `<b>${esc(cats[i])}</b><br>${(o.fmt || n0)(v)} · ${pct(v, tot)}`);
      if (v / tot >= 0.04) { const am = (a0 + a1) / 2, rr = (R0 + R1) / 2; txt(s, cx + rr * Math.cos(am), cy + rr * Math.sin(am) + 4, pct(v, tot), { fill: i === 1 ? C.ink : "#fff", weight: 700, size: 11.5 }); }
      a0 = a1;
    });
    if (o.center) { txt(s, cx, cy - 2, o.center, { fill: C.ink, weight: 800, size: 16 }); txt(s, cx, cy + 15, o.centerSub || "", { size: 10 }); }
    host.replaceChildren(s);
    if (legendHost) legendHost.innerHTML = cats.map((c, i) => `<span><i style="background:${colors[i]}"></i>${esc(c)}</span>`).join("");
  }

  // ---------- tables
  function table(tbl, cols, rows, foot, sortIdx = cols.findIndex((c) => c.sort)) {
    let state = { i: sortIdx, dir: -1 };
    function draw() {
      const rs = rows.slice(); if (state.i >= 0) { const k = cols[state.i].key; rs.sort((a, b) => (typeof a[k] === "string" ? a[k].localeCompare(b[k]) : a[k] - b[k]) * state.dir); }
      tbl.innerHTML = `<thead><tr>${cols.map((c, i) => `<th class="${c.num ? "num" : ""}" data-i="${i}" ${i === state.i ? `aria-sort="${state.dir < 0 ? "descending" : "ascending"}"` : ""}>${c.h}</th>`).join("")}</tr></thead>` +
        `<tbody>${rs.map((r) => `<tr>${cols.map((c) => `<td class="${c.num ? "num" : ""}">${c.f ? c.f(r[c.key], r) : esc(r[c.key])}</td>`).join("")}</tr>`).join("")}</tbody>` +
        (foot ? `<tfoot><tr>${foot.map((v, i) => `<td class="${cols[i].num ? "num" : ""}">${v}</td>`).join("")}</tr></tfoot>` : "");
      tbl.querySelectorAll("th").forEach((th) => th.addEventListener("click", () => { const i = +th.dataset.i; state = { i, dir: state.i === i ? -state.dir : -1 }; draw(); }));
    }
    draw();
  }

  // ---------- palette from the page's CSS variables (so a brand swap is CSS-only)
  const css = getComputedStyle(document.documentElement);
  ["a1", "a2", "a3", "a4", "a5", "a6"].forEach((k) => { const v = css.getPropertyValue("--" + k).trim(); if (v) C[k] = v; });
  const ink = css.getPropertyValue("--dk").trim(); if (ink) C.ink = ink;

  const E = R.event, K = R.kpi, TB = R.tables, SP = R.sponsors, SOC = R.social;
  const rows = (id) => (TB[id] ? TB[id].rows : []);
  const hrs = (secs) => hms(secs / 3600);
  const mmss = (secs) => { const s = Math.round(secs); return `${String(Math.floor(s / 60)).padStart(2, "0")}:${String(s % 60).padStart(2, "0")}`; };
  const dl = (iso) => dLab(iso);
  const MEDIA = ["Broadcast", "Social Media", "Online Press"];          // Social Media = social media + social video
  const MKEYS = { "Broadcast": ["Broadcast"], "Social Media": ["Social Media", "Social Video"], "Online Press": ["Online Press"] };
  const mval = (obj, m, f) => MKEYS[m].reduce((s, k) => s + (f ? ((obj[k] || {}).value || 0) : (obj[k] || 0)), 0);
  const MCOL = [C.a1, C.a2, C.a4];

  // ---------- header
  document.title = `${E.name} · ${E.title} · Media Report`;
  $("heroTitle").textContent = E.name.toUpperCase();
  $("heroSub").textContent = E.title;
  $("eventLine").innerHTML = `${esc(E.venue)}<br><b>${esc(E.dates || "")}</b><br>Monitoring window: ${dl(E.monitoring_window[0])} – ${dl(E.monitoring_window[1])}`;
  $("foot").textContent = `${E.title.toUpperCase()} – ${E.name.toUpperCase()} · MEDIA RESEARCH & SPONSORSHIP VALUATION REPORT · Currency ${E.currency_code}`;

  // ---------- summary
  const PU = R.press_upload, TU = R.tvnews_upload;      // tennis: press / TV news from the raw exports
  const HK = R.hookit;                                   // tennis: social from a Hookit export (AAV per sponsor)
  $("kpis").innerHTML = (HK ? [[fm(K.audience), "Broadcast audience"], [n0(K.coverage_hours) + " hrs", "Broadcast coverage"],
    [n0(HK.totals.posts), "Social posts (Hookit)"], [usd(K.social_value, 1), "Social value (Hookit AAV)"], [n0(K.articles), "Online articles"],
    [usd(K.combined_value, 1), `Broadcast + social value (${SP.length} brands)`]] :
    [[fm(K.audience), "Broadcast audience"], [n0(K.coverage_hours) + " hrs", "Broadcast coverage"],
    [n0(K.social_posts), "Social posts"], [fm(K.video_views, 1), "Social video views"], [n0(K.articles), "Online articles"],
    [usd(K.sponsor_value, 1), `Total sponsor value (${SP.length} brands)`]])
    .map(([v, k]) => `<div class="kpi"><div class="v">${v}</div><div class="k">${k}</div></div>`).join("");
  donut($("cMediaVal"), MEDIA, MEDIA.map((m) => mval(K.value_by_media, m)), MCOL, $("lMediaVal"), { fmt: usd, center: usd(K.sponsor_value, 1), centerSub: "sponsor value" });
  hbars($("cTop10"), SP.slice(0, 10).map((x) => x.name), SP.slice(0, 10).map((x) => x.total_value), { fmt: (v) => usd(v), w: 520, lw: 170,
    onClick: (i) => { $("pSel").value = i; renderPartner(); $("partners").scrollIntoView({ behavior: "smooth" }); }, extra: () => "<i>Click for partner detail</i>" });
  const ta = rows("broadcast-by-asset").slice().sort((a, b) => b.value - a.value).slice(0, 10);
  hbars($("cAssets"), ta.map((r) => r.k), ta.map((r) => r.value), { fmt: (v) => usd(v), w: 520, lw: 170, color: C.a3,
    extra: (i) => `${hrs(ta[i].exp)} brand exposure · AVE ${usd(ta[i].ave)}` });

  // ---------- broadcast explorer
  const DIMS = { "broadcast-by-country": "Country", "broadcast-by-continent": "Continent", "broadcast-by-network": "Network",
    "broadcast-by-channel": "Channel", "broadcast-by-channel-type": "Broadcaster type", "broadcast-by-programme-type": "Programme type" };
  const METRICS = { aud: ["Audience", (v) => fm(v)], dur: ["Coverage (hrs)", (v) => n0(v / 3600) + " h"], value: ["Sponsor value", (v) => usd(v)],
    n: ["Programmes", n0], exp: ["Brand exposure (hrs)", (v) => n0(v / 3600) + " h"] };
  $("bDim").innerHTML = Object.entries(DIMS).filter(([id]) => TB[id]).map(([id, l]) => `<option value="${id}">${l}</option>`).join("");
  $("bMetric").innerHTML = Object.entries(METRICS).map(([k, [l]]) => `<option value="${k}">${l}</option>`).join("");
  function renderBroadcast() {
    const id = $("bDim").value, mk = $("bMetric").value, [ml, mf] = METRICS[mk];
    const rs = rows(id).slice().sort((a, b) => b[mk] - a[mk]);
    const t15 = rs.slice(0, 15);
    $("hBDim").textContent = `${ml} by ${DIMS[id].toLowerCase()} (top ${t15.length})`;
    hbars($("cBDim"), t15.map((r) => r.k + (r.domestic ? " ★" : "")), t15.map((r) => r[mk]), { fmt: mf, w: 620, lw: 190,
      extra: (i) => `Audience ${fm(t15[i].aud)} · ${hrs(t15[i].dur)} coverage · ${usd(t15[i].value)} value` });
    const tot = TB[id].total || {};
    table($("tBDim"), [{ h: DIMS[id], key: "k" }, { h: "Programmes", key: "n", num: 1, f: n0 }, { h: "Coverage", key: "dur", num: 1, f: hrs },
      { h: "Audience", key: "aud", num: 1, f: n0, sort: mk === "aud" }, { h: "Brand exposure", key: "exp", num: 1, f: hrs },
      { h: "Sponsor value", key: "value", num: 1, f: (v) => usd(v), sort: mk !== "aud" }], rs,
      tot.aud ? ["Total", n0(tot.n), hrs(tot.dur), n0(tot.aud), hrs(tot.exp), usd(tot.value)] : null);
    const bd = rows("broadcast-by-day").slice().sort((a, b) => a.k.localeCompare(b.k));
    columns($("cBDay"), bd.map((r) => r.k), bd.map((r) => r[mk]), { fmt: mf, catFmt: dl, extra: (i) => `${n0(bd[i].n)} programmes` });
    $("hBDay").textContent = `${ml} by broadcast date`;
  }
  $("bDim").addEventListener("change", renderBroadcast); $("bMetric").addEventListener("change", renderBroadcast);
  renderBroadcast();

  // ---------- social & press
  $("sKpis").innerHTML = (HK ? [[n0(HK.totals.posts), "Social posts (Hookit)"], [fm(HK.totals.impressions, 1), "Impressions"],
    [fm(HK.totals.interactions, 1), "Interactions"], [n0(K.articles), "Online articles"], [usd(K.social_value, 1), "Social value (AAV)"]] :
    [[n0(K.social_posts), "Social posts"], [n0(K.social_static_posts) + " / " + n0(K.social_video_posts), "Static / video"],
    [fm(K.social_engagement, 1), "Engagements"], [n0(K.articles), "Online articles"], [fm(K.press_reach, 1), "Press audience"]])
    .map(([v, k]) => `<div><b>${v}</b><span>${k}</span></div>`).join("");
  if (HK) {
    const hd = HK.by_day;
    line($("cSDay"), hd.map((r) => r.k), hd.map((r) => r.posts), { catFmt: dl, unit: "posts", color: C.a1 });
    const hp = HK.by_platform;
    hbars($("cSPlat"), hp.map((r) => r.k), hp.map((r) => r.posts), { color: C.a1, lw: 110, w: 520,
      extra: (i) => `${fm(hp[i].impressions)} impressions · ${fm(hp[i].interactions)} interactions · ${fm(hp[i].video_views)} video views` });
  } else {
    const sd = SOC.by_day;
    line($("cSDay"), sd.map((r) => r.k), sd.map((r) => r.static + r.video), { catFmt: dl, unit: "posts", color: C.a1 });
    const sp = SOC.by_platform;
    hbars($("cSPlat"), sp.map((r) => r.k), sp.map((r) => r.static + r.video), { color: C.a1, lw: 110, w: 520 });
  }
  const pd = rows("online-press-by-day").slice().sort((a, b) => a.k.localeCompare(b.k));
  line($("cPDay"), pd.map((r) => r.k), pd.map((r) => r.n), { catFmt: dl, unit: "articles", color: C.a3 });
  const pc = rows("online-press-by-country").filter((r) => r.k !== "Global").sort((a, b) => b.n - a.n).slice(0, 10);
  hbars($("cPCountry"), pc.map((r) => r.k + (r.domestic ? " ★" : "")), pc.map((r) => r.n), { color: C.a3, lw: 130, w: 520,
    extra: (i) => PU ? `Average final reach ${fm(pc[i].aud)}` : `Audience ${fm(pc[i].aud)} · ${usd(pc[i].value)} sponsor value` });
  if (PU) $("pcNote").textContent = PU.no_country ? `${n0(PU.no_country)} articles with no outlet country are counted in the totals but not shown here.` : "From the online press export.";
  const pubs = rows("online-press-by-publication").slice().sort((a, b) => b.n - a.n);
  function renderPubs() {
    const q = $("pubSearch").value.trim().toLowerCase();
    const rs = pubs.filter((r) => !q || r.k.toLowerCase().includes(q));
    table($("tPubs"), PU ? [{ h: "Media outlet", key: "k" }, { h: "Articles (count of URL)", key: "n", num: 1, f: n0, sort: 1 },
      { h: "Average final reach", key: "aud", num: 1, f: n0 }] : [{ h: "Publication", key: "k" }, { h: "Articles", key: "n", num: 1, f: n0, sort: 1 },
      { h: "Audience", key: "aud", num: 1, f: n0 }, { h: "AVE", key: "ave", num: 1, f: (v) => usd(v) }, { h: "Sponsor value", key: "value", num: 1, f: (v) => usd(v) }], rs.slice(0, 200));
    $("pubInfo").textContent = `${n0(rs.length)} publications${rs.length > 200 ? " (showing top 200)" : ""}`;
  }
  $("pubSearch").addEventListener("input", renderPubs); renderPubs();
  const nd = rows("broadcast-news-by-day").slice().sort((a, b) => a.k.localeCompare(b.k));
  if (TU || nd.length) {                                // TV news (tennis: from the raw TV news export)
    $("tvCards").style.display = "";
    $("hSec").textContent = "Social media, online press & TV news";
    line($("cNDay"), nd.map((r) => r.k), nd.map((r) => r.n), { catFmt: dl, unit: "broadcasts", color: C.a2 });
    const nm = rows("broadcast-news-by-country").slice().sort((a, b) => b.n - a.n).slice(0, 10);
    hbars($("cNMarket"), nm.map((r) => r.k), nm.map((r) => r.n), { color: C.a2, lw: 130, w: 520,
      extra: (i) => `Household reach ${fm(nm[i].aud)}` });
  }

  // ---------- domestic market
  const DM = R.domestic;
  if (DM && DM.country) {
    $("hDom").textContent = `Domestic market: ${DM.country}`;
    const dmm = DM.media;
    $("dKpis").innerHTML = MEDIA.filter((m) => dmm[m]).map((m) => `<div><b>${usd(dmm[m].value)}</b><span>${m} value · ${m === "Broadcast" ? fm(dmm[m].aud) + " viewers" : n0(dmm[m].n) + " items"}</span></div>`).join("");
    const ds = DM.sponsors.slice(0, 10);
    hbars($("cDomSp"), ds.map((r) => r.k), ds.map((r) => r.value), { fmt: (v) => usd(v), lw: 160, w: 520, color: C.a1 });
  } else $("domestic").style.display = "none";

  // ---------- partners
  table($("tPartners"), [{ h: "Partner", key: "name" }, { h: "Broadcast exposure", key: "exp", num: 1, f: (v) => hrs(v) },
    { h: "AVE", key: "total_ave", num: 1, f: (v) => usd(v) }, { h: "SIQ+", key: "siq", num: 1, f: (v) => (v ? v.toFixed(2) : "–") },
    { h: "Sponsor value", key: "total_value", num: 1, f: (v) => usd(v), sort: 1 }],
    SP.map((x) => Object.assign({}, x, { exp: x.broadcast.exposure_secs })), ["Total", "", usd(SP.reduce((a, x) => a + x.total_ave, 0)), "", usd(R.sponsor_total)]);
  $("pSel").innerHTML = SP.map((x, i) => `<option value="${i}">${esc(x.name)} – ${usd(x.total_value)}</option>`).join("");
  $("pSel").addEventListener("change", renderPartner);
  function renderPartner() {
    const x = SP[+$("pSel").value], b = x.broadcast;
    $("pLogo").innerHTML = x.logo ? `<img src="${x.logo}" alt="${esc(x.name)} logo">` : `<span>${esc(x.name)}</span>`;
    $("pPills").innerHTML = [["AVE", usd(x.total_ave)], ["Sponsor Value", usd(x.total_value)], ["Brand Exposure", hrs(b.exposure_secs)],
      ["Exposure P/H", mmss(b.exposure_per_hr_secs)], ["SIQ+", x.siq ? x.siq.toFixed(2) : "–"]]
      .concat(HK ? [["Social Value (Hookit)", x.hookit_name ? usd(x.social_value) : "N/A"], ["Broadcast + Social", usd(x.combined_value)]] : [])
      .map(([k, v]) => `<div class="pill"><span>${k}</span><span>${v}</span></div>`).join("");
    const vals = MEDIA.map((m) => mval(x.by_media, m, true));
    donut($("cPMedia"), MEDIA, vals, MCOL, $("lPMedia"), { fmt: usd, center: usd(x.total_value, 1), centerSub: "sponsor value" });
    const a0 = x.assets[0], r0 = x.regions[0];
    $("pText").innerHTML = `<p>${esc(x.name)} generated <b>${usd(x.total_value)}</b> in sponsor value at the ${esc(E.name)} from ${hrs(b.exposure_secs)} of broadcast brand exposure.</p>` +
      (a0 ? `<p>The most valuable placement was the <b>${esc(a0.k)}</b> (${usd(a0.value)})${r0 ? `, and ${esc(r0.k)} was the strongest region (${usd(r0.value)})` : ""}.</p>` : "") +
      (x.note ? `<div class="flag">${esc(x.note)}</div>` : "");
    table($("tPAssets"), [{ h: "Asset", key: "k" }, { h: "Exposure", key: "exp", num: 1, f: hrs }, { h: "AVE", key: "ave", num: 1, f: (v) => usd(v) },
      { h: "SIQ+", key: "siq", num: 1, f: (v) => v.toFixed(2) }, { h: "Value", key: "value", num: 1, f: (v) => usd(v), sort: 1 }], x.assets);
    table($("tPRegions"), [{ h: "Region", key: "k" }, { h: "Exposure", key: "exp", num: 1, f: hrs }, { h: "AVE", key: "ave", num: 1, f: (v) => usd(v) },
      { h: "Value", key: "value", num: 1, f: (v) => usd(v), sort: 1 }], x.regions);
    const xc = x.countries.filter((r) => r.k !== "Global").slice(0, 10);
    hbars($("cPCountries"), xc.map((r) => r.k), xc.map((r) => r.value), { fmt: (v) => usd(v), lw: 130, w: 460, color: C.a3 });
    const xd = x.days;
    columns($("cPDays"), xd.map((r) => r.k), xd.map((r) => r.value), { fmt: (v) => usd(v), catFmt: dl, color: C.a1, labels: xd.length <= 14 });
  }
  renderPartner();

  // ---------- notes
  $("notes").innerHTML = `<ul>
    <li>Source: GSIQ Report Builder export "${esc(E.title)}" (${esc(E.created)}), ${esc(E.tournament)} ${esc(E.name)}. Monitoring window ${dl(E.monitoring_window[0])} – ${dl(E.monitoring_window[1])}.</li>
    <li>Broadcast audience is the sum of programme average audiences; coverage is total programme duration; brand exposure is on-screen time summed across all brands.</li>
    <li>Sponsor value = AVE adjusted for quality of exposure (SIQ+). Values in ${esc(E.currency_code)}.</li>
    <li>Media types in this export: ${esc(R.media_present.join(", "))}. Media types with no data are not shown.</li>
    <li>★ marks the domestic market (${esc(E.domestic_market)}).</li>` +
    (HK ? `<li>Social media from Hookit (${esc(HK.source)}): the total social value is the sum of all AAV in the Hookit sheet; a sponsor's social value is its Hookit AAV and its combined value is broadcast sponsor value + AAV. ${HK.matched} of ${HK.sponsors} sponsors have a Hookit row${HK.unmatched.length ? ` (none for ${esc(HK.unmatched.join(", "))})` : ""}.</li>` : "") +
    (PU ? `<li>Online press from ${esc(PU.source)}: ${n0(PU.articles)} articles (count of URL) from ${n0(PU.outlets)} outlets; potential reach ${fm(PU.reach)} is the sum of each outlet's average final reach.</li>` : "") +
    (TU ? `<li>TV news from ${esc(TU.source)}: ${n0(TU.broadcasts)} broadcasts (${esc(Object.entries(TU.by_source).map(([k, v]) => k + " " + v).join(", "))}); potential household reach ${fm(TU.reach)} counts each broadcaster that aired once (${TU.no_reach.length} broadcasters have no HH Reach).</li>` : "") +
    (R.excluded_sponsor_count ? `<li>Sponsors with no broadcast brand exposure are not reported (${R.excluded_sponsor_count}); sponsor value totals exclude them.</li>` : "") + `</ul>`;

  const links = [...document.querySelectorAll("nav.tabs a")];
  const obs = new IntersectionObserver((es) => es.forEach((e) => { if (e.isIntersecting) links.forEach((a) => a.classList.toggle("on", a.getAttribute("href") === "#" + e.target.id)); }), { rootMargin: "-40% 0px -55% 0px" });
  document.querySelectorAll("section").forEach((s) => obs.observe(s));
})();
