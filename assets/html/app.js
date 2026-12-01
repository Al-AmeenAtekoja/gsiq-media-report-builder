/* GSIQ interactive media report. Data: window.REPORT (data.js, written by extract.py). No external libraries. */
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

  // ---------- header + executive summary
  const K = R.kpi, B = R.broadcast, TV = R.tvnews, PR = R.press, SP = R.sponsors;
  document.title = `${R.event.title} · Media Evaluation Report`;
  $("heroTitle").textContent = R.event.title.toUpperCase();
  $("foot").textContent = `${R.event.title.toUpperCase()} · MEDIA EVALUATION REPORT · Prepared with the GSIQ report template. Currency: ${R.event.currency || "$"}.`;
  $("eventLine").innerHTML = `${esc(R.event.venue)}<br><b>${esc(R.event.dates)}</b><br>Broadcast window: ${dLab(B.by_date[0].k)} – ${dLab(B.by_date[B.by_date.length - 1].k)} 2026`;
  const totAve = SP.reduce((a, x) => a + x.ave, 0);
  $("kpis").innerHTML = [[fm(K.audience), "Cumulative broadcast audience"], [n0(K.hours) + " hrs", "Broadcast coverage"],
    [fm(TV.audience, 1), "TV news audience"], [n0(PR.articles), "Online press articles"],
    [usd(R.sponsor_total, 1), `Total partner value (${SP.length} brands)`], [usd(totAve, 1), "Total AVE"]]
    .map(([v, k]) => `<div class="kpi"><div class="v">${v}</div><div class="k">${k}</div></div>`).join("");
  columns($("cDayX"), B.by_round.map((x) => x.k), B.by_round.map((x) => x.aud), { fmt: (v) => fm(v), w: 400, h: 230 });
  const ev = B.event_comparison;
  if (!ev.length) $("eventsCard").style.display = "none"; else columns($("cEvents"), ev.map((x) => x.k), ev.map((x) => x.aud), { fmt: (v) => fm(v), w: 400, h: 230, rot: true,
    colors: ev.map((x) => (R.event.name.toLowerCase().includes(x.k.toLowerCase()) ? C.a1 : C.a2)) });
  hbars($("cTop5"), SP.slice(0, 5).map((x) => x.name), SP.slice(0, 5).map((x) => x.total_value), { fmt: (v) => usd(v), w: 420, lw: 150 });

  // ---------- broadcast (filterable)
  const rows = R.audit_rows;
  const F = { m: $("fMarket"), n: $("fNetwork"), r: $("fRound"), md: $("fMedia"), t: $("fType") };
  const uniq = (k) => [...new Set(rows.map((r) => r[k]))].sort();
  for (const [k, sel] of Object.entries(F)) sel.innerHTML = `<option value="">All</option>` + uniq(k).map((v) => `<option>${esc(v)}</option>`).join("");
  const sum = (rs, k) => rs.reduce((a, r) => a + (+r[k] || 0), 0);
  const group = (rs, k) => { const g = new Map(); rs.forEach((r) => { const e = g.get(r[k]) || { k: r[k], a: 0, h: 0, vh: 0, n: 0, nets: new Set(), mkts: new Set() };
    e.a += r.a; e.h += r.h; e.vh += r.vh; e.n++; e.nets.add(r.n); e.mkts.add(r.m); g.set(r[k], e); }); return [...g.values()]; };

  function renderBroadcast() {
    const f = Object.fromEntries(Object.entries(F).map(([k, s]) => [k, s.value]));
    const rs = rows.filter((r) => Object.entries(f).every(([k, v]) => !v || r[k] === v));
    const aud = sum(rs, "a"), hrs = sum(rs, "h");
    $("bKpis").innerHTML = [[fm(aud), "Cumulative audience"], [n0(hrs) + " hrs", "Coverage"], [fm(sum(rs, "vh")), "Viewer hours"],
      [n0(rs.length), "Broadcasts"], [new Set(rs.map((r) => r.m)).size + " / " + new Set(rs.map((r) => r.n)).size, "Markets / broadcasters"]]
      .map(([v, k]) => `<div><b>${v}</b><span>${k}</span></div>`).join("");
    const byD = group(rs, "d").sort((a, b) => a.k.localeCompare(b.k));
    columns($("cDate"), byD.map((x) => x.k), byD.map((x) => x.a), { fmt: (v) => fm(v), catFmt: dLab, extra: (i) => `${hms(byD[i].h)} coverage · ${byD[i].n} broadcasts` });
    const order = ["Day 1", "Day 2", "Day 3", "Day 4", "Multiple"];
    const byR = order.map((k) => group(rs.filter((r) => r.r === k), "r")[0] || { k, a: 0, vh: 0, h: 0, n: 0 });
    // two measures of different scale -> two small multiples side by side, one axis each
    const host = $("cDay"); host.innerHTML = `<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px"><div><div style="font-size:11px;font-weight:700;color:${C.ink2};text-align:center">Audience</div><div id="cDayA"></div></div><div><div style="font-size:11px;font-weight:700;color:${C.ink2};text-align:center">Viewer hours</div><div id="cDayV"></div></div></div>`;
    columns($("cDayA"), order, byR.map((x) => x.a), { fmt: (v) => fm(v), w: 300, h: 230, color: C.a3 });
    columns($("cDayV"), order, byR.map((x) => x.vh), { fmt: (v) => fm(v), w: 300, h: 230, color: C.a6 });
    $("lDay").innerHTML = "";
    const tOrder = ["Live", "Highlights", "Repeat"], tCols = [C.a1, C.a2, C.a3];
    const byT = tOrder.map((k) => rs.filter((r) => r.t === k));
    donut($("cType"), tOrder, byT.map((x) => sum(x, "a")), tCols, $("lType"), { fmt: fm, center: fm(aud), centerSub: "audience" });
    columns($("cTypeH"), tOrder, byT.map((x) => sum(x, "h")), { fmt: (v) => n0(v) + " h", colors: tCols, w: 360, h: 220 });
    const mOrder = ["Linear", "Digital"];
    donut($("cMedia"), mOrder, mOrder.map((k) => sum(rs.filter((r) => r.md === k), "a")), [C.a1, C.a3], $("lMedia"), { fmt: fm, center: fm(aud), centerSub: "audience" });
    const gm = group(rs, "m").map((x) => ({ k: x.k, top: topNet(rs.filter((r) => r.m === x.k)), n: x.n, h: x.h, a: x.a, s: aud ? x.a / aud : 0 }));
    table($("tMarket"), [{ h: "Market", key: "k" }, { h: "Top broadcaster", key: "top" }, { h: "Broadcasts", key: "n", num: 1, f: n0 },
      { h: "Coverage", key: "h", num: 1, f: hms }, { h: "Audience", key: "a", num: 1, f: n0, sort: 1 }, { h: "Share", key: "s", num: 1, f: (v) => (100 * v).toFixed(1) + "%" }],
      gm, ["Total", "", n0(rs.length), hms(hrs), n0(aud), "100%"]);
    const gn = group(rs, "n").map((x) => ({ k: x.k, mk: x.mkts.size === 1 ? [...x.mkts][0] : x.mkts.size + " markets", n: x.n, h: x.h, a: x.a }));
    table($("tNetwork"), [{ h: "Broadcaster", key: "k" }, { h: "Markets", key: "mk" }, { h: "Broadcasts", key: "n", num: 1, f: n0 },
      { h: "Coverage", key: "h", num: 1, f: hms }, { h: "Audience", key: "a", num: 1, f: n0, sort: 1 }], gn, ["Total", "", n0(rs.length), hms(hrs), n0(aud)]);
  }
  function topNet(rs) { const g = group(rs, "n").sort((a, b) => b.a - a.a); return g.length ? g[0].k : ""; }
  Object.values(F).forEach((s) => s.addEventListener("change", renderBroadcast));
  $("fReset").addEventListener("click", () => { Object.values(F).forEach((s) => (s.value = "")); renderBroadcast(); });
  renderBroadcast();

  // ---------- secondary media
  $("sKpis").innerHTML = [[n0(TV.items), "TV news items"], [fm(TV.audience, 1), "TV news audience"], [usd(TV.value), "TV news ad value"],
    [n0(PR.articles), "Online articles"], [fm(PR.reach, 1), "Online potential reach"]].map(([v, k]) => `<div><b>${v}</b><span>${k}</span></div>`).join("");
  line($("cTvDate"), TV.by_date.map((x) => x.k), TV.by_date.map((x) => x.n), { catFmt: dLab, unit: "items", color: C.a1 });
  hbars($("cTvCountry"), TV.by_country.map((x) => x.k), TV.by_country.map((x) => x.aud), { fmt: (v) => fm(v), color: C.a1,
    extra: (i) => `${TV.by_country[i].n} items · ${usd(TV.by_country[i].value)} ad value` });
  line($("cPrDate"), PR.by_date.map((x) => x.k), PR.by_date.map((x) => x.n), { catFmt: dLab, unit: "articles" });
  const pc = PR.by_country.slice(0, 10);
  hbars($("cPrCountry"), pc.map((x) => x.k), pc.map((x) => x.n), { extra: (i) => `Potential reach ${fm(pc[i].reach, 1)}` });

  const PS = { q: $("pSearch"), c: $("pCountry"), d: $("pDate") }; let page = 0; const PER = 50;
  PS.c.innerHTML = `<option value="">All</option>` + [...new Set(PR.rows.map((r) => r.c))].sort().map((v) => `<option>${esc(v)}</option>`).join("");
  PS.d.innerHTML = `<option value="">All</option>` + [...new Set(PR.rows.map((r) => r.d))].sort().map((v) => `<option value="${v}">${dLab(v)}</option>`).join("");
  function renderPress() {
    const q = PS.q.value.trim().toLowerCase();
    const rs = PR.rows.filter((r) => (!PS.c.value || r.c === PS.c.value) && (!PS.d.value || r.d === PS.d.value) &&
      (!q || r.h.toLowerCase().includes(q) || r.p.toLowerCase().includes(q))).sort((a, b) => b.r - a.r);
    const pages = Math.max(1, Math.ceil(rs.length / PER)); page = Math.min(page, pages - 1);
    const slice = rs.slice(page * PER, page * PER + PER);
    $("tPress").innerHTML = `<thead><tr><th>Date</th><th>Country</th><th>Publication</th><th>Headline</th><th class="num">Reach</th></tr></thead><tbody>` +
      slice.map((r) => `<tr><td>${dLab(r.d)}</td><td>${esc(r.c)}</td><td>${esc(r.p)}</td><td>${/^https?:\/\//.test(r.u) ? `<a href="${esc(r.u)}" target="_blank" rel="noopener noreferrer">${esc(r.h)}</a>` : esc(r.h)}</td><td class="num">${n0(r.r)}</td></tr>`).join("") + "</tbody>";
    $("pInfo").textContent = `${n0(rs.length)} articles · page ${page + 1} of ${pages}`;
  }
  PS.q.addEventListener("input", () => { page = 0; renderPress(); });
  PS.c.addEventListener("change", () => { page = 0; renderPress(); }); PS.d.addEventListener("change", () => { page = 0; renderPress(); });
  $("pPrev").addEventListener("click", () => { page = Math.max(0, page - 1); renderPress(); });
  $("pNext").addEventListener("click", () => { page++; renderPress(); });
  renderPress();

  // ---------- partners
  const MEDIA = ["Broadcast", "Online Press", "Broadcast News"], MLAB = ["Broadcast", "Online Press", "TV News"], MCOL = [C.a1, C.a2, C.a3];
  // single-series stacked bars: value split by media type per partner (3 segments, legend + table carry identity)
  (function stacked() {
    const host = $("cPartners"); const W = 720, rowH = 26, lw = 220, H = SP.length * rowH + 10; const s = svg(W, H);
    const mx = Math.max(...SP.map((x) => x.total_value)); const iw = W - lw - 80;
    SP.forEach((x, i) => {
      const y = 5 + i * rowH; let cx = lw;
      txt(s, lw - 8, y + rowH / 2 + 4, x.name.length > 32 ? x.name.slice(0, 31) + "…" : x.name, { anchor: "end", fill: C.ink });
      MEDIA.forEach((m, j) => { const v = (x.channels[m] || {}).value || 0; const w = iw * v / mx; if (w <= 0) return;
        el("rect", { x: cx, y: y + 4, width: Math.max(0, w - (w > 3 ? 2 : 0)), height: rowH - 8, fill: MCOL[j] }, s); cx += w; });
      txt(s, cx + 6, y + rowH / 2 + 4, usd(x.total_value), { anchor: "start", fill: C.ink, weight: 600 });
      const hit = el("rect", { x: 0, y, width: W, height: rowH, fill: "transparent" }, s); hit.style.cursor = "pointer";
      hover(hit, `<b>${esc(x.name)}</b><br>Total ${usd(x.total_value)}<br>` + MEDIA.map((m, j) => `${MLAB[j]}: ${usd((x.channels[m] || {}).value || 0)}`).join("<br>") + "<br><i>Click for detail</i>");
      hit.addEventListener("click", () => { $("pSel").value = i; renderPartner(); $("pSel").scrollIntoView({ behavior: "smooth", block: "center" }); });
    });
    host.replaceChildren(s);
    $("lPartners").innerHTML = MLAB.map((m, j) => `<span><i style="background:${MCOL[j]}"></i>${m}</span>`).join("");
  })();
  table($("tPartners"), [{ h: "Partner", key: "name" }, { h: "Exposure", key: "exposure_secs", num: 1, f: (v) => hms(v / 3600) },
    { h: "SIQ+", key: "siq", num: 1, f: (v) => (v ? v.toFixed(2) : "–") }, { h: "Value", key: "total_value", num: 1, f: (v) => usd(v), sort: 1 }],
    SP, ["Total", hms(SP.reduce((a, x) => a + x.exposure_secs, 0) / 3600), "", usd(R.sponsor_total, 2)]);

  $("pSel").innerHTML = SP.map((x, i) => `<option value="${i}">${esc(x.name)}</option>`).join("");
  $("pSel").addEventListener("change", renderPartner);
  function renderPartner() {
    const x = SP[+$("pSel").value];
    $("pPills").innerHTML = [["Brand Exposure", hms(x.exposure_secs / 3600)], ["Brand Exposure / Hr", x.exposure_per_hour || "–"], ["AVE", usd(x.ave, 1)],
      ["SIQ+", x.siq ? x.siq.toFixed(2) : "–"], ["Sponsor Value", usd(x.total_value, 2)]]
      .map(([k, v]) => `<div class="pill"><span>${k}</span><span>${v}</span></div>`).join("");
    const vals = MEDIA.map((m) => (x.channels[m] || {}).value || 0);
    const topI = vals.indexOf(Math.max(...vals));
    const top = x.top_assets[0];
    $("pText").innerHTML = `<p>${esc(x.name)} generated <b>${usd(x.total_value)}</b> in sponsor value from ${hms(x.exposure_secs / 3600)} of world-feed brand exposure (AVE ${usd(x.ave, 1)}).</p>
      <p>${MLAB[topI]} was the largest contributor at ${pct(vals[topI], vals.reduce((a, b) => a + b, 0))} of value.${top ? ` The most valuable placement was <b>${esc(top.k)}</b> (${usd(top.value)}).` : ""}</p>` +
      (x.note ? `<div class="flag">${esc(x.note)}</div>` : "");
    donut($("cPMedia"), MLAB, vals, MCOL, $("lPMedia"), { fmt: usd, center: usd(x.total_value, 1), centerSub: "total value" });
    const pm = x.press_markets.filter((p) => p.value > 0).slice(0, 8);
    if (pm.length) { $("hPMarket").textContent = "Online press value by market";
      hbars($("cPMarket"), pm.map((p) => p.k), pm.map((p) => p.value), { fmt: (v) => usd(v), w: 420, lw: 130, extra: (i) => `${n0(pm[i].n)} articles` }); }
    else { $("hPMarket").textContent = "Brand exposure by asset (seconds)"; const al = x.assets.filter((a) => a.secs).slice(0, 8);
      hbars($("cPMarket"), al.map((a) => a.k), al.map((a) => a.secs), { fmt: (v) => n0(v) + "s", w: 420, lw: 130 }); }
    const tv = x.assets.reduce((a, b) => a + b.value, 0);
    table($("tPAssets"), [{ h: "Asset", key: "k" }, { h: "Exposure", key: "secs", num: 1, f: (v) => hms(v / 3600) }, { h: "Per hr", key: "per_hour", f: (v) => v || "–" },
      { h: "AVE", key: "ave", num: 1, f: (v) => (v ? usd(v) : "–") }, { h: "Value", key: "value", num: 1, f: (v, r) => (v ? `${usd(v)} <span style="color:${C.muted}">(${pct(v, tv)})</span>` : "–"), sort: 1 }],
      x.assets.filter((a) => a.secs || a.value));
    table($("tPTop"), [{ h: "Placement", key: "k" }, { h: "SIQ+", key: "siq", num: 1, f: (v) => (v ? v.toFixed(2) : "–") },
      { h: "AVE", key: "ave", num: 1, f: (v) => usd(v) }, { h: "Sponsor value", key: "value", num: 1, f: (v) => usd(v), sort: 1 }], x.top_assets);
    if (!x.top_assets.length) $("tPTop").innerHTML = `<tbody><tr><td>No placement-level values recorded for this brand.</td></tr></tbody>`;
  }
  renderPartner();

  // ---------- appendix
  hbars($("cSource"), B.by_source.map((x) => x.k), B.by_source.map((x) => x.aud), { fmt: (v) => fm(v), extra: (i) => `${n0(B.by_source[i].n)} broadcasts` });
  const flagged = SP.filter((x) => x.note).map((x) => x.name);
  $("notes").innerHTML = `<ul>
    <li>Broadcast data covers every monitored programme (live, highlights, repeats) aired ${dLab(B.by_date[0].k)}–${dLab(B.by_date[B.by_date.length - 1].k)} 2026 across ${K.markets} markets.</li>
    <li>Cumulative audience is the sum of final programme audiences; viewer hours are total programme watch time.</li>
    <li>'Re-air' programmes are reported as Repeats. The 'Rated' flag was normalised (YES/Yes).</li>
    <li>Sponsor values come from each brand's report tab. Where a tab's headline figures did not reconcile with its media-source breakdown, the breakdown was used: ${esc(flagged.join(", ") || "none")}.</li>
    <li>Sponsor values are read from each brand's own tab; summary sheets such as SPONSOR VALUES and the '(2)' tabs are not used.</li>
    <li>Currency: ${esc(R.event.currency || "$")}.</li></ul>`;

  // nav highlight
  const links = [...document.querySelectorAll("nav.tabs a")];
  const obs = new IntersectionObserver((es) => es.forEach((e) => { if (e.isIntersecting) links.forEach((a) => a.classList.toggle("on", a.getAttribute("href") === "#" + e.target.id)); }), { rootMargin: "-40% 0px -55% 0px" });
  document.querySelectorAll("section").forEach((s) => obs.observe(s));
})();
