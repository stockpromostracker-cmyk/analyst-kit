/* Functions that fill a block: one formula instead of hundreds. Pure, no Office calls. Cells that cannot be worked out are "", reasons that concern the whole block are thrown. */
(function (root, make) { const C = typeof require === "function" && typeof module === "object" ? require("./core.js") : root.AKCore; if (typeof module === "object" && module.exports) module.exports = make(C); else root.AKBlocks = make(C); })(typeof self !== "undefined" ? self : globalThis, function (C) {
"use strict";
const isNum = C.isNum, need = (c, m) => { if (!c) throw new C.NA(m); }, blank = v => v === "" || v === null || v === undefined;
const grid = a => Array.isArray(a) ? a : [[a]], line = a => grid(a).flat(), opt = (v, d) => blank(v) || v === 0 && d === undefined ? d : v;
const mean = a => a.reduce((x, y) => x + y, 0) / a.length, median = a => { const s = [...a].sort((x, y) => x - y), n = s.length; return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2; }, sum = a => a.reduce((x, y) => x + y, 0);
const same = (a, b, w) => need(a.length === b.length && a[0].length === b[0].length, `${w} must have the same number of rows and columns`);
const pctRows = (labels, n) => { if (labels === true) return Array(n).fill(true); if (blank(labels) || labels === false || labels === 0) return Array(n).fill(false); const l = line(labels); need(l.length === n, `${l.length} labels for ${n} rows`); return l.map(x => String(x).includes("%")); };

/* a against b: % for levels, percentage points where the label has a % */
function diff(a, b, labels) {
  a = grid(a); b = grid(b); same(a, b, "the two blocks"); const pp = pctRows(labels, a.length);
  return a.map((r, i) => r.map((x, j) => { const y = b[i][j]; return !isNum(x) || !isNum(y) ? "" : pp[i] ? (x - y) * 100 : y ? (x - y) / Math.abs(y) : ""; }));
}
/* per metric: prints scored, how often mine was closer than consensus, average miss for both, which way mine leans, and the share within `within` */
function hitrate(mine, cons, act, labels, within) {
  mine = grid(mine); cons = grid(cons); act = grid(act); same(mine, cons, "your estimates and consensus"); same(mine, act, "your estimates and the actuals"); const pp = pctRows(labels, mine.length), w = blank(within) || within === 0 ? null : +within;
  return mine.map((r, i) => {
    const S = r.map((m, j) => [m, cons[i][j], act[i][j]]).filter(x => x.every(isNum) && (pp[i] || x[2] !== 0)); if (!S.length) return [0, "", "", "", ""].concat(w ? [""] : []);
    const d = (x, a) => pp[i] ? Math.abs(x - a) : Math.abs(x / a - 1), hi = S.filter(([m, , a]) => m > a).length, lo = S.filter(([m, , a]) => m < a).length;
    return [S.length, S.filter(([m, c, a]) => Math.abs(m - a) < Math.abs(c - a)).length / S.length, mean(S.map(([m, , a]) => d(m, a))), mean(S.map(([, c, a]) => d(c, a))), hi > S.length / 2 ? "High" : lo > S.length / 2 ? "Low" : "Mixed"].concat(w ? [S.filter(([m, , a]) => d(m, a) <= w).length / S.length] : []);
  });
}
/* a long table with one row per period, metric and snapshot (Revisions_History): the latest matching snapshot of each period counts. Columns are found by their headings. */
function trackrecord(tbl, metrics, snap, within) {
  const T = grid(tbl), H = T[0].map(x => String(x).trim().toLowerCase()), col = re => H.findIndex(h => re.test(h)), P = col(/^(period|quarter)$/), M = col(/^metric$/), L = col(/label/), N = col(/^snap(shot)? ?(#|no|number)/), E = col(/^(my )?estimate/), A = col(/^actual/), K = col(/^consensus/);
  need(P >= 0 && M >= 0 && E >= 0 && A >= 0, "the first row of the table must hold the headings Period, Metric, Estimate and Actual"); const want = blank(snap) ? "preview" : String(snap).trim().toLowerCase(), any = want === "last"; need(any || L >= 0, 'there is no column with snapshot labels: use "last"'); const pick = new Map(), w = blank(within) || within === 0 ? null : +within;
  T.slice(1).forEach((r, i) => { const m = String(r[M]).trim(); if (!m || !isNum(r[E]) || !isNum(r[A]) || !any && !String(r[L]).toLowerCase().includes(want)) return; if (!pick.has(m)) pick.set(m, new Map()); const q = pick.get(m), pk = (C.parsePeriod(r[P]) || {}).key || r[P], o = q.get(pk), n = N >= 0 && isNum(r[N]) ? r[N] : i; if (!o || n >= o.n) q.set(pk, { n, e: r[E], a: r[A], k: K >= 0 ? r[K] : "" }); });
  const list = blank(metrics) ? [...pick.keys()] : grid(metrics).flat().map(x => String(x).trim()), keys = new Map([...pick.keys()].map(k => [k.toLowerCase(), k])); need(list.length && pick.size, any ? "no rows with both an estimate and an actual" : `no row has both figures and a snapshot label with "${want}"`);
  const body = list.map(m => { const q = pick.get(keys.get(m.toLowerCase())), pp = m.includes("%"), S = q ? [...q.values()].filter(x => pp || x.a !== 0) : []; if (!S.length) return [m, 0, "", "", "", "", ...(w ? [""] : [])]; const miss = (x, a) => pp ? (x - a) * 100 : (x - a) / Math.abs(a), d = S.map(x => miss(x.e, x.a)), hi = d.filter(x => x > 0).length, lo = d.filter(x => x < 0).length, c = S.filter(x => isNum(x.k));
    return [m, S.length, mean(d.map(Math.abs)), mean(d), hi > S.length / 2 ? "High" : lo > S.length / 2 ? "Low" : "Mixed", c.length ? c.filter(x => Math.abs(x.e - x.a) < Math.abs(x.k - x.a)).length / c.length : "", ...(w ? [d.filter(x => Math.abs(x) <= (pp ? w * 100 : w)).length / S.length] : [])]; });
  return [["Metric", "Reports", "Average miss", "Average too high (+) or low (-)", "I tend to be", "Closer than consensus", ...(w ? ["Within " + +(w * 100).toFixed(2) + "%"] : [])], ...body];
}
/* change on the latest filled snapshot, the same in %, the first snapshot, change on that, and the net number of moves up */
function revtable(snaps, current, labels) {
  snaps = grid(snaps); const cur = line(current); need(cur.length === snaps.length, "the snapshots and the current column have different numbers of rows"); const pp = pctRows(labels, cur.length), sg = Math.sign;
  return snaps.map((s, i) => {
    const F = s.filter(isNum), c = cur[i]; if (!F.length) return ["", "", "", "", isNum(c) ? 0 : ""]; const last = F[F.length - 1], first = F[0]; if (!isNum(c)) return ["", "", first, "", ""];
    const d = (c - last) * (pp[i] ? 100 : 1), p = pp[i] || !last ? "" : (c - last) / Math.abs(last), k = p === "" ? "" : !first || sg(first) !== sg(c) || Math.abs((c - first) / Math.abs(first)) > 2 ? "n.m." : (c - first) / Math.abs(first);
    let n = sg(d); for (let j = 1; j < s.length; j++) if (isNum(s[j]) && isNum(s[j - 1])) n += sg(s[j] - s[j - 1]); return [d, p, first, k, n];
  });
}
/* where each wanted cell sits in the source: {r, c}, or the reason it is not there */
const key = v => { const p = C.toPeriod(v); return p ? p.key : String(v).trim().toLowerCase(); };
function tableMap(source, rows, periods) {
  const R = new Map(), K = new Map(); source.forEach((r, i) => { const k = String(r[0] ?? "").trim().toLowerCase(); if (i && k && !R.has(k)) R.set(k, i); }); source[0].forEach((v, j) => { if (j && !blank(v) && !R.has("\0" + j) && !K.has(key(v))) K.set(key(v), j); });
  return line(rows).map(l => line(periods).map(p => { if (blank(l) || blank(p)) return ""; const r = R.get(String(l).trim().toLowerCase()), c = K.get(key(p)); return r === undefined ? "no row" : c === undefined ? "no column" : { r, c }; }));
}
function table(source, rows, periods, missing, neg) {
  source = grid(source); need(source.length > 1 && source[0].length > 1, "the source needs labels in its first column and periods in its first row"); const m = blank(missing) || missing === 0 ? "" : missing;
  return tableMap(source, rows, periods).map(l => l.map(o => { if (typeof o === "string") return o; const v = source[o.r][o.c]; return blank(v) || C.isErr(v) || typeof v === "object" ? m : !blank(neg) && neg !== 0 && isNum(v) && v < 0 ? neg : v; }));
}
/* nine rows for one unit: sales, growth, organic, currency effect pp, contribution pp, share, two-year growth, comparison bar, EASY/NORMAL/HARD. Columns: the last `n` of the range */
function growthblock(sales, group, organic, n, easy, hard, zeros) {
  const s = line(sales), g = line(group), o = blank(organic) || organic === 0 ? [] : line(organic), W = s.length; n = blank(n) || n === 0 ? Math.max(1, W - 4) : Math.round(n); need(g.length === W, "the unit and the group have different lengths"); need(!o.length || o.length === W, "organic growth and sales have different lengths"); need(n >= 1 && n <= W, `asked for ${n} columns, the range has ${W}`);
  const lo = blank(easy) ? 0 : +easy, hi = blank(hard) || hard === 0 ? .1 : +hard, at = (a, c) => c >= 0 && isNum(a[c]) && (zeros === true || a[c] !== 0) ? a[c] : null, gr = (a, b) => a !== null && b ? a / b - 1 : "", out = Array.from({ length: 9 }, () => []);
  for (let c = W - n; c < W; c++) {
    const x = at(s, c), y = at(s, c - 4), yy = at(s, c - 12), G = at(g, c), G4 = at(g, c - 4), q = gr(x, y), org = isNum(o[c]) ? o[c] : "", bar = y && yy && y / yy > 0 ? Math.sqrt(y / yy) - 1 : "";
    [x === null ? "" : x, q, org, q !== "" && org !== "" ? (q - org) * 100 : "", x !== null && y !== null && G4 ? (x - y) / G4 * 100 : "", x !== null && G ? x / G : "", gr(x, at(s, c - 8)), bar, bar === "" ? "" : bar < lo ? "EASY" : bar > hi ? "HARD" : "NORMAL"].forEach((v, i) => out[i].push(v));
  } return out;
}
/* value per share for each WACC (across) and terminal margin (down) */
function dcfgrid(fcff, sales, margin, years, waccs, margins, growth, tax, netdebt, shares, left) {
  let F = line(fcff), S = line(sales), M = line(margin), Y = line(years); need([F, S, M].every(a => a.length === Y.length), "free cash flow, sales, margin and years must cover the same columns");
  const i0 = F.findIndex(isNum), i1 = F.length - [...F].reverse().findIndex(isNum); need(i0 >= 0, "no cash flows in the range"); [F, S, M, Y] = [F, S, M, Y].map(a => a.slice(i0, i1)); const n = Y.length, T = n - 1;   // empty years before and after the forecast are skipped
  need([...F, ...Y, S[T], M[T], growth, tax, netdebt, shares].every(isNum), "a figure is missing: every year needs a cash flow, and growth, tax, net debt and shares must be numbers"); need(shares > 0, "shares must be above zero");
  need(Y.every((y, i) => !i || y === Y[i - 1] + 1), "the years must follow each other"); const a = blank(left) || left === 0 ? 1 : +left; need(a > 0 && a <= 1, "the part of the first year that is left must be between 0 and 1");
  return line(margins).map(m => line(waccs).map(w => { if (!isNum(m) || !isNum(w)) return ""; if (w <= growth) return "n.m."; const pv = sum(F.map((x, i) => (i ? x : x * a) * (1 + w) ** -(i + a))), t = F[T] + S[T] * (m - M[T]) * (1 - tax); return (pv + t * (1 + growth) / (w - growth) * (1 + w) ** -(T + a) - netdebt) / shares; }));
}
/* three rows: change in growth, threshold (k robust deviations of the last eight changes, at least `floor`), ACCEL / DECEL */
function signal(growth, k, floor, n) {
  const g = line(growth), W = g.length, K = blank(k) || k === 0 ? 1.5 : +k, fl = blank(floor) || floor === 0 ? .02 : +floor, N = blank(n) || n === 0 ? W : Math.round(n); need(N >= 1 && N <= W, `asked for ${n} columns, the range has ${W}`);
  const d = g.map((x, i) => i && isNum(x) && isNum(g[i - 1]) ? x - g[i - 1] : null), th = i => { const l = d.slice(Math.max(0, i - 8), i); if (l.length < 8 || l.some(x => x === null)) return fl; const m = median(l); return Math.max(fl, K * 1.4826 * median(l.map(x => Math.abs(x - m)))); };
  const out = [[], [], []]; for (let i = W - N; i < W; i++) { const x = d[i], t = th(i), p = i ? d[i - 1] : null, q = i ? th(i - 1) : fl; out[0].push(x === null ? "" : x); out[1].push(t); out[2].push(x === null ? "" : x >= t ? (p !== null && p >= q ? "ACCEL 2Q+" : "ACCEL") : x <= -t ? (p !== null && p <= -q ? "DECEL 2Q+" : "DECEL") : "—"); } return out;
}
/* growth over `years` that the enterprise value pays for; no value created after that */
function pricedin(ev, nopat, roic, wacc, years) {
  need([ev, nopat, roic, wacc, years].every(isNum), "all five must be numbers"); need(nopat > 0 && roic > 0 && wacc > 0 && years >= 1, "profit, return, WACC and years must be above zero");
  const EV = g => { const q = (1 + g) / (1 + wacc), a = Math.abs(q - 1) < 1e-9 ? years : q * (1 - q ** years) / (1 - q); return nopat * (1 - g / roic) * a + nopat * (1 + g) ** years / wacc / (1 + wacc) ** years; };
  let lo = -.5, hi = 1; need(roic > wacc, "growth adds no value when the return is not above the WACC, so the price cannot say which growth it needs"); need(EV(lo) <= ev && EV(hi) >= ev, EV(hi) < ev ? "the price asks for more than 100% growth a year" : "the price is below the value at -50% growth a year"); for (let i = 0; i < 100; i++) { const m = (lo + hi) / 2; if (EV(m) < ev) lo = m; else hi = m; } return (lo + hi) / 2;
}
/* price move, estimate move, multiple move, and the share of the price move that the estimates and the multiple explain (in logs, so the two add up to 100%) */
function attrib(p0, p1, e0, e1) {
  need([p0, p1, e0, e1].every(isNum), "all four must be numbers"); need(p0 > 0 && p1 > 0, "prices must be above zero"); need(e0 > 0 && e1 > 0, "not meaningful when an estimate is zero or negative"); const p = p1 / p0 - 1, s = Math.abs(p) < .005 ? "" : Math.log(e1 / e0) / Math.log(p1 / p0); return [[p, e1 / e0 - 1, p1 / e1 / (p0 / e0) - 1, s, s === "" ? "" : 1 - s]];
}
/* what today's holders paid: each day's volume, worn down by the turnover since. Shares and float in the same unit */
const nice = x => { const k = 10 ** Math.floor(Math.log10(x)), m = x / k; return (m < 1.5 ? 1 : m < 3.5 ? 2 : m < 7.5 ? 5 : 10) * k; };
function costbasis(dates, vwap, volume, float, price, output, bin, years, placings) {
  const D = line(dates), P = line(vwap), Q = line(volume), n = D.length; need(P.length === n && Q.length === n, "dates, prices and volumes have different lengths"); need(isNum(float) && float > 0, "the float must be above zero, in the same unit as the volume"); need(isNum(price) && price > 0, "the current price must be above zero");
  const what = String(blank(output) || output === 0 ? "summary" : output).toLowerCase(); need(["summary", "bins", "held", "turnover", "chart", "years"].includes(what), 'output is "summary", "bins", "years", "held", "turnover" or "chart"'); const q = Q.map(x => isNum(x) ? x : 0), p = P.map(x => isNum(x) && x > 0 ? x : 0); need(p.some((x, i) => x && q[i]), "no day has both a price and a volume");
  const ln = q.map(x => x / float < 1 ? Math.log(1 - x / float) : 0), cum = []; let c = 0; for (const x of ln) cum.push(c += x); const held = q.map((x, i) => x * Math.exp(c - cum[i])); if (what === "held") return held.map((x, i) => [isNum(D[i]) ? x : ""]);
  const iss = blank(placings) || placings === 0 ? [] : grid(placings).filter(r => isNum(r[1]) && isNum(r[2]) && (r.length < 4 || String(r[3]).toUpperCase() === "Y")).map(r => ({ a: r[1], p: r[2] })), isu = sum(iss.map(x => x.a)), raw = sum(held), f = Math.max(0, float - isu) / raw, pool = raw * f + isu;
  if (what === "turnover") { let s = 0; return q.map((x, i) => { s += x - (i >= 60 ? q[i - 60] : 0); return [isNum(D[i]) ? D[i] : "", i < 59 ? "" : s / float]; }); }
  const share = t => (sum(held.map((h, i) => p[i] && t(p[i]) ? h : 0)) * f + sum(iss.map(x => t(x.p) ? x.a : 0))), avg = (sum(held.map((h, i) => h * p[i])) * f + sum(iss.map(x => x.a * x.p))) / pool;
  const w = blank(bin) || bin === 0 ? nice(price / 10) : +bin; need(w > 0, "the band width must be above zero"); const used = p.filter((x, i) => x && q[i]).concat(iss.map(x => x.p)), b0 = Math.floor(used.reduce((a, b) => Math.min(a, b)) / w + 1e-9), nb = Math.floor(used.reduce((a, b) => Math.max(a, b)) / w + 1e-9) - b0 + 1; need(nb <= 500, `bands of ${w} give ${nb} rows; use a wider band`);
  const B = Array(nb).fill(0), put = (x, a) => { B[Math.min(nb - 1, Math.max(0, Math.floor(x / w + 1e-9) - b0))] += a; }; p.forEach((x, i) => { if (x && q[i]) put(x, held[i] * f); }); iss.forEach(x => put(x.p, x.a)); const run = []; let k = 0; for (const x of B) run.push((k += x) / pool);
  const pc = t => (b0 + Math.max(0, run.findIndex(x => x > t))) * w + w / 2, mid = pc(.5); if (what === "bins") return B.map((x, i) => [(b0 + i) * w, `${((b0 + i) * w).toFixed(2)} – ${((b0 + i + 1) * w).toFixed(2)}`, x, x / pool, run[i]]);
  if (what === "chart") return D.map((d, i) => [isNum(d) ? d : "", p[i] || "", avg, mid, price]); const yr = d => new Date(Date.UTC(1899, 11, 30) + d * 864e5).getUTCFullYear(), last = D.filter(isNum).reduce((a, b) => Math.max(a, b)), Y0 = yr(last) - (blank(years) || years === 0 ? 10 : Math.round(years)) + 0;
  if (what === "years") { const m = new Map([["Before " + Y0, 0]]); for (let y = Y0; y <= yr(last); y++) m.set(y, 0); held.forEach((h, i) => { if (!isNum(D[i])) return; const y = yr(D[i]), z = y < Y0 ? "Before " + Y0 : y; m.set(z, m.get(z) + h * f); }); return [...m].map(([y, a]) => [y, a, a / pool]); }
  const l60 = q.slice(-60), age = sum(held.map((h, i) => isNum(D[i]) ? h * (last - D[i]) : 0)) / raw;
  return [["Average cost", avg], ["Median cost", mid], ["Cheapest quarter paid below", pc(.25)], ["Dearest quarter paid above", pc(.75)], ["Share of the float under water", share(x => x > price) / pool], ["Share within 10% of the price", share(x => x >= price * .9 && x <= price * 1.1) / pool], ["Price against average cost", price / avg - 1], ["Days for half the float to turn over", Math.log(2) / mean(q.map(x => x / float))], ["Average age of a holding, days", age], ["Average daily volume, 60 days", mean(l60)], ["Trading days read", D.filter(isNum).length]];
}
return { trackrecord, diff, hitrate, revtable, table, tableMap, growthblock, dcfgrid, signal, pricedin, attrib, costbasis };
});
