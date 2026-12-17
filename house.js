/* House style for tables and charts: Redeye. k = what excel.js lends. Rules: the Redeye table and chart format. */
window.AKHouse = k => {
"use strict";
const { say, plural } = UI, C = AKCore, { xl, changed, splitAddr, need, CHUNK } = k;
const LOOK = {
  red: { name: "Redeye", s: ["#DE4147", "#70708F", "#A9A9BC", "#236FE7", "#93191E", "#372730"], total: "#372730", font: "Arial", text: "#24242E", grid: "#DCDCDC", close: "#BFBFBF", fc: "#F4F4F4" }
};
const pct = l => /%|\bmargin\b|\bgrowth\b|marginal|tillväxt/i.test(l), general = f => /^(General|Standard)$/i.test(f);

async function table(id) {
  const T = C.THEMES[id], L = LOOK[id];
  await xl(async ctx => {
    const r = ctx.workbook.getSelectedRange(); r.load("rowCount,columnCount,values,address,numberFormat"); await ctx.sync(); const R = r.rowCount, W = r.columnCount; if (R < 2) throw new Error("Select the whole table, header row included."); if (R * W > CHUNK) throw new Error("The selection is too large for a table.");
    const g = r.getCellProperties({ format: { font: { color: true, bold: true, italic: true, name: true }, fill: { color: true }, horizontalAlignment: true, borders: { color: true, style: true, weight: true } } }); await ctx.sync(); const V = r.values, nf0 = r.numberFormat.map(x => [...x]), full = x => x.filter(v => v !== "").length;
    const line = (q, edge, c) => { const b = q.format.borders.getItem(edge); b.style = "Continuous"; b.weight = "Thin"; b.color = c; }, band = full(V[0]) <= 1 && W > 2 && full(V[1]) > 1 && !V[1].slice(1).some(v => C.isNum(v) && !C.toPeriod(v)), hr = band ? 1 : 0;   // a title line over the period row
    r.format.font.name = T.font; r.format.font.color = "#000000"; r.format.fill.clear(); ["EdgeTop", "EdgeBottom", "InsideHorizontal"].forEach(e => line(r, e, L.grid)); line(r, "EdgeBottom", L.close); ["EdgeLeft", "EdgeRight", "InsideVertical"].forEach(e => { if (e !== "InsideVertical" || W > 1) r.format.borders.getItem(e).style = "None"; });
    if (L.alt) for (let i = hr + 2; i < R; i += 2) r.getRow(i).format.fill.color = L.alt;
    const est = V[hr].map((v, c) => { const p = c && C.toPeriod(v); return !!(p && p.est); }); if (L.fc) est.forEach((e, c) => { if (e) for (let i = hr; i < R; i++) r.getCell(i, c).format.fill.color = L.fc; });
    const nf = nf0.map(x => [...x]); let n = 0; V.forEach((v, i) => { if (i <= hr) return; const p = pct(String(v[0])); r.getRow(i).format.font.italic = p; v.forEach((x, c) => { if (c && C.isNum(x) && general(nf[i][c])) { nf[i][c] = p && Math.abs(x) < 5 ? "0.0%" : "#,##0.0"; n++; } }); }); if (n) r.numberFormat = nf;
    for (let c = 0; c < W; c++) r.getColumn(c).format.horizontalAlignment = c > 0 && V.slice(hr + 1).some(v => C.isNum(v[c])) ? "Right" : "Left";
    if (band) { r.getRow(1).format.font.bold = true; line(r.getRow(1), "EdgeBottom", L.close); } const h = r.getRow(0); h.format.fill.color = "#" + T.band; h.format.font.color = "#FFFFFF"; h.format.font.bold = true; h.format.font.italic = false;
    await ctx.sync(); const a = splitAddr(r.address), back = g.value.map(row => row.map(({ format: { fill, ...f } }) => ({ format: !fill || /^#FFFFFF$/i.test(fill.color || "#FFFFFF") ? f : { ...f, fill } })));   // no fill is reported as white; writing white back would hide the gridlines
    changed(`${L.name} table${est.some(Boolean) && L.fc ? ", forecasts in grey" : ""}.`, () => xl(async c2 => { const q = c2.workbook.worksheets.getItem(a.sheet).getRange(a.ref); q.format.fill.clear(); q.setCellProperties(back); if (n) q.numberFormat = nf0; await c2.sync(); }));
  });
}

/* the colour a series has now: a fill for columns, a line for lines */
async function shade(ctx, s) { try { if (/Column|Bar|Area/.test(s.chartType)) { const o = s.format.fill.getSolidColor(); await ctx.sync(); return o.value || ""; } s.format.line.load("color"); await ctx.sync(); return s.format.line.color || ""; } catch (e) { return ""; } }
/* which template a chart was made in, judged by its first series */
async function which(ctx, ch) { ch.series.load("items/name,items/chartType"); await ctx.sync(); if (!ch.series.items.length) return null; const c = (await shade(ctx, ch.series.items[0])).toUpperCase(); return Object.keys(LOOK).find(k => LOOK[k].s.slice(0, 2).some(x => x.toUpperCase() === c)) || null; }
const restore = async (ctx, ch, was) => { for (const [get, old] of was) try { const o = get(ch); if (typeof old === "string") o.setSolidColor(old); else Object.entries(old).forEach(([p, v]) => { if (v !== null && v !== undefined && v !== "") o[p] = v; }); await ctx.sync(); } catch (e) { /* this chart type has no such setting */ } };
/* one chart; returns what is needed to put it back, as paths from the chart, since the undo runs in a new session with Excel. Each group is synced alone: a chart type that lacks a property must not stop the rest. */
async function dress(ctx, ch, L, from = 0) {                              // from: only the series added after that number, and what they change for the axes
  const was = [], safe = async f => { try { await f(); await ctx.sync(); return true; } catch (e) { return false; } };
  const put = async (get, props) => safe(async () => { const o = get(ch), k = Object.keys(props); o.load(k.join(",")); await ctx.sync(); const old = Object.fromEntries(k.map(x => [x, o[x]])); k.forEach(x => { o[x] = props[x]; }); await ctx.sync(); was.push([get, old]); });
  ch.series.load("items/name,items/chartType,items/axisGroup"); await ctx.sync(); const S = ch.series.items, type = s => s.chartType, line = s => /Line/.test(type(s)) && !/^XY/.test(type(s)), col = s => /Column|Bar|Area/.test(type(s)); if (!S.length) return null; if (S.some(s => /Pie|Doughnut|Sunburst|Treemap|Waterfall|Funnel|Histogram|Pareto|Box|Map/.test(type(s)))) return null;
  if (!from) { await put(c => c.title, { visible: false }); await put(c => c.format.font, { name: L.font, size: 10, color: L.text }); await put(c => c.legend, { position: "Bottom" }); if (S.length === 1) await put(c => c.legend, { visible: false }); } else if (from === 1 && S.length > 1) await put(c => c.legend, { visible: true, position: "Bottom" });
  const stacked = S.some(s => /Stacked/.test(type(s))), colour = []; let i = 0; S.forEach(s => colour.push(stacked && line(s) && s.axisGroup === "Primary" ? L.total : L.s[i++ % L.s.length]));
  if (from) { const used = new Set(); for (let j = 0; j < from; j++) { colour[j] = await shade(ctx, S[j]) || colour[j]; used.add(String(colour[j]).toUpperCase()); } for (let j = from; j < S.length; j++) { colour[j] = L.s.find(c => !used.has(c.toUpperCase())) || L.s[j % L.s.length]; used.add(colour[j].toUpperCase()); } }
  for (let j = from; j < S.length; j++) {
    const s = S[j], c = colour[j], at = x => x.series.getItemAt(j); if (col(s)) await safe(async () => { const o = s.format.fill.getSolidColor(); await ctx.sync(); const b = o.value; s.format.fill.setSolidColor(c); await ctx.sync(); if (b) was.push([x => at(x).format.fill, b]); });
    else await put(x => at(x).format.line, { color: c, weight: 1.5 }); if (/Markers|XY/.test(type(s))) await put(at, { markerBackgroundColor: c, markerForegroundColor: c }); if (line(s) && L === LOOK.red) await put(at, { smooth: true });
    if (/Clustered|Stacked/.test(type(s)) && L === LOOK.red && S.length > 1) await put(at, { gapWidth: stacked || S.filter(col).length > 2 ? 150 : 219 });
    let has = false; await safe(async () => { s.load("hasDataLabels"); await ctx.sync(); has = s.hasDataLabels; }); if (has) await put(x => at(x).dataLabels.format.font, { color: line(s) ? (C.lum(c.slice(1)) < 140 ? c : L.text) : stacked && C.lum(c.slice(1)) < 140 ? "#FFFFFF" : L.text });
  }
  const two = S.length === 2 && S[0].axisGroup !== S[1].axisGroup, own = g => two ? colour[S.findIndex(s => s.axisGroup === g)] : "#000000";   // two series on two axes: each axis takes the colour of its series
  const axis = async (a, c, grid) => { await put(x => a(x).format.font, { color: c, size: 9 }); await put(x => a(x).format.line, { color: c }); await put(a, { majorTickMark: "Cross" }); if (grid) { await put(x => a(x).majorGridlines, { visible: true }); await put(x => a(x).majorGridlines.format.line, { color: L.grid }); } };
  if (!from || two) await axis(x => x.axes.valueAxis, own("Primary"), !from); if (!from) await axis(x => x.axes.categoryAxis, "#000000"); if (S.some(s => s.axisGroup === "Secondary")) await axis(x => x.axes.getItem("Value", "Secondary"), own("Secondary"));
  return was.reverse();
}
async function run(id, pick) {
  const L = LOOK[id], undo = []; let left = 0; await xl(async ctx => {
    const l = await pick(ctx); l.forEach(ch => { ch.load("name"); ch.worksheet.load("name"); }); await ctx.sync(); for (const ch of l) { const was = await dress(ctx, ch, L); if (was) undo.push({ sheet: ch.worksheet.name, name: ch.name, was }); else left++; } if (!undo.length) return say("Pie charts and other special charts are left as they are.");
    changed(`${plural(undo.length, "chart")} in ${L.name} style${left ? `; ${left} of a special type left alone` : ""}.`, () => xl(async c2 => { for (const u of undo) { const ch = c2.workbook.worksheets.getItem(u.sheet).charts.getItem(u.name); await restore(c2, ch, u.was); } }));
  });
}
const chart = id => run(id, async ctx => [await need(ctx)]);
const sheet = id => run(id, async ctx => { const c = ctx.workbook.worksheets.getActiveWorksheet().charts; c.load("items/name"); await ctx.sync(); if (!c.items.length) throw new Error("There is no chart on this sheet."); return c.items; });
/* the Look card: one setting at a time, each with its way back. w: [what, series number, value] */
const tint = (c, k = .55) => "#" + [1, 3, 5].map(i => Math.round(parseInt(c.slice(i, i + 2), 16) * (1 - k) + 255 * k).toString(16).padStart(2, "0")).join("").toUpperCase();
async function tweak(w, v, i) {
  let at, was = [], text = "", redo = null; await xl(async ctx => {
    const ch = await need(ctx); ch.load("name"); ch.worksheet.load("name"); ch.series.load("items/name,items/chartType,items/axisGroup"); await ctx.sync(); at = { sheet: ch.worksheet.name, name: ch.name }; const S = ch.series.items, s = S[i], line = x => /Line|XY/.test(x.chartType), col = x => /Column|Bar|Area/.test(x.chartType), gone = () => { throw new Error("The chart has changed. Click it again."); };
    const put = async (get, p) => { const o = get(ch), k = Object.keys(p); o.load(k.join(",")); await ctx.sync(); const old = Object.fromEntries(k.map(x => [x, o[x]])); k.forEach(x => { o[x] = p[x]; }); await ctx.sync(); was.unshift([get, old]); return old; }, SI = x => x.series.getItemAt(i);
    const axes = [["Primary", x => x.axes.valueAxis], ...(S.some(x => x.axisGroup === "Secondary") ? [["Secondary", x => x.axes.getItem("Value", "Secondary")]] : [])];
    if (i !== undefined && !s) gone();
    if (w === "colour") { if (col(s)) { const b = await shade(ctx, s); s.format.fill.setSolidColor(v); await ctx.sync(); if (b) was.unshift([x => SI(x).format.fill, b]); } else await put(x => SI(x).format.line, { color: v }); if (/Markers|XY/.test(s.chartType)) await put(SI, { markerBackgroundColor: v, markerForegroundColor: v }); text = `${s.name} has a new colour.`; }
    else if (w === "smooth") { if (!line(s)) throw new Error("Only lines can be smooth."); s.load("smooth"); await ctx.sync(); const on = !s.smooth; await put(SI, { smooth: on }); text = `${s.name} is ${on ? "smooth" : "straight between the points"}.`; }
    else if (w === "thick") { if (!line(s)) throw new Error("This is for lines. Use Wider columns under Look."); s.format.line.load("weight"); await ctx.sync(); const l = [.75, 1.5, 2.25, 3], n = l.find(x => x > s.format.line.weight + .01) || l[0]; await put(x => SI(x).format.line, { weight: n }); text = `${s.name}: line ${n} pt.`; }
    else if (w === "dash") { if (!line(s)) throw new Error("This is for lines."); s.format.line.load("lineStyle"); await ctx.sync(); const n = /Dash|Dot/.test(s.format.line.lineStyle) ? "Continuous" : "Dash"; await put(x => SI(x).format.line, { lineStyle: n }); text = `${s.name}: ${n === "Dash" ? "dashed" : "solid"} line.`; }
    else if (w === "dots") { if (!line(s)) throw new Error("This is for lines."); s.load("markerStyle"); await ctx.sync(); const on = /^None$/i.test(s.markerStyle) || s.chartType === "Line" && /^Automatic$/i.test(s.markerStyle), c = await shade(ctx, s); await put(SI, on ? { markerStyle: "Circle", markerSize: 5, ...(c ? { markerBackgroundColor: c, markerForegroundColor: c } : {}) } : { markerStyle: "None" }); text = `${s.name}: points ${on ? "shown" : "hidden"}.`; }
    else if (w === "labels") { s.load("hasDataLabels"); await ctx.sync(); const on = !s.hasDataLabels; await put(SI, { hasDataLabels: on }); if (on) { const c = await shade(ctx, s); try { const l = s.dataLabels; l.showValue = true; l.format.font.size = 9; if (line(s) && c && C.lum(c.slice(1)) < 170) l.format.font.color = c; await ctx.sync(); } catch (e) { /* labels without own font */ } } text = `${s.name}: values ${on ? "shown" : "hidden"}.`; }
    else if (w === "axes") { for (const [g, get] of axes) { const f = S.find(x => x.axisGroup === g), c = v ? f && await shade(ctx, f) : "#000000"; if (!c) continue; await put(x => get(x).format.font, { color: c }); await put(x => get(x).format.line, { color: c }); } text = v ? "Each axis has the colour of its first series." : "The axes are black."; }
    else if (w === "grid") { const g = ch.axes.valueAxis.majorGridlines; g.load("visible"); await ctx.sync(); const on = !g.visible; await put(x => x.axes.valueAxis.majorGridlines, { visible: on }); text = `Gridlines ${on ? "shown" : "hidden"}.`; }
    else if (w === "legend") { await put(x => x.legend, v === "none" ? { visible: false } : { visible: true, position: v }); text = v === "none" ? "Legend hidden." : `Legend: ${v.toLowerCase()}.`; }
    else if (w === "number") { const [g, get] = axes.find(x => x[0] === i) || [], get2 = get || axes[+(v[0] === "2") && axes.length - 1][1]; await put(get2, { numberFormat: v.slice(2) }); text = `Axis numbers: ${v.slice(2).replace(/["\\]/g, "")}.`; }
    else if (w === "zero") { const a = axes[0][1](ch); a.load("minimum"); await ctx.sync(); await put(axes[0][1], { minimum: 0 }); text = "The first axis starts at zero."; }
    else if (w === "gap") { const k = S.findIndex(x => /Column|Bar/.test(x.chartType)); if (k < 0) throw new Error("There are no columns in the chart."); S[k].load("gapWidth"); await ctx.sync(); const n = Math.min(400, Math.max(20, Math.round(S[k].gapWidth * (v > 0 ? .65 : 1.5)))); await put(x => x.series.getItemAt(k), { gapWidth: n }); text = `Columns ${v > 0 ? "wider" : "narrower"}.`; }
    else if (w === "size") { const [a, b] = v; await put(x => x, { width: a, height: b }); text = `Size ${(a / 28.35).toFixed(1)} x ${(b / 28.35).toFixed(1)} cm.`; }
    else if (w === "forecast") { let n = 0; const back = []; for (let k = 0; k < S.length; k++) { if (!/Column|Bar/.test(S[k].chartType)) continue; const c = await shade(ctx, S[k]), q = S[k].getDimensionValues("Categories"); await ctx.sync(); if (!/^#/.test(c)) continue; q.value.forEach((l, j) => { const p = C.parsePeriod(l); if (p && p.est) { S[k].points.getItemAt(j).format.fill.setSolidColor(tint(c)); back.push([x => x.series.getItemAt(k).points.getItemAt(j).format.fill, c]); n++; } }); } await ctx.sync(); if (!n) throw new Error("No column has a label that ends in E or F."); was = back; text = `${plural(n, "estimate")} in a lighter shade. Do it again when the chart moves on.`; }
    else throw new Error("unknown setting");
  });
  changed(text, () => xl(async c2 => restore(c2, c2.workbook.worksheets.getItem(at.sheet).charts.getItem(at.name), was)));
}
/* a new chart from the selected rows, in the template from the start. Ratios become a line on the second axis. */
const small = (a, b) => { const m = l => Math.max(0, ...l.filter(C.isNum).map(Math.abs)); return m(a) <= 2 && m(b) > 20 * Math.max(m(a), .01) && m(b) > 5; };
async function make(id, blocks) {
  let at; await xl(async ctx => {
    const r = ctx.workbook.getSelectedRange(), ws = ctx.workbook.worksheets.getActiveWorksheet(); r.load("rowIndex,rowCount,columnIndex,columnCount"); ws.load("name"); const { out } = await blocks(ctx, [ws]); const b = out[0]; if (!b) throw new Error("The sheet is empty.");
    let rows = []; for (let i = r.rowIndex; i < Math.min(r.rowIndex + r.rowCount, b.top + b.values.length); i++) rows.push(i - b.top); const h = C.findHeader(b.values, Math.max(0, rows[0])) || C.findHeader(b.values); if (!h) throw new Error("There are no period labels above the selection (2025, Q3 2025, 2025/3A …)."); rows = rows.filter(i => i !== h.row && i >= 0 && b.values[i].some(C.isNum) && h.periods.some((p, c) => p && C.isNum(b.values[i][c])));
    if (!rows.length) throw new Error("Select one or more rows with figures."); if (rows.length > 8) throw new Error("Select eight rows at most."); let P = h.periods.map((p, c) => p ? c : -1).filter(c => c >= 0); if (r.columnCount > 1) { const s = P.filter(c => c + b.left >= r.columnIndex && c + b.left < r.columnIndex + r.columnCount); if (s.length > 1) P = s; } P = P.filter(c => rows.some(i => C.isNum(b.values[i][c])));
    const runs = []; P.forEach(c => { const l = runs[runs.length - 1]; if (l && c === l[l.length - 1] + 1) l.push(c); else runs.push([c]); }); const run = runs.sort((a, c) => c.length - a.length)[0]; if (!run || run.length < 2) throw new Error("The periods are not next to each other, so one chart cannot show them."); const rg = i => ws.getRangeByIndexes(i + b.top, run[0] + b.left, 1, run.length), V = i => run.map(c => b.values[i][c]);
    const big = rows.reduce((m, i) => Math.max(m, ...V(i).filter(C.isNum).map(Math.abs)), 0), low = rows.map(i => rows.length > 1 && small(V(i), [big])), ch = ws.charts.add("ColumnClustered", rg(rows[0]), "Rows"); ch.load("name"); ch.series.load("items/name"); await ctx.sync(); const S = [ch.series.items[0]]; rows.slice(1).forEach(() => S.push(ch.series.add("x")));
    rows.forEach((i, k) => { S[k].setValues(rg(i)); S[k].setXAxisValues(rg(h.row)); S[k].name = (C.labelOf(b.values[i]) || `Row ${i + b.top + 1}`).slice(0, 80); }); await ctx.sync(); rows.forEach((i, k) => { if (low[k] || rows.length === 1 && /%|margin|growth/i.test(C.labelOf(b.values[i]))) { S[k].chartType = "Line"; if (low[k]) S[k].axisGroup = "Secondary"; } }); await ctx.sync();
    ch.setPosition(ws.getRangeByIndexes(rows[rows.length - 1] + b.top + 2, Math.max(0, r.columnIndex), 1, 1)); ch.width = 440; ch.height = 230; await ctx.sync(); await dress(ctx, ch, LOOK[id]); const pct = i => V(i).filter(C.isNum).every(x => Math.abs(x) <= 2); try { if (low.some(Boolean)) ch.axes.getItem("Value", "Secondary").numberFormat = "0%"; ch.axes.valueAxis.numberFormat = rows.filter((_, k) => !low[k]).every(pct) ? "0%" : "#,##0"; await ctx.sync(); } catch (e) { /* the axis keeps the format of the cells */ } ch.activate(); await ctx.sync(); at = { sheet: ws.name, name: ch.name, n: rows.length };
  });
  changed(`New ${LOOK[id].name} chart with ${plural(at.n, "series", "series")}.`, () => xl(async c2 => { c2.workbook.worksheets.getItem(at.sheet).charts.getItem(at.name).delete(); await c2.sync(); })); return at;
}
return { table, chart, sheet, dress, which, restore, tweak, make, small, LOOK };
};
