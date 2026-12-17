/* Excel pane, ribbon commands and shortcuts. One shared runtime: this page also runs the custom functions. */
(function () {
"use strict";
const { $, $$, esc, icn, say, act, post, load, ago, plural } = UI, C = AKCore;
const MAC = /Mac/i.test(navigator.platform || navigator.userAgent), LIMIT = 150000, CHUNK = 20000;
const store = { get: k => { try { return localStorage.getItem("ak." + k) || ""; } catch { return ""; } }, set: (k, v) => { try { localStorage.setItem("ak." + k, v); } catch { /* private mode */ } } };
const xl = fn => Excel.run(fn);

// ---------- undo: Excel's own undo does not always cover add-ins, so each change keeps its way back ----------
const undo = [];
function changed(text, back) { undo.push(back); if (undo.length > 10) undo.shift(); say(text, { undo: () => act(async () => { const f = undo.pop(); if (f) { await f(); say("Undone"); } }) }); }

// ---------- reading ----------
async function blocks(ctx, sheets) {                                       // used ranges as {name, formulas, values, top, left}; very large sheets are named, not read
  const us = sheets.map(ws => { const u = ws.getUsedRangeOrNullObject(true); u.load("rowIndex,columnIndex,rowCount,columnCount"); return u; }); await ctx.sync();
  const out = [], skipped = [];
  for (let i = 0; i < sheets.length; i++) {
    const u = us[i]; if (u.isNullObject) continue;
    if (u.rowCount * u.columnCount > LIMIT) { skipped.push(sheets[i].name); continue; }
    const step = Math.max(1, Math.floor(CHUNK / u.columnCount)), b = { name: sheets[i].name, top: u.rowIndex, left: u.columnIndex, formulas: [], values: [] };
    for (let r = 0; r < u.rowCount; r += step) { const p = sheets[i].getRangeByIndexes(u.rowIndex + r, u.columnIndex, Math.min(step, u.rowCount - r), u.columnCount); p.load("formulas,values"); await ctx.sync(); b.formulas.push(...p.formulas); b.values.push(...p.values); }
    out.push(b);
  }
  return { out, skipped };
}
async function selection(ctx) {                                            // selected areas, cut to the used range when whole rows or columns are selected
  const a = ctx.workbook.getSelectedRanges().areas; a.load("items/rowCount,items/columnCount,items/rowIndex,items/columnIndex"); await ctx.sync();
  const big = a.items.some(r => r.rowCount * r.columnCount > CHUNK); if (!big) return a.items;
  const ws = ctx.workbook.worksheets.getActiveWorksheet(), u = ws.getUsedRangeOrNullObject(true), cut = a.items.map(r => r.getIntersectionOrNullObject(u)); cut.forEach(r => r.load("rowCount,columnCount,rowIndex,columnIndex")); u.load("address"); await ctx.sync();
  if (u.isNullObject) throw new Error("The sheet is empty.");
  const ok = cut.filter(r => !r.isNullObject); if (ok.reduce((n, r) => n + r.rowCount * r.columnCount, 0) > LIMIT) throw new Error("The selection is too large; take a part of it."); return ok;
}
const sheetOf = async ctx => { const ws = ctx.workbook.worksheets.getActiveWorksheet(); ws.load("name"); await ctx.sync(); return ws; };
const splitAddr = a => { const k = a.lastIndexOf("!"); return { sheet: a.slice(0, k).replace(/^'|'$/g, "").replace(/''/g, "'"), ref: a.slice(k + 1) }; };
const go = (sheet, ref) => xl(async ctx => { const ws = ctx.workbook.worksheets.getItemOrNullObject(sheet); await ctx.sync(); if (ws.isNullObject) throw new Error(`There is no sheet called ${sheet} any more.`); ws.activate(); ws.getRange(ref).select(); await ctx.sync(); });

// ---------- main ticker: one named cell that every inserted formula can point at ----------
let main_ = null;                                                          // {name, value, sheet, ref}
const q = s => `"${s.replace(/"/g, '""')}"`, sameCo = a => main_ && a.trim().toLowerCase() === String(main_.value).trim().toLowerCase(), follow = () => !!(main_ && store.get("follow") !== "no");
const coF = co => follow() && sameCo(co) ? main_.name : q(co);               // how a company is written in a formula
async function readMain(ctx) {
  const n = ctx.workbook.names.getItemOrNullObject("ticker"); n.load("name"); await ctx.sync(); if (n.isNullObject) return main_ = null; try { const r = n.getRange(); r.load("values,address"); await ctx.sync(); const v = r.values[0][0]; main_ = { name: n.name, value: String(v ?? "").trim(), ...splitAddr(r.address) }; } catch (e) { main_ = null; } return main_;
}
async function drawMain() {
  const was = main_ && main_.value; await xl(readMain); const m = main_; $("#mainCo").innerHTML = m ? `<h2>${icn("target") || icn("search")}Main ticker</h2><div class="row"><button class="it grow" style="border:0;padding:0" data-go="${esc(m.sheet)}" data-ref="${esc(m.ref)}" title="Show the cell"><span class="grow"><b>${esc(m.value || "empty")}</b> <small style="display:inline">${esc(m.sheet)} ${esc(m.ref)}</small></span></button></div><label class="ck"><input type="checkbox" id="follow"${follow() ? " checked" : ""}> Formulas I insert follow this cell</label><button class="b w" id="mainAll">Make existing formulas follow it too</button>` : `<h2>${icn("target") || icn("search")}Main ticker</h2><p class="m s">Optional. Select the cell that holds the company, e.g. ENEA-SE, and press the button. The cell gets the name ticker. Formulas then follow it: change the cell and all the figures change.</p><button class="b w" id="mainSet">Use the selected cell</button>`;
  if (m && m.value) { const e = $("#co"); if (!e.value.trim() || was && e.value.trim().toLowerCase() === was.toLowerCase() || !store.get("co")) e.value = m.value; const t = $("#tlCo"); if (!t.value.trim() || was && t.value.trim().toLowerCase() === was.toLowerCase()) t.value = m.value; }
  if ($("#follow")) $("#follow").onchange = e => store.set("follow", e.target.checked ? "yes" : "no"); if ($("#mainSet")) $("#mainSet").onclick = e => act(setMain, e.currentTarget); if ($("#mainAll")) $("#mainAll").onclick = e => act(followAll, e.currentTarget);
}
const setMain = async () => { let v; await xl(async ctx => { const c = ctx.workbook.getActiveCell(); c.load("values,address"); await ctx.sync(); v = String(c.values[0][0] ?? "").trim(); if (!v) throw new Error("The selected cell is empty. Write the company there first, e.g. ENEA-SE."); await AKFn.get("co", { q: v }).catch(e => { if (!/no data source|not set up|no tool for/.test(e.message)) throw e; }); ctx.workbook.names.add("ticker", c); await ctx.sync(); }); await drawMain(); changed(`${v} is now the main ticker.`, async () => { await xl(async c2 => { c2.workbook.names.getItem("ticker").delete(); await c2.sync(); }); await drawMain(); }); };
/* formulas where this company is typed as text, under any of its names */
async function followAll() {
  const m = main_; await xl(async ctx => {
    const ws = ctx.workbook.worksheets; ws.load("items/name"); await ctx.sync(); const { out } = await blocks(ctx, ws.items), hit = [], ids = new Map(), AT = f => ({ FX: -1, PERIODS: 4, LABEL: 3, PERIODEND: 1 }[f] ?? (AUD[f] ? 0 : -1)), id = async t => { const k = t.toLowerCase(); if (!ids.has(k)) ids.set(k, await AKFn.get("co", { q: t }).then(c => c.id, () => null)); return ids.get(k); }, me = await id(m.value); if (!me) throw new Error(`No company called ${m.value} is on file.`);
    for (const b of out) for (const [i, row] of b.formulas.entries()) for (const [j, f] of row.entries()) { if (!C.isF(f) || !/AK\.[A-Z]+\(/i.test(f)) continue; let n = f; for (const k of C.akCalls(f)) { const a = k.args[AT(k.fn)]; if (!a || !/^"(?:[^"]|"")+"$/.test(a) || C.toPeriod(a.slice(1, -1))) continue; if (await id(a.slice(1, -1).replace(/""/g, '"')) === me) { const p = k.text.indexOf(a), t = k.text.slice(0, p) + m.name + k.text.slice(p + a.length); n = n.replace(k.text, () => t); } } if (n !== f) hit.push({ s: b.name, r: b.top + i, c: b.left + j, f, n }); }
    if (!hit.length) return say(`No formula has ${m.value} typed in it.`); for (const h of hit) ctx.workbook.worksheets.getItem(h.s).getRangeByIndexes(h.r, h.c, 1, 1).formulas = [[h.n]]; await ctx.sync();
    changed(`${plural(hit.length, "formula")} now ${hit.length === 1 ? "follows" : "follow"} ${m.sheet} ${m.ref}.`, () => xl(async c2 => { for (const h of hit) c2.workbook.worksheets.getItem(h.s).getRangeByIndexes(h.r, h.c, 1, 1).formulas = [[h.f]]; await c2.sync(); }));
  });
}

// ---------- data ----------
let cur = null, per = "q";
async function show() {
  const co = $("#co").value.trim(), item = $("#item").value.trim(), box = $("#res"); if (!co || !item) return say("Give a company and an item.", { bad: true });
  box.hidden = false; box.innerHTML = `<p class="m">Looking up ${esc(item)} for ${esc(co)}…</p>`;
  try { cur = { co, item, d: await AKFn.get("num", { co, item }) }; store.set("co", co); if (!cur.d.quarterly.length) per = "y"; else if (!cur.d.annual.length) per = "q"; draw(); }
  catch (e) { cur = null; box.innerHTML = `<p>${esc(e.message)}</p>`; }
}
const STATUS = { checked: ["ok", "checked", ""], tag_only: ["", "", ""], not_tagged: ["", "", "read from the report text"], conflict: ["bad", "two sources disagree", ""] };
function draw() {
  const { d, item } = cur, box = $("#res"), list = [...(per === "q" ? d.quarterly : d.annual)].reverse(), ccy = (list.find(r => r.currency || r.unit) || {}), unit = ccy.currency || (ccy.unit || "").split("/")[0], each = list.some(r => r.scale === "units");
  box.innerHTML = `<h2>${icn("bars")}${esc(d.company)}</h2><p class="m s">${esc(item)}, ${esc(unit)}${each ? " per share" : "m"}. Select an empty cell and click a figure to put its formula there.${list.length > 24 ? ` The latest 24 of ${list.length}.` : ""}</p>
  <div class="row"><span class="seg"><button type="button" data-per="q" aria-pressed="${per === "q"}">Quarters</button><button type="button" data-per="y" aria-pressed="${per === "y"}">Years</button></span></div>
  <div class="grid2"><button class="b" id="fill">Fill my row</button><button class="b" id="cmp">Compare my row</button></div><p class="m s">Both use the row your cursor is in and the period labels above it. Fill leaves cells that have a value.</p><div id="cmpOut"></div>
  <div class="list">${list.slice(0, 24).map(r => { const s = STATUS[r.status] || STATUS.tag_only, v = C.isNum(r.value_m); return `<div class="it"><span>${r.period.replace(/(\d{4})Q(\d)/, "Q$2 $1")}</span><span class="grow">${s[1] ? `<span class="tag ${s[0]}">${s[1]}</span>` : ""}${[s[2], r.restated ? `restated, first reported as ${C.fmt(r.first_reported_m)}` : "", r.derived && v ? `year to date ${C.fmt(r.ytd_m)} less the quarters before` : "", (r.currency || (r.unit || "").split("/")[0] || unit) !== unit ? `in ${r.currency || r.unit}, not ${unit}` : "", r.note || ""].filter(Boolean).map(t => `<small>${esc(t)}</small>`).join("")}</span>${v ? `<button class="num v" data-ins="${r.period}" title="Put the formula in the selected cell">${esc(r.value_m.toLocaleString("en-GB", { minimumFractionDigits: each ? 2 : 1, maximumFractionDigits: each ? 2 : 1 }))}</button>` : `<span class="num m">n.a.</span>`}${/^https?:/.test(r.source || "") ? `<a href="${esc(r.source)}" target="_blank" rel="noopener" title="The source the data provider gave">source</a>` : ""}</div>`; }).join("") || `<p class="m">None on file. Try ${per === "q" ? "years" : "quarters"}.</p>`}</div>`;
}
async function rowAndHeader(ctx) {
  const cell = ctx.workbook.getActiveCell(), ws = await sheetOf(ctx); cell.load("rowIndex"); const { out } = await blocks(ctx, [ws]);
  if (!out.length) throw new Error("The sheet is empty."); const b = out[0], r = cell.rowIndex - b.top, h = C.findHeader(b.values, Math.max(0, r));
  if (!h) throw new Error("No period labels found above this row (2025, Q3 2025, 2025/3A …)."); return { ws, b, r, h, row: cell.rowIndex };
}
/* the selected rows over the periods above them, for the quick sheets. back: where the same period a year before is */
async function rowsOf(ctx, n) {
  const a = ctx.workbook.getSelectedRanges().areas; a.load("items/rowIndex,items/rowCount"); const ws = await sheetOf(ctx), { out } = await blocks(ctx, [ws]), b = out[0]; if (!b) throw new Error("The sheet is empty."); const R = [...new Set(a.items.flatMap(r => Array.from({ length: Math.min(r.rowCount, 50) }, (_, i) => r.rowIndex + i - b.top)))].filter(i => b.values[i] && b.values[i].some(C.isNum)); if (R.length !== n) throw new Error(`Select ${n} rows with figures first: sales, then profit. Hold Ctrl for rows that are not next to each other.`);
  const h = C.findHeader(b.values, Math.max(0, Math.min(...R))); if (!h) throw new Error("No period labels found above the rows (2025, Q3 2025, 2025/3A …)."); const all = h.periods.map((p, c) => [p, c]).filter(([p, c]) => p && R.every(i => C.isNum(b.values[i][c]))), qn = all.filter(x => x[0].q).length, use = all.filter(x => !!x[0].q === qn >= all.length / 2), cols = use.map(x => x[1]); if (cols.length < 3) throw new Error("Fewer than three periods have figures in both rows.");
  const sh = AKRewrite.quote(ws.name) + "!"; return { sheet: ws.name, head: h.row, cols, rows: R.map(r => ({ r, label: C.labelOf(b.values[r]) || "Row " + (r + b.top + 1) })), back: use.map(([p]) => use.findIndex(([o]) => o.y === p.y - 1 && o.q === p.q)), ref: (r, c) => sh + C.addr(r + b.top, c + b.left) };
}
const fill = () => xl(async ctx => {
  const { ws, b, r, h, row } = await rowAndHeader(ctx), has = new Set([...cur.d.annual, ...cur.d.quarterly].filter(x => C.isNum(x.value_m)).map(x => x.period)), done = []; let kept = 0;
  h.periods.forEach((p, c) => { if (!p || !has.has(p.key)) return; const f = b.formulas[r] && b.formulas[r][c]; if (f !== undefined && f !== "") return void kept++;
    const cell = ws.getRangeByIndexes(row, b.left + c, 1, 1); cell.formulas = [[`=AK.NUM(${coF(cur.co)},${q(cur.item)},${C.colName(b.left + c + 1)}$${h.row + b.top + 1})`]]; done.push(b.left + c); });
  await ctx.sync(); if (!done.length) return say(kept ? `Nothing filled: ${plural(kept, "cell")} in the row already had a value.` : "No period on the sheet matches a figure on file.");
  const name = ws.name; changed(`Filled ${plural(done.length, "cell")}${kept ? `, left ${kept} that had a value` : ""}.`, () => xl(async c2 => { const w = c2.workbook.worksheets.getItem(name); done.forEach(c => w.getRangeByIndexes(row, c, 1, 1).clear("Contents")); await c2.sync(); }));
});
const compare = () => xl(async ctx => {
  const { ws, b, r, h, row } = await rowAndHeader(ctx), mine = {}, at = {}, rep = {};
  h.periods.forEach((p, c) => { if (p && b.values[r] && C.isNum(b.values[r][c]) && !(p.key in mine)) { mine[p.key] = b.values[r][c]; at[p.key] = C.addr(row, b.left + c); } });
  [...cur.d.annual, ...cur.d.quarterly].forEach(x => { if (C.isNum(x.value_m)) rep[x.period] = x.value_m; });
  const x = C.compareRow(mine, rep), bad = x.rows.filter(k => !k.ok), lab = C.labelOf(b.values[r] || []) || `row ${row + 1}`;
  $("#cmpOut").innerHTML = !x.rows.length ? `<p>No period in ${esc(lab)} has a reported figure to compare with.</p>` :
    `<p class="verdict">${bad.length ? `${bad.length} of ${x.rows.length} differ` : `All ${x.rows.length} match within 0.5%`}</p><p class="m s">${esc(lab)} against reported ${esc(cur.item)}${x.unit === "m" ? "" : `; your row is in ${x.unit}`}${x.flipped ? "; your row has the opposite sign" : ""}.</p>` +
    (bad.length ? `<div class="list">${bad.map(k => `<button class="it" data-go="${esc(ws.name)}" data-ref="${at[k.key]}"><span class="grow">${k.key.replace(/(\d{4})Q(\d)/, "Q$2 $1")}</span><span class="num">yours <b>${esc(C.fmt(k.mine))}</b>, reported <b>${esc(C.fmt(k.rep))}</b></span></button>`).join("")}</div>` : "") + `<p class="m s" style="margin-top:12px">Reported figures</p>`;
});
const insert = f => xl(async ctx => { const c = ctx.workbook.getActiveCell(); c.load("formulas,address"); await ctx.sync(); const old = c.formulas, a = splitAddr(c.address); if (old[0][0] !== "") throw new Error(`${a.ref} is not empty. Select an empty cell first.`); c.formulas = [[f]]; await ctx.sync();
  changed(`${a.ref}: ${f}`, () => xl(async c2 => { c2.workbook.worksheets.getItem(a.sheet).getRange(a.ref).formulas = old; await c2.sync(); })); });

// ---------- timeline: period labels and dates as plain values, so the model works without the add-in ----------
const buildTimeline = () => xl(async ctx => {
  const v = id => $(id).value.trim(), co = v("#tlCo"), act = v("#tlAct"), live = $("#tlLive").checked, info = co ? await AKFn.get("periods", { co }) : null, t = C.timeline(v("#tlFrom"), v("#tlTo"), v("#tlLay"), v("#tlStyle"), act ? null : info, act || undefined), iso = d => d ? C.serial(d) : "n.a."; if (live && !co) throw new Error("Formulas need a company to follow.");
  const c = ctx.workbook.getActiveCell(), ws = await sheetOf(ctx); c.load("rowIndex,columnIndex"); await ctx.sync(); const r0 = c.rowIndex, c0 = c.columnIndex, F = live ? coF(co) : "", L = j => `${C.colName(c0 + j + 1)}$${r0 + 1}`, ends = t.map(x => C.periodEnd(x, info)), from = p => ((p.q ? info.quarters : info.years)[p.key] || {});
  const rows = [t.map(x => live ? `=AK.LABEL("${x.key}",${q(v("#tlStyle"))},0,${act ? q(act) : F})` : x.label)], fmt = [null], names = ["labels"]; if ($("#tlYear").checked) { rows.push(t.map(x => x.y)); fmt.push("0"); names.push("year"); }
  if ($("#tlEnd").checked) { rows.push(ends.map((x, j) => live ? `=AK.PERIODEND(${L(j)},${F})` : C.serial(x.end))); fmt.push("yyyy-mm-dd"); names.push("period end"); }
  if ($("#tlRep").checked) { if (!info) throw new Error("Report dates need a company."); rows.push(t.map((x, j) => live ? `=IFERROR(AK.REPORTDATE(${F},${L(j)}),"n.a.")` : iso(from(x).report))); fmt.push("yyyy-mm-dd"); names.push("report date"); }
  const g = ws.getRangeByIndexes(r0, c0, rows.length, t.length); g.load("formulas,numberFormat"); await ctx.sync();
  if (g.formulas.flat().some(f => f !== "")) throw new Error(`The timeline needs ${plural(t.length, "column")} and ${plural(rows.length, "row")} of empty cells from here. Select another cell.`);
  const old = g.numberFormat, name = ws.name; g.numberFormat = rows.map((r, i) => r.map((x, j) => i ? fmt[i] : typeof x === "number" ? "0" : old[i][j])); g.formulas = rows.map(r => r.map(x => typeof x === "string" && /^\d{4}[\/-]\d$/.test(x) ? "'" + x : x)); await ctx.sync();
  const mon = info && info.fye ? new Date(Date.UTC(2024, info.fye - 1, 1)).toLocaleDateString("en-GB", { month: "long", timeZone: "UTC" }) : "", endRow = $("#tlEnd").checked ? names.indexOf("period end") : 0, d8 = d => d ? new Date(d + "T00:00Z").toLocaleDateString("en-GB", { day: "numeric", month: "short", year: "numeric", timeZone: "UTC" }) : "";
  const own = ends.filter(x => x.own).length; $("#tlOut").hidden = false; $("#tlOut").innerHTML = `<h2>${icn("calendar")}Where the dates come from</h2><p class="m s">${info ? `${esc(info.company)}${mon ? `, financial year to the end of ${mon}` : ""}. ${own ? `${plural(own, "period end")} read from its own reports; the rest follow the same financial year.` : "None of these periods has been reported, so all follow its financial year."}` : "No company given, so these are the ends of calendar quarters. Give a company to use its own dates."}${live ? ` The cells are formulas and follow ${esc(F)}.` : ""}</p>${TL.preview(["", "Period end", "Published", "Source"], t.map((x, j) => ({ go: [name, C.addr(r0 + endRow, c0 + j)], label: String(x.label), cells: [d8(ends[j].end), info ? d8(from(x).report) || "" : "", !info ? "calendar" : ends[j].own ? (from(x).url ? { v: "report", link: from(x).url } : "report") : "assumed"] })))}`;
  changed(`${plural(t.length, "period")}: ${names.join(", ")}.`, () => xl(async c2 => { const b = c2.workbook.worksheets.getItem(name).getRangeByIndexes(r0, c0, rows.length, t.length); b.clear("Contents"); b.numberFormat = old; await c2.sync(); $("#tlOut").hidden = true; }));
});

// ---------- check ----------
const ORDER = ["balance", "cash", "impossible", "stuck", "timeline", "status", "tie", "check", "error", "typed", "odd", "external", "hard"], SEV = { balance: "bad", cash: "bad", impossible: "bad", stuck: "bad", timeline: "bad", status: "warn", tie: "bad", check: "bad", error: "bad", typed: "warn", odd: "warn", external: "", hard: "" };
let last = null, tips = new Map();
const ignoreKey = f => `${f.kind}|${f.sheet}|${f.address}|${f.text}`;
/* report dates for the company named in a Ticker cell; without one, or when the server has none, the dates in the workbook are used */
async function reportsOf(sheets) { for (const s of sheets) for (const r of s.values.slice(0, 40)) if (/^ticker\b/i.test(C.labelOf(r))) { const t = r.slice(1).find(x => typeof x === "string" && x.trim() && !/^ticker\b/i.test(x)); if (t) try { return await load("periods?co=" + encodeURIComponent(t.trim())); } catch { return null; } } return null; }
async function check(all) {
  const box = $("#ckOut"); box.hidden = false; box.innerHTML = `<p class="m">Reading the ${all ? "workbook" : "sheet"}…</p>`;
  try {
    await xl(async ctx => {
      let sheets; if (all) { const ws = ctx.workbook.worksheets; ws.load("items/name,items/visibility"); await ctx.sync(); sheets = ws.items.filter(s => s.visibility !== "VeryHidden" && !/^(__|zz_)/i.test(s.name)); } else sheets = [await sheetOf(ctx)];
      const s = ctx.workbook.settings.getItemOrNullObject("AK_ignored"); s.load("value"); const { out, skipped } = await blocks(ctx, sheets);
      last = { all, skipped, B: out, n: out.length, ignored: new Set(s.isNullObject ? [] : JSON.parse(s.value)), found: [...out.flatMap(C.scanSheet), ...C.scanTies(out), ...(all ? C.scanStatus(out, new Date().toLocaleDateString("sv-SE"), await reportsOf(out), AKRewrite) : [])] };
    }); tips = new Map(last.found.map(x => { try { return [x, C.suggest(x, last.B)]; } catch (e) { console.warn(e); return [x, null]; } })); drawCheck();
  } catch (e) { box.hidden = true; throw e; }
}
function drawCheck() {
  const f = last.found.filter(x => !last.ignored.has(ignoreKey(x))), ign = last.found.length - f.length, by = {}, red = f.filter(C.clear), item = (x, i) => { const g = tips.get(x), n = last.found.indexOf(x); return `<div class="it"><div class="grow"><button class="it" style="border:0;padding:0" data-go="${esc(x.sheet)}" data-ref="${esc(x.address)}"><span class="grow"><b>${esc(last.all ? x.sheet + " " : "")}${esc(x.address)}</b> ${esc(x.label)}<small>${i ? esc(C.KINDS[x.kind]) + ". " : ""}${esc(x.text)}</small></span></button>${g ? `<p class="tip"><b>Suggestion</b> ${esc(g.say)}.${g.set ? ` <button class="b" data-fix="${n}">${esc(g.btn)}</button>` : ""}</p>` : ""}</div><button class="b t x" data-ign="${n}" title="Do not list this again in this workbook">Ignore</button></div>`; }; f.filter(x => !red.includes(x)).forEach(x => (by[x.kind] ??= []).push(x));
  const main = f.filter(x => SEV[x.kind]).length - red.length, rest = f.length - main - red.length;
  $("#ckOut").innerHTML = (red.length ? `<div class="alarm"><b>${plural(red.length, "thing is", "things are")} clearly wrong</b><div class="list">${red.slice(0, 40).map(x => item(x, 1)).join("")}</div>${red.length > 40 ? `<p>The first 40 of ${red.length}.</p>` : ""}</div>` : "") + `<p class="verdict">${red.length && !main ? "Nothing else looks wrong" : main ? plural(main, "thing") + " to look at" : last.skipped.length ? "Nothing found, but not everything was read" : last.all ? "Nothing looks wrong" : "Nothing looks wrong on this sheet"}</p><p class="m s">${last.all ? plural(last.n, "sheet") + " read" : "This sheet only; years and quarters on different sheets are compared under Whole workbook"}${rest ? `, and ${plural(rest, "note")} that may be fine` : ""}.${last.skipped.length ? ` Too large to read: ${esc(last.skipped.join(", "))}.` : ""}${ign ? ` <button class="b t" id="unign">Bring back ${ign} ignored</button>` : ""}</p>` +
    ORDER.filter(k => by[k]).map(k => `<details ${SEV[k] ? "open" : ""}><summary>${esc(C.KINDS[k])}<span class="tag ${SEV[k]}">${by[k].length}</span></summary><div class="list">${by[k].slice(0, 100).map(x => item(x)).join("")}${by[k].length > 100 ? `<p class="m s">The first 100 of ${by[k].length}.</p>` : ""}</div></details>`).join("");
}
async function fix(n) {
  const x = last.found[n], g = tips.get(x); if (!g || !g.set) return; let old; await xl(async ctx => {
    const R = g.set.map(o => { const c = ctx.workbook.worksheets.getItem(o.s).getRangeByIndexes(o.r, o.c, 1, 1); c.load("formulas"); return c; }); await ctx.sync(); old = R.map(c => c.formulas[0][0]); const was = o => { const b = last.B.find(k => k.name === o.s); return b.formulas[o.r - (b.top || 0)][o.c - (b.left || 0)]; }; if (g.set.some((o, i) => old[i] !== was(o))) throw new Error("The cell has changed since the check. Check again first.");
    g.set.forEach((o, i) => { R[i].formulas = [[o.f]]; }); await ctx.sync(); }); const keep = last.found; last.found = keep.filter(y => y !== x); drawCheck();
  changed(`${g.set.length > 1 ? plural(g.set.length, "cell") : `${g.set[0].s} ${C.addr(g.set[0].r, g.set[0].c)}`} changed: ${C.short(String(g.set[0].f), 60)}. Check again to see what it did.`, async () => { await xl(async c2 => { g.set.forEach((o, i) => { c2.workbook.worksheets.getItem(o.s).getRangeByIndexes(o.r, o.c, 1, 1).formulas = [[old[i]]]; }); await c2.sync(); }); last.found = keep; drawCheck(); });
}
const saveIgnored = () => xl(async ctx => { ctx.workbook.settings.add("AK_ignored", JSON.stringify([...last.ignored])); await ctx.sync(); });

// ---------- trace ----------
const trail = [];
async function refs(ctx, cell, fn) { let r; try { r = cell[fn](); r.load("addresses"); await ctx.sync(); return r.addresses; } catch (e) { if (e.code === "ItemNotFound" || e.code === "GeneralException") return []; throw e; } }
function splitAreas(list) {                                                // "Sheet1!A1:A3,'My sheet, 2'!C2" -> areas; a part without a sheet belongs to the one before
  const out = []; let sheet = "";
  list.forEach(a => (a.match(/(?:'(?:[^']|'')*'|[^,'])+/g) || []).forEach(t => { if (t.includes("!")) { const o = splitAddr(t); sheet = o.sheet; out.push(o); } else out.push({ sheet, ref: t }); })); return out;
}
const AUD = { PRICE: ["co", "date"], HIST: ["co", "start", "end"], FX: ["from", "to", "date"], MCAP: ["co", "ccy", "date"], SHARES: ["co", "date"], NUM: ["co", "item", "period", "basis"], SOURCE: ["co", "item", "period"], CO: ["co", "field"], VOLUME: ["co", "days", "what", "date"], RETURN: ["co", "start", "end", "against"], BETA: ["co", "against", "years", "date"], MULTIPLE: ["co", "kind", "date", "netdebt"], REACTION: ["co", "n", "against"], SHORTS: ["co", "date"], INSIDERS: ["co", "months"], FUNDS: ["co", "n"], OWNERCOST: ["co", "output", "float", "start"] };
const qs = o => Object.entries(o).filter(([, v]) => v !== undefined && v !== null && v !== "").map(([k, v]) => k + "=" + encodeURIComponent(v)).join("&");
async function argValues(ctx, sheet, call, names) {                                // the argument values a call was given: text, numbers, cells, DATE(y,m,d)
  const keys = names || AUD[call.fn], got = []; if (!keys) return null;
  for (const a of call.args.slice(0, keys.length)) {
    if (a === "") got.push(""); else if (/^"(?:[^"]|"")*"$/.test(a)) got.push(a.slice(1, -1).replace(/""/g, '"')); else if (/^-?[\d.]+$/.test(a)) got.push(a);
    else if (/^DATE\(\s*\d+\s*[,;]\s*\d+\s*[,;]\s*\d+\s*\)$/i.test(a)) { const [y, m, d] = a.match(/\d+/g).map(Number); got.push(new Date(Date.UTC(y, m - 1, d)).toISOString().slice(0, 10)); }
    else if (/^[A-Za-z_\\][\w.]*$/.test(a) && !C.parseRef(a) && !/^(TRUE|FALSE)$/i.test(a)) { const n = ctx.workbook.names.getItemOrNullObject(a); await ctx.sync(); if (n.isNullObject) throw new Error(`There is no name ${a} in this workbook.`); const r = n.getRange(); r.load("values"); await ctx.sync(); got.push(r.values[0][0]); }
    else { const o = C.parseRef(a); if (!o || o.w * o.h > 1) throw new Error(`The argument ${a} is worked out inside the formula, so its source cannot be looked up. Put it in a cell of its own.`); const r = ctx.workbook.worksheets.getItem(o.sheet || sheet).getRange(C.refText(o)); r.load("values"); await ctx.sync(); got.push(r.values[0][0]); }
  } return { fn: call.fn, ...Object.fromEntries(got.map((v, i) => [keys[i], v])) };
}
const n2 = (v, u) => `${v.toLocaleString("en-GB", { minimumFractionDigits: 1, maximumFractionDigits: u === "m" ? 3 : Math.abs(v) < 100 ? 4 : 1 })}`;
function auditHtml(o, text) {
  return `<div style="border-top:1px solid var(--a-border);padding-top:9px"><p class="mono">${esc(text)}</p><p class="verdict" style="margin-top:4px">${esc(o.company)}: ${esc(o.what)}</p>${o.value !== null ? `<p><b class="num">${esc(n2(o.value))} ${esc(o.unit)}</b></p>` : ""}${o.calc ? `<p>${esc(o.calc)}</p>` : ""}<p class="m s">${esc(o.status_text || o.origin)}.${o.note ? " " + esc(o.note) : ""}</p>${o.checks.map(c => `<p class="s"><span class="tag ${c.ok ? "ok" : "warn"}">${c.ok ? "agrees" : "look"}</span> ${esc(c.text)}</p>`).join("")}
  ${o.steps.map(s => `<div style="margin-top:8px"><div class="row"><b class="grow">${s.op || (s.sign === -1 ? "−" : "")} ${esc(s.name)}</b>${s.value !== null ? `<span class="num">${esc(n2(s.value, s.unit))} ${esc(s.unit)}</span>` : ""}</div><table class="src">${s.fields.map(f => `<tr><th>${esc(f.k)}</th><td>${f.link && /^https:/.test(f.link) ? `<a href="${esc(f.link)}" target="_blank" rel="noopener">${esc(f.v)}</a>` : esc(f.v)}</td></tr>`).join("")}</table></div>`).join("")}
  ${o.view ? `<a class="b p w" style="margin-top:9px" href="${esc(o.view)}" target="_blank" rel="noopener">Show the number in the report</a>` : ""}</div>`;
}
async function steps(ctx, here, f, value) {                                 // what adds up, term by term
  const want = new Set(C.tokens(f).filter(t => t.t === "ref").map(t => t.v)), box = {}; if (want.size > 60) return "";
  for (const t of want) { const o = C.parseRef(t); if (!o || o.w * o.h > 2000) continue; const r = ctx.workbook.worksheets.getItem(o.sheet || here.sheet).getRange(C.refText(o)); r.load("values"); box[t] = { o: { ...o, sheet: o.sheet || here.sheet }, r }; } await ctx.sync();
  const E = C.explain(f, t => box[t] && (box[t].r.values.length === 1 && box[t].r.values[0].length === 1 ? box[t].r.values[0][0] : box[t].r.values)); let l = E.parts;
  if (l.length === 1 && l[0].sum && box[l[0].sum]) { const { o, r } = box[l[0].sum], c = r.values.flatMap((row, i) => row.map((v, j) => ({ op: "+", value: v, only: true, at: { ...o, r: o.r + i, c: o.c + j, h: 1, w: 1 } }))).filter(x => C.isNum(x.value)); if (c.length > 1 && c.length <= 60) l = c.map(x => ({ ...x, text: C.refText(x.at) })); }
  if (l.length < 2 && !E.parts[0].refs.length) return ""; l.forEach(p => { if (!p.at && p.only && box[p.text] && box[p.text].o.w * box[p.text].o.h === 1) p.at = box[p.text].o; });
  const labs = l.map(p => { if (!p.at) return null; const ws = ctx.workbook.worksheets.getItem(p.at.sheet), x = ws.getRange("A:D").getIntersection(ws.getRangeByIndexes(p.at.r, 0, 1, 1).getEntireRow()); x.load("values"); return x; }); await ctx.sync();
  let run = 0; const same = E.known && C.isNum(value) && Math.abs(E.total - value) <= Math.max(1e-6, Math.abs(value) * 1e-6), many = l.length > 1;
  const rows = l.map((p, i) => { if (!p.unknown) run += p.op === "-" ? -p.value : p.value; const lab = labs[i] ? C.labelOf(labs[i].values[0]) : ""; return `<button class="it" ${p.at ? `data-go="${esc(p.at.sheet)}" data-ref="${C.refText(p.at)}" data-trace="1"` : "disabled"}><span class="grow"><b>${p.op === "-" ? "−" : i ? "+" : ""} ${esc(lab || p.text)}</b><small>${lab ? esc((p.at.sheet === here.sheet ? "" : p.at.sheet + " ") + C.refText(p.at)) : ""}${p.unknown ? ` not worked out here: ${esc(p.unknown)}` : ""}</small></span><span class="num">${p.unknown ? "" : esc(n2(p.value))}${many && E.known ? `<small>${esc(n2(run))}</small>` : ""}</span></button>`; }).join("");
  return `<h2>${icn("bars")}Step by step</h2>${many && E.known ? `<p class="m s">Each line with the running total under it.</p>` : ""}<div class="list">${rows}</div>${E.known ? `<p class="s"><span class="tag ${same ? "ok" : "warn"}">${same ? "agrees" : "look"}</span> ${same ? "Adds up to the cell" : `Adds up to ${esc(n2(E.total))}, the cell shows ${esc(C.isNum(value) ? n2(value) : String(value))}`}</p>` : `<p class="m s">A part uses a function that is not worked out here. Click a line to follow it.</p>`}`;
}
async function trace(back) {
  $("#trOut").hidden = false;
  await xl(async ctx => {
    const c = ctx.workbook.getActiveCell(); c.load("address,formulas,text,values"); await ctx.sync();
    if (!back && trail[trail.length - 1] !== c.address) trail.push(c.address); if (trail.length > 50) trail.shift();
    const up = splitAreas(C.isF(c.formulas[0][0]) ? await refs(ctx, c, "getDirectPrecedents") : []), down = splitAreas(await refs(ctx, c, "getDirectDependents")), LIM = 40;
    const look = l => l.slice(0, LIM).map(o => { const ws = ctx.workbook.worksheets.getItem(o.sheet), r = ws.getRange(o.ref), one = r.getCell(0, 0), lab = ws.getRange("A:D").getIntersection(one.getEntireRow()); one.load("text"); lab.load("values"); r.load("cellCount"); return { ...o, one, lab, r }; });
    const U = look(up), D = look(down); await ctx.sync(); const here = splitAddr(c.address);
    const rows = (l, n) => l.length ? `<div class="list">${l.map(o => `<button class="it" data-go="${esc(o.sheet)}" data-ref="${esc(o.ref)}" data-trace="1"><span class="grow"><b>${o.sheet === here.sheet ? "" : esc(o.sheet) + " "}${esc(o.ref)}</b> ${esc(C.labelOf(o.lab.values[0]))}${o.r.cellCount > 1 ? `<small>${plural(o.r.cellCount, "cell")}</small>` : ""}</span><span class="num">${o.r.cellCount > 1 ? "" : esc(o.one.text[0][0])}</span></button>`).join("")}</div>${n > LIM ? `<p class="m s">The first ${LIM} of ${n}.</p>` : ""}` : "";
    $("#trOut").innerHTML = `<p class="verdict">${esc(here.sheet)} ${esc(here.ref)} = ${esc(c.text[0][0] || "empty")}</p>${C.isF(c.formulas[0][0]) ? `<p class="mono">${esc(c.formulas[0][0])}</p>` : `<p class="m s">Typed in, not a formula.</p>`}<div id="trAk"></div><div id="trSteps"></div>` +
      `<h2>${icn("down")}Fed by</h2>${rows(U, up.length) || `<p class="m s">No other cells in this workbook.</p>`}<h2>${icn("up")}Used in</h2>${rows(D, down.length) || `<p class="m s">Nothing uses this cell.</p>`}`;
    const f = c.formulas[0][0]; if (!C.isF(f)) return; const calls = C.akCalls(f).filter(k => AUD[k.fn]).slice(0, 6), only = calls.length === 1 && f.replace(/^=\+?/, "").trim().length <= calls[0].text.length + 1;
    if (!only) try { $("#trSteps").innerHTML = await steps(ctx, here, f, c.values[0][0]); } catch (e) { console.warn(e); }
    if (calls.length) $("#trAk").innerHTML = `<h2>${icn("search")}Where it comes from</h2><p class="m">Looking it up…</p>`; let h = "";
    for (const k of calls) { try { const o = await load("audit?" + qs(await argValues(ctx, here.sheet, k))); h += auditHtml({ ...o, view: undefined }, k.text); } catch (e) { h += `<p class="mono">${esc(k.text)}</p><p>${esc(UI.why(e))}</p>`; } }
    if (calls.length) $("#trAk").innerHTML = `<h2>${icn("search")}Where it comes from</h2>${h}`;
  }); $("#trBack").disabled = trail.length < 2;
}

// ---------- format ----------
async function setFormat(next) {
  await xl(async ctx => {
    const areas = await selection(ctx), first = areas[0].getCell(0, 0); first.load("numberFormat"); areas.forEach(a => a.load("numberFormat,address")); await ctx.sync();
    const f = next(first.numberFormat[0][0]), old = areas.map(a => ({ ...splitAddr(a.address), f: a.numberFormat })); areas.forEach(a => { a.numberFormat = a.numberFormat.map(r => r.map(() => f)); }); await ctx.sync();
    changed(`Format: ${f.replace(/\\/g, "").split(";")[0]}`, () => xl(async c2 => { old.forEach(o => { c2.workbook.worksheets.getItem(o.sheet).getRange(o.ref).numberFormat = o.f; }); await c2.sync(); }));
  });
}
const CODE = { input: "#0000FF", formula: "#000000", link: "#008000" };
async function colour(whole) {
  await xl(async ctx => {
    let areas; if (whole) { const u = (await sheetOf(ctx)).getUsedRangeOrNullObject(true); u.load("rowCount,columnCount"); await ctx.sync(); if (u.isNullObject) throw new Error("The sheet is empty."); if (u.rowCount * u.columnCount > LIMIT) throw new Error("The sheet is too large; select a part of it."); areas = [u]; } else areas = await selection(ctx);
    const old = []; let n = 0, left = 0;
    for (const a of areas) { const step = Math.max(1, Math.floor(5000 / a.columnCount));
      for (let r = 0; r < a.rowCount; r += step) {
        const p = a.getCell(r, 0).getResizedRange(Math.min(step, a.rowCount - r) - 1, a.columnCount - 1), g = p.getCellProperties({ format: { font: { color: true }, fill: { color: true } } }); p.load("formulas,values,address"); await ctx.sync();
        const back = []; let hit = false;
        const set = p.formulas.map((row, i) => { back.push([]); return row.map((f, j) => {
          const k = C.classify(f, p.values[i][j]), was = (g.value[i][j].format.font.color || "#000000").toUpperCase(), bg = C.hex(g.value[i][j].format.fill.color); back[i].push({});
          if (!k || was === CODE[k]) return {};
          const own = Object.values(CODE).includes(was) || (C.lum(was.slice(1)) < 60); if (!own || (bg && C.lum(bg) < 120)) { left++; return {}; }   // greys, reds and white headers carry his own meaning
          back[i][j] = { format: { font: { color: was } } }; n++; hit = true; return { format: { font: { color: CODE[k] } } }; }); });
        if (hit) { p.setCellProperties(set); old.push({ ...splitAddr(p.address), back }); }
      } }
    await ctx.sync(); if (!n) return say(left ? `Nothing to change; ${plural(left, "cell")} with another colour left alone.` : "Already colour coded.");
    changed(`${plural(n, "cell")} coloured${left ? `, ${left} with another colour left alone` : ""}.`, () => xl(async c2 => { old.forEach(o => c2.workbook.worksheets.getItem(o.sheet).getRange(o.ref).setCellProperties(o.back)); await c2.sync(); }));
  });
}
async function editFormulas(map, done, none) {
  await xl(async ctx => {
    const areas = await selection(ctx); areas.forEach(a => a.load("formulas,address")); await ctx.sync(); const old = [];
    areas.forEach(a => a.formulas.forEach((row, i) => row.forEach((f, j) => { const g = map(f); if (g !== f) { const c = a.getCell(i, j); c.formulas = [[g]]; old.push({ s: splitAddr(a.address).sheet, r: a.rowIndex + i, c: a.columnIndex + j, f }); } })));
    if (!old.length) return say(none); await ctx.sync(); changed(`${plural(old.length, "formula")} ${done}.`, () => xl(async c2 => { old.forEach(o => { c2.workbook.worksheets.getItem(o.s).getRangeByIndexes(o.r, o.c, 1, 1).formulas = [[o.f]]; }); await c2.sync(); }));
  });
}
// ---------- publish to Word ----------
const pubs = async ctx => { const s = ctx.workbook.settings.getItemOrNullObject("AK_published"); s.load("value"); await ctx.sync(); return s.isNullObject ? {} : JSON.parse(s.value); };
const savePubs = (ctx, m) => ctx.workbook.settings.add("AK_published", JSON.stringify(m));
const rangeName = id => "AKpub_" + id.replace(/-/g, "_");
async function readRange(ctx, r) {
  r.load("rowCount,columnCount,values,text,address,numberFormat"); await ctx.sync(); if (r.rowCount * r.columnCount > 4000) throw new Error("That is too large for a note table (4,000 cells at most).");
  const g = r.getCellProperties({ format: { font: { color: true, bold: true, italic: true }, fill: { color: true }, horizontalAlignment: true } }), cp = r.getColumnProperties({ columnHidden: true, format: { columnWidth: true } }), rp = r.getRowProperties({ rowHidden: true }); await ctx.sync();
  const cols = cp.value.map((c, i) => c.columnHidden ? -1 : i).filter(i => i >= 0), rows = rp.value.map((x, i) => x.rowHidden ? -1 : i).filter(i => i >= 0); if (!cols.length || !rows.length) throw new Error("Everything in the range is hidden.");
  const hash = rows.flatMap(i => cols.map(j => [i, j])).find(([i, j]) => /^#{2,}$/.test(r.text[i][j])); if (hash) throw new Error(`A column is too narrow: ${C.addr(hash[0], hash[1])} of the range shows ####. Widen it and send again.`);
  const err = rows.flatMap(i => cols.map(j => r.values[i][j])).find(C.isErr); if (err) throw new Error(`The range contains ${err}. Fix it or use "Show n.a. on errors" first.`);
  const a = splitAddr(r.address), base = { sheet: a.sheet, address: a.ref };
  if (rows.length === 1 && cols.length === 1) return { ...base, kind: "number", text: r.text[rows[0]][cols[0]].trim(), value: r.values[rows[0]][cols[0]] };
  let pic = null; try { const im = r.getImage(); await ctx.sync(); pic = im.value; } catch (e) { pic = null; }                 // no picture: Word then offers the other forms
  return { ...base, kind: "table", png_b64: pic || undefined, colwidths: cols.map(j => cp.value[j].format.columnWidth), cells: rows.map(i => cols.map(j => { const f = g.value[i][j].format, o = { t: r.text[i][j] }; if (C.isNum(r.values[i][j])) { o.n = 1; o.v = r.values[i][j]; o.nf = r.numberFormat[i][j]; } if (f.font.color && f.font.color !== "#000000") o.fc = f.font.color; if (f.font.bold) o.b = 1; if (f.font.italic) o.i = 1; if (f.fill.color && f.fill.color.toUpperCase() !== "#FFFFFF") o.fill = f.fill.color; if (/^(Right|Center)$/.test(f.horizontalAlignment)) o.al = f.horizontalAlignment; return o; })) };
}
async function chartData(ctx, ch) {                                         // what a Word chart needs; without it the chart can still go as a picture
  try {
    const ss = ch.series; ss.load("items/name,items/chartType,items/axisGroup,items/hasDataLabels,items/gapWidth,items/smooth"); ch.title.load("visible,text"); await ctx.sync();
    const l = ss.items.map(s => ({ s, v: s.getDimensionValues("Values"), src: s.getDimensionDataSourceString("Values") })), cat = l.length ? l[0].s.getDimensionValues("Categories") : { value: [] }; await ctx.sync();
    const series = l.map(({ s, v }) => ({ name: s.name, type: s.chartType, second: s.axisGroup === "Secondary", labels: s.hasDataLabels, gap: s.gapWidth, smooth: s.smooth, values: v.value.map(k => k === "" || k === null || !isFinite(k) ? null : +k) }));
    const soft = async f => { try { await f(); } catch (e) { /* a nicety this chart does not have */ } };
    for (let i = 0; i < l.length; i++) {
      await soft(async () => { if (/^Line/.test(series[i].type)) { const f = l[i].s.format.line; f.load("color"); await ctx.sync(); series[i].color = f.color; } else { const c = l[i].s.format.fill.getSolidColor(); await ctx.sync(); series[i].color = c.value; } });
      await soft(async () => { const o = C.parseRef(l[i].src.value); if (!o) return; const r = ctx.workbook.worksheets.getItem(o.sheet).getRange(C.refText(o)).getCell(0, 0); r.load("numberFormat"); await ctx.sync(); series[i].nf = r.numberFormat[0][0]; });
    }
    const o = { series, cats: cat.value.map(String), chart_title: ch.title.visible ? ch.title.text : "" };
    await soft(async () => { const a = ch.axes.valueAxis; a.load("numberFormat"); await ctx.sync(); o.axis_nf = a.numberFormat; });
    if (series.some(s => s.second)) { const s2 = series.find(s => s.second); o.axis2_nf = s2.nf; }
    return o;
  } catch (e) { return {}; }
}
async function readChart(ctx, sheet, name) {
  const ws = ctx.workbook.worksheets.getItemOrNullObject(sheet); await ctx.sync(); if (ws.isNullObject) throw new Error(`no sheet called ${sheet}`); const ch = ws.charts.getItemOrNullObject(name); ch.load("width,height"); await ctx.sync(); if (ch.isNullObject) throw new Error(`no chart called ${name} on ${sheet}`);
  const k = Math.min(3, 2400 / Math.max(ch.width, ch.height)), img = ch.getImage(Math.round(ch.width * k), Math.round(ch.height * k), "Fit"); await ctx.sync(); return { kind: "chart", sheet, chart: name, png_b64: img.value, width_pt: ch.width, height_pt: ch.height, ...await chartData(ctx, ch) };
}
const FORMS = { table: "Word table", picture: "picture", tabbed: "tabbed text", object: "Excel object", chart: "Word chart", text: "text" };
async function send({ title, source, what, as }) {                          // title "" : the one it was sent with before, else taken from the sheet
  let out; await xl(async ctx => {
    ctx.workbook.load("name"); const m = await pubs(ctx); let body, rec, r, id = title ? C.slug(title) : "", auto = "";
    if (what) { const [s, n] = JSON.parse(what); body = await readChart(ctx, s, n); rec = { kind: "chart", sheet: s, chart: n }; auto = body.chart_title || (/^Chart \d+$/.test(n) ? `${s} ${n}` : n); if (!title) id = Object.keys(m).find(k => m[k].kind === "chart" && m[k].sheet === s && m[k].chart === n) || ""; }
    else {
      r = ctx.workbook.getSelectedRange(); body = await readRange(ctx, r); rec = { kind: body.kind };
      if (!title) {
        const ks = Object.keys(m).filter(k => m[k].kind !== "chart"), at = ks.map(k => { const g = ctx.workbook.names.getItemOrNullObject(rangeName(k)).getRangeOrNullObject(); g.load("address"); return g; }); await ctx.sync(); const me = C.parseRef(`'${body.sheet.replace(/'/g, "''")}'!${body.address}`), same = g => { if (g.isNullObject) return false; const o = C.parseRef(g.address); return o && me && o.sheet === me.sheet && C.refText(o) === C.refText(me); };
        id = ks[at.findIndex(same)] || "";
        if (!id && body.kind === "table") auto = (body.cells.flat().find(k => k.t && !k.n) || {}).t;
        if (!id && body.kind === "number") { const lab = r.worksheet.getRange("A:D").getIntersectionOrNullObject(r.getEntireRow()); lab.load("values"); await ctx.sync(); auto = lab.isNullObject ? "" : C.labelOf(lab.values[0]); auto = `${auto || body.sheet} ${body.address}`; }
        auto ||= `${body.sheet} ${body.address}`;
      }
    }
    const can = body.kind === "number" ? ["text"] : body.kind === "chart" ? ["picture"] : ["table", "picture"];   // team edition: the forms Word builds itself
    if (as && title && !can.includes(as)) as = can[0];                        // the pane list can lag behind the selection
    if (as && !can.includes(as)) throw new Error(body.kind === "number" ? "One cell is selected. Select the whole table, or choose Cell as text." : as === "text" ? "Select a single cell for this." : "Select a chart for this.");
    if (as === "picture" && !body.png_b64 || as === "object" && !body.png_b64) throw new Error("Excel could not make a picture of this range. Send it as a Word table.");
    if (as === "chart" && !(body.series || []).length) throw new Error("The series of this chart could not be read. Send it as a picture.");
    const again = !!m[id]; if (!again) { title ||= String(auto).replace(/\s+/g, " ").trim().slice(0, 80); const taken = new Set([...Object.keys(m), ...(await load("items")).items.map(i => i.id)]), base = (id = C.slug(title) || "item").slice(0, 36); for (let n = 2; taken.has(id); n++) id = `${base}-${n}`; }
    else { title ||= m[id].title; source ??= m[id].source; }
    source ??= store.get("source"); as ||= (again && m[id].as) || can[0];
    const a = await post("items", { ...body, id, title, source, as, workbook: ctx.workbook.name });
    if (as === "chart" && !(await load("items")).items.find(i => i.id === id).forms.includes("chart")) { as = "picture"; out = { note: "This chart type cannot become a Word chart; it goes as a picture." }; await post("items", { ...body, id, title, source, as, workbook: ctx.workbook.name }); }
    if (r) { const nm = ctx.workbook.names.getItemOrNullObject(rangeName(id)); await ctx.sync(); if (!nm.isNullObject) nm.delete(); const made = ctx.workbook.names.add(rangeName(id), r); made.visible = false; }
    m[id] = { ...rec, title, source, as, at: a.published_at }; savePubs(ctx, m); await ctx.sync();
    out = { ...out, text: `${again ? "Replaced" : "Sent"} "${title}" as ${FORMS[as]}. ${again ? "Refresh" : "Insert"} it from the Analyst Kit pane in Word.` };
  }); return out;
}
async function publish() {
  const title = $("#title").value.trim(), source = $("#source").value.trim(); if (!C.slug(title)) throw new Error("Give it a title.");
  const o = await send({ title, source, what: $("#what").value, as: $("#as").value }); store.set("source", source); $("#title").value = ""; say(o.note ? `${o.note} ${o.text}` : o.text, { stay: !!o.note }); await drawMine();
}
const quick = (as, chart) => async () => {                                  // ribbon: send straight away; the chart has to be read before the pane takes the focus
  let what = ""; if (chart) await xl(async ctx => { const c = ctx.workbook.getActiveChartOrNullObject(); c.load("name"); await ctx.sync(); if (c.isNullObject) return; c.worksheet.load("name"); await ctx.sync(); what = JSON.stringify([c.worksheet.name, c.name]); });
  await reveal("publish", true); if (chart && !what) throw new Error("Click the chart first, then choose this."); const o = await send({ what, as }); say(o.note ? `${o.note} ${o.text}` : o.text, { stay: !!o.note }); await charts(); await drawMine();
};
async function updateAll() {
  let res = [];
  await xl(async ctx => {
    ctx.workbook.load("name"); const m = await pubs(ctx);
    for (const [id, o] of Object.entries(m)) {
      try { let body; if (o.kind === "chart") body = await readChart(ctx, o.sheet, o.chart); else { const nm = ctx.workbook.names.getItemOrNullObject(rangeName(id)); await ctx.sync(); if (nm.isNullObject) throw new Error("its range was deleted"); const r = nm.getRangeOrNullObject(); await ctx.sync(); if (r.isNullObject) throw new Error("its range was deleted"); body = await readRange(ctx, r); }
        const a = await post("items", { ...body, id, title: o.title, source: o.source, as: o.as, workbook: ctx.workbook.name }); o.at = a.published_at; res.push({ id, changed: a.changed }); } catch (e) { res.push({ id, bad: UI.why(e) }); }
    } savePubs(ctx, m); await ctx.sync();
  });
  const bad = res.filter(r => r.bad), ch = res.filter(r => r.changed).length; if (!res.length) say("Nothing has been sent from this workbook yet."); else if (bad.length) say(`${bad.length} of ${res.length} not updated. ${bad[0].id}: ${bad[0].bad}`, { bad: true, stay: true }); else say(ch ? `${ch} of ${res.length} changed and sent. Refresh in Word.` : `All ${res.length} checked, none changed.`);
  await drawMine(Object.fromEntries(res.map(r => [r.id, r])));
}
/* Copy for Word: Excel and Word may not share the add-in storage, so everything sent travels as one text on the clipboard */
function copyForWord() {
  let b; try { b = window.AKStore.bundle(); } catch (e) { return say(UI.why(e), { bad: true }); }
  const box = $("#cpBox"), out = $("#cpOut"), done = n => { box.hidden = false; $("#cpSay").textContent = n; };
  out.value = b.text; let ok = false;
  try { box.hidden = false; out.focus(); out.select(); ok = document.execCommand("copy"); } catch (e) { ok = false; }
  const said = `${plural(b.count, "item")} copied. In Word: Linked figures, Paste from Excel, then Ctrl+V and Add.`;
  if (ok) { done(said); return say(said); }
  if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(b.text).then(() => { done(said); say(said); }, () => done("Copying was blocked: click in the box, press Ctrl+A and Ctrl+C, then paste in Word."));
  else done("Copying was blocked: click in the box, press Ctrl+A and Ctrl+C, then paste in Word.");
}
async function drawMine(res = {}) {
  const box = $("#mine"); await xl(async ctx => {
    const m = await pubs(ctx), ids = Object.keys(m);
    box.innerHTML = `<h2>${icn("folder")}Sent from this workbook</h2>` + (ids.length ? `<button class="b w" id="upAll">Send all again ${kbd("updateAll")}</button><button class="b w" id="cpWord" title="Use this when Word does not list what you sent: paste it in Word under Paste from Excel">Copy for Word</button><div class="list">${ids.map(id => { const o = m[id], r = res[id] || {}; return `<div class="it"><button class="it grow" style="border:0;padding:0" data-pub="${id}"><span class="grow"><b>${esc(o.title)}</b><small>${r.bad ? esc(r.bad) : `${o.as ? FORMS[o.as] : o.kind}, sent ${ago(o.at)}`}</small></span></button>${r.bad ? `<span class="tag bad">not sent</span>` : r.changed ? `<span class="tag ok">changed</span>` : ""}<button class="b t" data-unpub="${id}" title="Word keeps the last version">Stop sending</button></div>`; }).join("")}</div>` : `<p class="m s">Nothing yet.</p>`);
  });
}
const unpublish = id => xl(async ctx => { const m = await pubs(ctx), t = m[id].title, nm = ctx.workbook.names.getItemOrNullObject(rangeName(id)); await ctx.sync(); if (!nm.isNullObject) nm.delete(); delete m[id]; savePubs(ctx, m); await ctx.sync(); await post(`items/${id}/delete`, {}); say(`"${t}" is no longer sent. Word keeps the last version.`); }).then(() => drawMine());
const showPub = id => xl(async ctx => { const o = (await pubs(ctx))[id]; if (o.kind === "chart") { const ws = ctx.workbook.worksheets.getItem(o.sheet); ws.activate(); ws.charts.getItem(o.chart).activate(); } else { const r = ctx.workbook.names.getItem(rangeName(id)).getRange(); r.worksheet.activate(); r.select(); } await ctx.sync(); });
function forms() { const ch = !!$("#what").value, one = !ch && !/[:,]/.test($("#selInfo").textContent.split("!").pop()), f = ch ? ["picture"] : one ? ["text"] : ["table", "picture"], e = $("#as"), was = e.value; e.innerHTML = f.map(k => `<option value="${k}">${FORMS[k][0].toUpperCase() + FORMS[k].slice(1)}</option>`).join(""); if (f.includes(was)) e.value = was; }
async function charts(keep) {
  await xl(async ctx => {
    const ws = ctx.workbook.worksheets.getActiveWorksheet(); ws.load("name"); ws.charts.load("items/name"); const act = ctx.workbook.getActiveChartOrNullObject(); act.load("name"); const r = ctx.workbook.getSelectedRanges(); r.load("address"); await ctx.sync();
    const sel = $("#what"), was = sel.value; sel.innerHTML = `<option value="">Selected cells</option>` + ws.charts.items.map(c => `<option value="${esc(JSON.stringify([ws.name, c.name]))}">Chart: ${esc(c.name)}</option>`).join("");
    const a = act.isNullObject ? "" : JSON.stringify([ws.name, act.name]); sel.value = a || (keep && [...sel.options].some(o => o.value === was) ? was : ""); $("#selInfo").textContent = sel.value ? "" : `Selected: ${r.address}`; $("#selInfo").hidden = !!sel.value; forms();
  });
}

// ---------- chart tools ----------
let held = null;                                                            // the chart being edited, kept when he clicks cells
async function hold(ctx) {
  const a = ctx.workbook.getActiveChartOrNullObject(); a.load("name"); await ctx.sync();
  if (!a.isNullObject) { a.worksheet.load("name"); await ctx.sync(); held = { sheet: a.worksheet.name, name: a.name }; }
  if (!held) return null; const ws = ctx.workbook.worksheets.getItemOrNullObject(held.sheet); await ctx.sync(); if (ws.isNullObject) return held = null;
  const ch = ws.charts.getItemOrNullObject(held.name); ch.load("name"); await ctx.sync(); return ch.isNullObject ? (held = null) : ch;
}
async function readSeries(ctx, ch) {
  ch.series.load("items/name,items/chartType,items/axisGroup,items/plotOrder"); await ctx.sync(); const l = [];
  for (const s of ch.series.items) {
    const o = { s, name: s.name, type: s.chartType, axis: s.axisGroup, order: s.plotOrder }, get = async d => { try { const v = s.getDimensionDataSourceString(d); await ctx.sync(); return C.parseRef(v.value); } catch (e) { return null; } };
    o.val = await get("Values"); o.cat = await get("Categories"); if (o.val) { o.val.sheet ||= held.sheet; o.dir = C.dirOf(o.val, o.cat); } if (o.cat) o.cat.sheet ||= held.sheet; l.push(o);
  } return l;
}
const need = async ctx => { const ch = await hold(ctx); if (!ch) throw new Error("Click a chart first."); return ch; };
const rng = (ctx, o) => ctx.workbook.worksheets.getItem(o.sheet).getRange(C.refText(o));
const keepOf = l => l.map(o => ({ name: o.name, val: o.val, cat: o.cat, axis: o.axis, type: o.type, order: o.order }));
async function putBack(was, at) { await xl(async ctx => { const ch = ctx.workbook.worksheets.getItem(at.sheet).charts.getItem(at.name); ch.series.load("items/name"); await ctx.sync(); ch.series.items.forEach((s, i) => { const o = was[i]; if (!o) return; if (o.val) s.setValues(rng(ctx, o.val)); if (o.cat) s.setXAxisValues(rng(ctx, o.cat)); s.name = o.name; s.chartType = o.type; s.axisGroup = o.axis; }); await ctx.sync(); }); await drawChart(); }
async function periods(a, b) {                                              // all series move together, so they stay in step
  await xl(async ctx => {
    const ch = await need(ctx), l = await readSeries(ctx, ch), bad = l.filter(o => !o.val); if (!l.length) throw new Error("The chart has no series."); if (bad.length) throw new Error(`${bad[0].name || "A series"} is not one unbroken range, so its periods cannot be moved here.`);
    if (b === "end") {                                                       // the last label after the current end, without gaps
      const o = l[0], c = o.cat || o.val, row = o.dir === "row", r = row ? ctx.workbook.worksheets.getItem(c.sheet).getRangeByIndexes(c.r, c.c + c.w, c.h, Math.min(200, 16384 - c.c - c.w)) : ctx.workbook.worksheets.getItem(c.sheet).getRangeByIndexes(c.r + c.h, c.c, 400, c.w); r.load("values"); await ctx.sync();
      const line = row ? r.values[r.values.length - 1] : r.values.map(v => v[v.length - 1]); b = line.findIndex(v => v === "" || v === null); if (b < 0) b = line.length; if (!b) return say("The chart already runs to the last period.");
    }
    const next = l.map(o => ({ val: C.moveRef(o.val, o.dir, a, b), cat: o.cat && C.moveRef(o.cat, o.dir, a, b) })), edge = (o, dir, first) => dir === "row" ? { ...o, c: first ? o.c : o.c + o.w - 1, w: 1 } : { ...o, r: first ? o.r : o.r + o.h - 1, h: 1 }, look = [];
    if (b > 0 || a < 0) next.forEach((n, i) => { const first = !(b > 0), v = rng(ctx, edge(n.val, l[i].dir, first)), c = n.cat && rng(ctx, edge(n.cat, l[i].dir, first)); v.load("values"); if (c) c.load("values"); look.push({ v, c, n, i, first }); });
    if (look.length) { await ctx.sync(); for (const k of look) { const t = k.v.values[0][0], lab = k.c ? k.c.values.flat() : null; if (lab && lab.every(x => x === "")) throw new Error(`There is no period label in ${C.refText(edge(k.n.cat, l[k.i].dir, k.first))}.`); if (typeof t === "string" && t !== "" && !C.isErr(t) && !/^(n\.?[am]\.?|[-–])$/i.test(t)) throw new Error(`${C.refText(edge(k.n.val, l[k.i].dir, k.first))} holds text (${t.slice(0, 20)}), so the chart cannot go there.`); } }
    const was = keepOf(l), at = { ...held }; next.forEach((n, i) => { l[i].s.setValues(rng(ctx, n.val)); if (n.cat) l[i].s.setXAxisValues(rng(ctx, n.cat)); }); await ctx.sync();
    const c = next[0].cat || next[0].val, f = rng(ctx, edge(c, l[0].dir, true)), e = rng(ctx, edge(c, l[0].dir, false)); f.load("text"); e.load("text"); await ctx.sync(); const t = r => r.text.flat().filter(Boolean).join(" ");
    changed(`The chart now runs from ${t(f)} to ${t(e)}.`, () => putBack(was, at));
  }); await drawChart();
}
async function picked(ctx, o) {                                             // series refs and names for the selected rows
  const r = ctx.workbook.getSelectedRange(); r.load("address"); await ctx.sync(); const sel = C.parseRef(r.address); if (!sel) throw new Error("Select cells in one block.");
  if ((o.dir === "row" ? sel.h : sel.w) > 10) throw new Error("Select ten rows at most."); const refs = C.likeRef(sel, o.val, o.dir), got = refs.map(v => { const ws = ctx.workbook.worksheets.getItem(v.sheet), lab = o.dir === "row" ? ws.getRangeByIndexes(v.r, 0, 1, Math.max(1, v.c)) : ws.getRangeByIndexes(0, v.c, Math.max(1, v.r), 1), x = rng(ctx, v); lab.load("values"); x.load("values"); return { v, lab, x }; }); await ctx.sync();
  return got.map(({ v, lab, x }) => { if (!x.values.flat().some(C.isNum)) throw new Error(`There are no numbers in ${C.refText(v)}. Click a cell in the row you want.`); const l = lab.values.flat(); return { val: v, name: String(o.dir === "row" ? C.labelOf(l) : [...l].reverse().find(t => typeof t === "string" && t.trim()) || "").slice(0, 80) || C.refText(v) }; });
}
async function addSeries() {
  await xl(async ctx => {
    const ch = await need(ctx), l = await readSeries(ctx, ch), o = l.find(k => k.val); if (!o) throw new Error("The chart has no series to copy the periods from."); const p = await picked(ctx, o), at = { ...held }, n = l.length;
    const ex = rng(ctx, o.val); ex.load("values"); await ctx.sync(); const nv = p.map(k => { const r = rng(ctx, k.val); r.load("values"); return r; }); await ctx.sync(); const tpl = await HS.which(ctx, ch), add = p.map(k => { const s = ch.series.add(k.name); s.setValues(rng(ctx, k.val)); if (o.cat) s.setXAxisValues(rng(ctx, o.cat)); return s; }); await ctx.sync();
    let low = 0; if (!/Pie|Doughnut|XY|Bubble/.test(o.type)) { add.forEach((s, i) => { if (HS.small(nv[i].values.flat(), ex.values.flat())) { s.chartType = "Line"; s.axisGroup = "Secondary"; low++; } }); await ctx.sync(); } const id = tpl || $("#chTheme").value, was = await HS.dress(ctx, ch, HS.LOOK[id], n) || []; if (low) try { const a = ch.axes.getItem("Value", "Secondary"); a.load("numberFormat"); await ctx.sync(); if (/general|standard|^0$/i.test(a.numberFormat)) { a.numberFormat = "0%"; await ctx.sync(); } } catch (e) { /* keeps the format of the cells */ }
    changed(`Added ${p.map(k => k.name).join(", ")}${low ? ", as a line on the second axis" : ""}.`, async () => { await xl(async c2 => { const c3 = c2.workbook.worksheets.getItem(at.sheet).charts.getItem(at.name); await HS.restore(c2, c3, was); const ss = c3.series; ss.load("items/name"); await c2.sync(); ss.items.slice(n).forEach(s => s.delete()); await c2.sync(); }); await drawChart(); });
  }); await drawChart();
}
async function oneSeries(i, what) {
  await xl(async ctx => {
    const ch = await need(ctx), l = await readSeries(ctx, ch), o = l[i], was = keepOf(l), at = { ...held }; if (!o) throw new Error("The chart has changed. Click it again."); let text;
    if (what === "use") { if (!o.val) throw new Error("This series is not one unbroken range."); const p = (await picked(ctx, o))[0]; o.s.setValues(rng(ctx, p.val)); if (o.cat) o.s.setXAxisValues(rng(ctx, o.cat)); o.s.name = p.name; text = `${o.name} is now ${p.name} (${C.refText(p.val)}).`; }
    else if (what === "type") { const line = /^Line/.test(o.type); o.s.chartType = line ? "ColumnClustered" : "Line"; text = `${o.name} is now ${line ? "columns" : "a line"}.`; }
    else if (what === "axis") { const sec = o.axis === "Secondary"; o.s.axisGroup = sec ? "Primary" : "Secondary"; text = `${o.name} is now on the ${sec ? "first" : "second"} axis.`; }
    else if (what === "up") { const same = l.filter(k => k.axis === o.axis && k.type === o.type).sort((a, b) => a.order - b.order), k = same[same.indexOf(o) - 1]; if (!k) return say(`${o.name} is already first among the ${/^Line/.test(o.type) ? "lines" : "series"} on its axis.`); const to = k.order; o.s.plotOrder = to; await ctx.sync(); changed(`${o.name} moved before ${k.name}.`, async () => { await xl(async c2 => { const ss = c2.workbook.worksheets.getItem(at.sheet).charts.getItem(at.name).series; ss.load("items/name,items/plotOrder"); await c2.sync(); const s = ss.items.find(q => q.name === o.name && q.plotOrder === to); if (s) s.plotOrder = o.order; await c2.sync(); }); await drawChart(); }); return; }
    else if (what === "del") { if (l.length < 2) throw new Error("This is the only series. Delete the chart instead."); o.s.delete(); await ctx.sync(); changed(`${o.name} removed. Undo brings it back without its own colours.`, async () => { await xl(async c2 => { const s = c2.workbook.worksheets.getItem(at.sheet).charts.getItem(at.name).series.add(o.name); if (o.val) s.setValues(rng(c2, o.val)); if (o.cat) s.setXAxisValues(rng(c2, o.cat)); s.chartType = o.type; s.axisGroup = o.axis; await c2.sync(); }); await drawChart(); }); return; }
    await ctx.sync(); changed(text, () => putBack(was, at));
  }); await drawChart();
}
async function drawChart() {
  await xl(async ctx => {
    const ch = await hold(ctx), l = ch ? await readSeries(ctx, ch) : []; $("#chPer").hidden = $("#chSer").hidden = $("#chLook").hidden = !ch; if (ch) { const w = await HS.which(ctx, ch); if (w) $("#chTheme").value = w; }
    $("#chHead").innerHTML = ch ? `<h2>${icn("bars")}${esc(held.name)}</h2><p class="m s">On ${esc(held.sheet)}. Click another chart to edit that one.</p>` : `<h2>${icn("bars")}Chart</h2><p>Click a chart in the workbook to edit it, or make a new one from rows with figures.</p>`; if (!ch) return; const pal = HS.LOOK[$("#chTheme").value].s;
    $("#chSer").innerHTML = `<h2>${icn("notebook")}Series</h2><p class="m s">To add or repoint, click any cell in the row you want first. The chart keeps its periods.</p><button class="b w" id="chAdd">Add selected row</button><div class="list">${l.map((o, i) => `<div style="border-bottom:1px solid var(--a-border);padding:8px 0"><b>${esc(o.name)}</b> <span class="m s">${o.val ? esc((o.val.sheet === held.sheet ? "" : o.val.sheet + " ") + C.refText(o.val)) : "typed values or several ranges"}${o.axis === "Secondary" ? ", second axis" : ""}</span><div class="row" style="margin-top:4px"><button class="b t" data-ser="${i},use">Use selected row</button>${/^(Line|Column|Area)/.test(o.type) ? `<button class="b t" data-ser="${i},type">${/^Line/.test(o.type) ? "Make columns" : "Make line"}</button>` : ""}${/^(Pie|Doughnut)/.test(o.type) ? "" : `<button class="b t" data-ser="${i},axis">${o.axis === "Secondary" ? "First axis" : "Second axis"}</button>`}${i ? `<button class="b t" data-ser="${i},up">Move up</button>` : ""}<button class="b t" data-ser="${i},del">Remove</button></div>${/^(Pie|Doughnut)/.test(o.type) ? "" : `<div class="row" style="margin-top:2px;gap:4px"><span class="pal">${pal.map(c => `<button data-look="colour" data-i="${i}" data-v="${c}" style="background:${c}" title="${c}" aria-label="Colour ${c}"></button>`).join("")}</span>${/^(Line|XY)/.test(o.type) ? [["smooth", "Smooth"], ["thick", "Thickness"], ["dash", "Dashed"], ["dots", "Points"]].map(([k, t]) => `<button class="b t" data-look="${k}" data-i="${i}">${t}</button>`).join("") : ""}<button class="b t" data-look="labels" data-i="${i}">Values</button></div>`}</div>`).join("")}</div>`;
  });
}

// ---------- tabs, commands, wiring ----------
const tab = () => ($("nav [aria-selected=true]") || {}).dataset.tab;
function open(t, still) { $$("nav button").forEach(b => b.setAttribute("aria-selected", b.dataset.tab === t)); $$("main").forEach(m => m.hidden = m.id !== t); store.set("tab", t); if (still) return; if (t === "publish") act(async () => { await charts(); await drawMine(); }); if (t === "chart") act(drawChart); const quiet = f => f().catch(e => console.warn(e)); if (t === "data") quiet(drawMain); if (t === "tools") quiet(QK.draw); }
const keyText = k => MAC ? "⌘⌥⇧" + k : "Ctrl+Alt+Shift+" + k, kbd = id => { const c = AKCmd.find(x => x.id === id); return c && c.key ? `<kbd title="${keyText(c.key)}">${c.key}</kbd>` : ""; };
const reveal = async (t, quiet) => { try { await Office.addin.showAsTaskpane(); } catch (e) { /* already open */ } open(t, quiet); };
const cycle = k => () => setFormat(f => C.nextFormat(k, f));
async function refreshData() { AKFn.clear(); await xl(async ctx => { ctx.workbook.application.calculate("Full"); await ctx.sync(); }); say("Fetched again and recalculated."); }
const CMDS = { houseTable: () => HS.table("red"), houseChart: () => HS.chart("red"), openData: () => reveal("data"), openCheck: () => reveal("check"), ...Object.fromEntries(Object.entries({ openShare: "freeze", openLock: "lkFind", openArchive: "arFind", openShort: "slSheet", openTidy: "tdFind", openQuick: "qkList", openFind: "fndQ" }).map(([k, b]) => [k, async () => { await reveal("tools"); const d = $("#" + b).closest("details"); d.open = true; d.closest("section").scrollIntoView({ block: "start" }); }])), openTimeline: async () => { await reveal("data"); const d = $("#tl").closest("details"); d.open = true; d.closest("section").scrollIntoView({ block: "start" }); }, openPublish: () => reveal("publish"), trace: async () => { await reveal("trace"); await trace(); }, fmtNumber: cycle("number"), fmtPercent: cycle("percent"), fmtMultiple: cycle("multiple"), fmtPoints: cycle("points"), fmtDate: cycle("date"),
  decLess: () => setFormat(f => C.decimals(f, -1)), decMore: () => setFormat(f => C.decimals(f, 1)), colour: () => colour(false), updateAll, refreshData,
  sendTable: quick("table"), sendPicture: quick("picture"), sendCell: quick("text"), sendChartPic: quick("picture", true),
  newChart: async () => { await reveal("chart", true); const at = await HS.make($("#chTheme").value, blocks); held = { sheet: at.sheet, name: at.name }; await drawChart(); }, openChart: async () => { await xl(hold); await reveal("chart", true); await drawChart(); }, ...Object.fromEntries(Object.entries({ chLonger: [0, 1], chShorter: [0, -1], chRoll: [1, 1], chRollBack: [-1, -1], chAll: [0, "end"] }).map(([k, v]) => [k, async () => { await xl(hold); await reveal("chart", true); await periods(...v); }])) };
const HS = AKHouse({ xl, changed, splitAddr, need, CHUNK });
const TL = AKTools({ xl, blocks, changed, argValues, qs, go, rowAndHeader }), QK = AKQuick({ xl, changed, blocks, house: HS, main: () => main_, coF, readMain, store, follow, rowsOf });
/* links open in the real browser: inside Office a plain link can need several clicks */
function browse(a) { const u = new URL(a.getAttribute("href"), location.href).href; if (a.dataset.at && Date.now() - a.dataset.at < 1500) return; a.dataset.at = Date.now(); say("Opening in your browser…"); try { const o = window.Office && Office.context && Office.context.ui; if (o && o.openBrowserWindow) return o.openBrowserWindow(u); } catch (e) { /* older Office */ } window.open(u, "_blank", "noopener"); }
function wire() {
  document.addEventListener("click", e => { const a = e.target.closest('a[target="_blank"]'); if (a) { e.preventDefault(); browse(a); } });
  $$("nav button").forEach(b => b.onclick = () => open(b.dataset.tab)); $$("[data-cmd]").forEach(b => { b.insertAdjacentHTML("beforeend", kbd(b.dataset.cmd)); b.onclick = () => act(CMDS[b.dataset.cmd], b); }); $$("kbd[data-k]").forEach(k => k.outerHTML = kbd(k.dataset.k));
  $("#co").value = store.get("co"); $("#source").value = store.get("source"); $("#theme").value = store.get("theme") || "red"; $("#theme").onchange = e => store.set("theme", e.target.value);
  $("#find").onsubmit = e => { e.preventDefault(); act(show, e.submitter); }; $("#tl").onsubmit = e => { e.preventDefault(); act(buildTimeline, e.submitter); }; $("#pub").onsubmit = e => { e.preventDefault(); act(publish, e.submitter); }; $("#what").onchange = () => act(async () => { $("#selInfo").hidden = !!$("#what").value; forms(); });
  const on = (id, f) => { $(id).onclick = e => act(f, e.currentTarget); };
  on("#ckSheet", () => check(false)); on("#ckAll", () => check(true)); on("#trGo", () => trace()); on("#trBack", async () => { trail.pop(); const a = splitAddr(trail[trail.length - 1]); await go(a.sheet, a.ref); await trace(true); });
  on("#colSheet", () => colour(true)); on("#tbl", () => HS.table($("#theme").value)); on("#hsChart", () => HS.chart($("#theme").value)); on("#hsAll", () => HS.sheet($("#theme").value)); on("#freeze", async () => { if (UI.sure($("#freeze"), "Click again to convert")) await TL.share(); }); on("#thaw", TL.unshare); on("#rename", TL.repair); on("#tdFind", TL.findJunk); on("#slSheet", () => TL.findLong(false)); on("#slAll", () => TL.findLong(true)); on("#lkFind", TL.findLock); on("#arFind", TL.findArchive); $("#fnd").onsubmit = e => { e.preventDefault(); act(TL.findLine, e.submitter); }; $("#chTheme").value = store.get("theme") || "red"; $("#chTheme").onchange = e => { store.set("theme", e.target.value); $("#theme").value = e.target.value; act(drawChart); };
  on("#wrap", () => editFormulas(C.wrapError, "now show n.a. on errors", "No unwrapped formulas in the selection.")); on("#unwrap", () => editFormulas(C.unwrapError, "show their errors again", "No IFERROR wraps in the selection."));
  const mine = new URLSearchParams(location.search).get("v") || "", dot = v => v.split("").slice(0, 2).join("."); $("#ver").textContent = mine && mine !== window.AKVER ? `Excel has loaded version ${dot(mine)}; ${dot(window.AKVER)} is out. Home, Add-ins, Advanced, Shared Folder: press Refresh and add Analyst Kit again.` : `Version ${dot(window.AKVER)}`;
  let g = ""; $$("[data-mod]").forEach(e => e.textContent = MAC ? "Cmd+Option+Shift" : "Ctrl+Alt+Shift"); $("#fns").innerHTML = AKFn.META.map(f => (f.group !== g ? `<p class="m s" style="margin-top:8px">${g = f.group}</p>` : "") + `<button class="it" data-eg="${esc(f.eg)}"><span class="grow"><b>AK.${f.id}</b> ${esc(f.description)}<small>${esc(f.how)}</small><small class="mono">${esc(f.eg)}</small></span></button>`).join("");
  document.addEventListener("click", e => {
    const t = e.target.closest("[data-go],[data-ins],[data-per],[data-eg],[data-ign],[data-pub],[data-unpub],[data-ch],[data-ser],[data-look],[data-fix],#chEnd,#chNew,#chDress,#chAdd,#fill,#cmp,#upAll,#unign"); if (!t) return; const d = t.dataset;
    if (d.per) { per = d.per; return draw(); }
    if (t.id === "unign") { last.ignored.clear(); drawCheck(); return act(saveIgnored); }
    if (d.ign) { last.ignored.add(ignoreKey(last.found[+d.ign])); drawCheck(); return act(saveIgnored); }
    act(async () => { if (d.go) { await go(d.go, d.ref); if (d.trace) await trace(); } else if (d.ins) await insert(`=AK.NUM(${coF(cur.co)},${q(cur.item)},"${d.ins}")`); else if (d.eg) await insert(follow() && main_.value ? d.eg.replace(/"(enea)"/g, main_.name) : d.eg); else if (d.pub) await showPub(d.pub); else if (d.unpub) await unpublish(d.unpub); else if (d.ch) await periods(...d.ch.split(",").map(Number)); else if (d.ser) await oneSeries(+d.ser.split(",")[0], d.ser.split(",")[1]); else if (d.look) { await HS.tweak(d.look, d.v === undefined ? undefined : d.look === "size" ? d.v.split(",").map(Number) : d.look === "gap" || d.look === "axes" ? +d.v : d.v, d.i === undefined ? undefined : +d.i); if (d.look === "colour") await drawChart(); } else if (d.fix) await fix(+d.fix); else if (t.id === "chDress") { await HS.chart($("#chTheme").value); await drawChart(); } else if (t.id === "chNew") { const at = await HS.make($("#chTheme").value, blocks); held = { sheet: at.sheet, name: at.name }; await drawChart(); } else if (t.id === "chEnd") await periods(0, "end"); else if (t.id === "chAdd") await addSeries(); else if (t.id === "fill") await fill(); else if (t.id === "cmp") await compare(); else if (t.id === "upAll") await updateAll(); }, t);
  });
  const t0 = store.get("tab"); open(["data", "check", "trace", "format", "chart", "publish", "tools"].includes(t0) ? t0 : "data");
}
AKFn.register();
// ---------- team edition: data source (providers.js), kept on this PC ----------
const EXAMPLE_MAP = { price: { tool: "get_price", args: { ticker: "{co}", date: "{date:iso}" }, out: { value: "close", date: "date", currency: "currency" } }, fx: { tool: "get_fx", args: { from: "{from}", to: "{to}", date: "{date:iso}" }, out: { rate: "rate", date: "date" } } };
function drawSource() {
  const D = window.AKData, s = D.settings(); $("#srcNow").textContent = D.label();
  $("#srcKind").value = s.source; $("#srcEcb").checked = !!s.ecbFx; $("#mcpUrl").value = s.mcp.url || ""; $("#mcpTok").value = s.mcp.token || "";
  $("#mcpMap").value = JSON.stringify(Object.keys(s.mcp.map || {}).length ? s.mcp.map : EXAMPLE_MAP, null, 1); $("#fsUser").value = s.factset.user || ""; $("#fsKey").value = s.factset.key || ""; kindShown();
}
const kindShown = () => { const k = $("#srcKind").value; $("#srcMcp").hidden = k !== "mcp"; $("#srcFs").hidden = k !== "factset"; };
function readSource() {
  const D = window.AKData, s = D.settings(), k = $("#srcKind").value; let map = s.mcp.map;
  if (k === "mcp") { if (!/^https:\/\//.test($("#mcpUrl").value.trim())) throw new Error("The MCP server address must start with https://"); try { map = JSON.parse($("#mcpMap").value || "{}"); } catch (e) { throw new Error("The mapping is not valid JSON: " + e.message); } if (!map || typeof map !== "object" || Array.isArray(map)) throw new Error("The mapping is an object: {\"price\": {\"tool\": …}, …}"); }
  return { ...s, source: k, ecbFx: $("#srcEcb").checked, mcp: { url: $("#mcpUrl").value.trim(), token: $("#mcpTok").value, map }, factset: { user: $("#fsUser").value.trim(), key: $("#fsKey").value } };
}
async function saveSource() { const D = window.AKData; D.save(readSource()); D.mcp.reset(); AKFn.clear(); drawSource(); say(`Data source: ${D.label()}. Recalculate (Ctrl+Alt+F9) to refresh the cells.`); }
async function testSource() { const D = window.AKData; D.save(readSource()); D.mcp.reset(); AKFn.clear(); drawSource(); $("#srcOut").textContent = "Testing…"; try { $("#srcOut").innerHTML = (await D.test()).map(t => `<div>${esc(t)}</div>`).join(""); } catch (e) { $("#srcOut").innerHTML = `<div style="color:var(--a-bad)">${esc(e.message)}</div>`; } }
function wireSource() { drawSource(); $("#srcKind").onchange = kindShown; $("#srcSave").onclick = e => act(saveSource, e.currentTarget); $("#srcTest").onclick = e => act(testSource, e.currentTarget); }

document.addEventListener("click", e => { if (e.target.closest("#cpWord")) copyForWord(); });
Office.onReady(info => {
  wireSource();
  wire();
  if (Office.actions) AKCmd.forEach(c => Office.actions.associate(c.id, async e => { await act(CMDS[c.id]); if (e && e.completed) e.completed(); }));
  if (!info || info.host !== "Excel") return say("Open this from Excel: the buttons need a workbook.", { stay: true });
  xl(async ctx => { ctx.workbook.onSelectionChanged.add(async () => { if (tab() === "publish") await charts(false).catch(() => {}); }); const cs = ctx.workbook.worksheets; cs.load("items/name"); await ctx.sync(); cs.items.forEach(w => w.charts.onActivated.add(async () => { if (tab() === "chart") await drawChart().catch(() => {}); if (tab() === "publish") await charts(false).catch(() => {}); })); await ctx.sync(); }).catch(() => {});
});
window.AKPane = { C, CMDS, trail };
})();
