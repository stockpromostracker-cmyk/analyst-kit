/* Team edition: the one data layer. Every figure the kit needs goes through AKData.get(path, params); the paths and the JSON
   each must give back are in PROVIDERS.md. No server: a source is chosen in Data > Data source and kept in this browser.
   Sources: none (default), ECB for FX (free, no key), FactSet (adapter not written yet), MCP (any MCP server over HTTP, mapped per path).
   Word links: AKStore keeps what Excel sends in localStorage, which Word reads on the same PC. */
(function (root) {
"use strict";
const C = () => root.AKCore;
const NA = msg => { const K = C() && C().NA; return K ? new K(msg) : new Error(msg); };
const KEY = "ak.settings", ls = { get: k => { try { return root.localStorage.getItem(k); } catch { return null; } }, set: (k, v) => { try { root.localStorage.setItem(k, v); return true; } catch { return false; } }, del: k => { try { root.localStorage.removeItem(k); } catch { /* private mode */ } } };
const DEFAULTS = { source: "none", ecbFx: true, factset: { user: "", key: "" }, mcp: { url: "", token: "", map: {} } };
function settings() { let s = {}; try { s = JSON.parse(ls.get(KEY) || "{}"); } catch { s = {}; } return { ...DEFAULTS, ...s, factset: { ...DEFAULTS.factset, ...(s.factset || {}) }, mcp: { ...DEFAULTS.mcp, ...(s.mcp || {}) } }; }
function save(s) { if (!ls.set(KEY, JSON.stringify(s))) throw new Error("This browser does not let the add-in store its settings."); listeners.forEach(f => { try { f(s); } catch { /* a listener must not stop the save */ } }); }
const listeners = [], onChange = f => listeners.push(f);

// ---------- dates, the way people write them (same rules as the full kit) ----------
const MON = {}; [["jan", "january", "januari"], ["feb", "february", "februari"], ["mar", "march", "mars"], ["apr", "april"], ["may", "maj"], ["jun", "june", "juni"], ["jul", "july", "juli"], ["aug", "august", "augusti"], ["sep", "sept", "september"], ["oct", "october", "okt", "oktober"], ["nov", "november"], ["dec", "december"]].forEach((l, i) => l.forEach(m => MON[m] = i + 1));
const HELP = 'use "2026-06-30", "30 Jun 2026", "today", "-1y", "2026Q2" or a date cell';
const pad = n => String(n).padStart(2, "0"), isoOf = d => `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
const utc = (y, m, d) => new Date(Date.UTC(y, m - 1, d)), last = (y, m) => new Date(Date.UTC(y, m, 0)).getUTCDate();
function back(d, n, u) { if (u === "d" || u === "w") return new Date(d.getTime() - n * (u === "w" ? 7 : 1) * 864e5); let m = d.getUTCFullYear() * 12 + d.getUTCMonth() - n * (u === "y" ? 12 : 1); const y = Math.floor(m / 12); m = m % 12 + 1; return utc(y, m, Math.min(d.getUTCDate(), last(y, m))); }
function period(s) {
  s = s.toUpperCase().replace(/[\s'-]+/g, "");
  for (const [rx, a, b] of [[/^Q([1-4])(?:FY)?(\d{4}|\d\d)[AEF]?$/, 2, 1], [/^([1-4])Q(\d{4}|\d\d)[AEF]?$/, 2, 1], [/^(\d{4})\/?Q([1-4])[AEF]?$/, 1, 2], [/^(\d{4})\/([1-4])[AEF]?$/, 1, 2], [/^(?:FY)?(\d{4})[AEF]?$/, 1, 0], [/^FY(\d\d)[AEF]?$/, 1, 0]]) {
    const m = s.match(rx); if (!m) continue; let y = +m[a]; if (y < 100) y += 2000; return y >= 1990 && y <= 2060 ? [y, b ? +m[b] : 0] : null;
  }
  return null;
}
/* -> ISO date or undefined for an empty argument; throws NA with the reason. info = the company's periods, only needed for "report 2026Q3" */
function parseDate(v, info, today = new Date()) {
  if (v === undefined || v === null || String(v).trim() === "") return undefined;
  const s = String(v).trim(), low = s.toLowerCase().replace(/[\s,]+/g, " "), t = utc(today.getFullYear(), today.getMonth() + 1, today.getDate());
  const day = (y, m, d) => { const x = utc(+y, +m, +d); if (x.getUTCMonth() + 1 !== +m || x.getUTCDate() !== +d) throw NA(`'${s}' is not a day in the calendar`); return isoOf(x); };
  let m;
  if ((m = low.match(/^((?:19|20)\d\d)(\d\d)(\d\d)$/))) return day(m[1], m[2], m[3]);
  if (/^\d+(\.\d+)?$/.test(low) && +low > 20000 && +low < 80000) return isoOf(new Date(Date.UTC(1899, 11, 30) + Math.floor(+low) * 864e5));
  if ((m = low.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[t ].*)?$/))) return day(m[1], m[2], m[3]);
  if (["today", "now", "latest", "idag"].includes(low)) return isoOf(t);
  if (["yesterday", "igår"].includes(low)) return isoOf(back(t, 1, "d"));
  if (low === "ytd") return `${t.getUTCFullYear() - 1}-12-31`;
  if ((m = low.match(/^-\s?(\d{1,4})\s?(d|w|m|y|days?|weeks?|months?|years?)$/))) return isoOf(back(t, +m[1], m[2][0]));
  if ((m = low.match(/^(\d{1,2})(?:st|nd|rd|th)?[ .-]+([a-zåäö]+)\.?[ -]+(\d{4})$/)) && MON[m[2]]) return day(m[3], MON[m[2]], m[1]);
  if ((m = low.match(/^([a-z]+)\.? (\d{1,2})(?:st|nd|rd|th)? (\d{4})$/)) && MON[m[1]]) return day(m[3], MON[m[1]], m[2]);
  if ((m = low.match(/^(\d{1,2})[/.](\d{1,2})[/.](\d{4})$/))) { const a = +m[1], b = +m[2]; if (a <= 12 && b <= 12 && a !== b) throw NA(`'${s}' can be read two ways: write ${m[3]}-${pad(b)}-${pad(a)} or ${m[3]}-${pad(a)}-${pad(b)}`); return day(m[3], b <= 12 ? b : a, b <= 12 ? a : b); }
  const rep = low.match(/^report (.+)$|^(.+) report$/), p = rep ? period(rep[1] || rep[2]) : period(low);
  if (!p) throw NA(`date '${s}' not understood: ${HELP}`);
  const key = p[1] ? `${p[0]}Q${p[1]}` : String(p[0]), row = ((info || {})[p[1] ? "quarters" : "years"] || {})[key] || {};
  if (rep) { if (!info) throw NA("a report date needs the company's report dates, which the chosen data source does not give"); if (!row.report) throw NA(`no report date on file for ${info.company}, ${key}`); return row.report; }
  let d; if (row.end) d = new Date(row.end + "T00:00:00Z"); else if (p[1]) d = utc(p[0], p[1] * 3, last(p[0], p[1] * 3)); else { const f = (info || {}).fye || 12; d = utc(p[0], f, last(p[0], f)); }
  if (d > t) throw NA(`${key} ends on ${isoOf(d)}, which is still to come`);
  return isoOf(d);
}

// ---------- ECB reference rates: free, no key, the ECB allows calls from the browser ----------
const ecbCache = new Map();
async function ecbSeries(cur, start, end) {
  if (cur === "EUR") return null;
  const k = `${cur}|${start}|${end}`; if (ecbCache.has(k)) return ecbCache.get(k);
  const p = (async () => {
    const u = `https://data-api.ecb.europa.eu/service/data/EXR/D.${cur}.EUR.SP00.A?startPeriod=${start}&endPeriod=${end}&format=csvdata`;
    let r; try { r = await fetch(u); } catch { throw NA("the ECB did not answer: check the internet connection"); }
    if (r.status === 404) throw NA(`the ECB has no reference rate for ${cur}`);
    if (!r.ok) throw NA(`the ECB answered ${r.status}`);
    const lines = (await r.text()).trim().split(/\r?\n/), h = lines.shift().split(","), di = h.indexOf("TIME_PERIOD"), vi = h.indexOf("OBS_VALUE");
    return lines.map(l => l.split(",")).filter(x => x[vi] !== "" && !isNaN(+x[vi])).map(x => [x[di], +x[vi]]);
  })();
  p.catch(() => ecbCache.delete(k)); ecbCache.set(k, p); return p;
}
/* 1 `from` buys `rate` of `to`, on the date or the last ECB day before it (same shape as the full kit's api/fx) */
async function ecbFx(params) {
  const a = String(params.from || "").trim().toUpperCase(), b = String(params.to || "").trim().toUpperCase();
  if (!a || !b) throw NA("give two currencies, e.g. SEK and EUR");
  if (![a, b].every(x => /^[A-Z]{3}$/.test(x))) throw NA("currencies are three letters, e.g. USD");
  const d = parseDate(params.date) || isoOf(new Date()), start = isoOf(new Date(new Date(d + "T00:00:00Z").getTime() - 10 * 864e5));
  if (a === b) return { from: a, to: b, rate: 1, date: d };
  const [sa, sb] = await Promise.all([ecbSeries(a, start, d), ecbSeries(b, start, d)]);
  const on = s => s && s.length ? s[s.length - 1] : null, ra = on(sa), rb = on(sb);
  if ((sa && !ra) || (sb && !rb)) throw NA(`no ECB rate ${a}/${b} on or before ${d}`);
  const when = [ra, rb].filter(Boolean).map(x => x[0]).sort()[0];
  return { from: a, to: b, rate: (rb ? rb[1] : 1) / (ra ? ra[1] : 1), date: when || d };   // ECB quotes units of the currency per euro
}

// ---------- MCP: any MCP server over Streamable HTTP, mapped path by path in Settings ----------
let mcpSession = null, rpcId = 1;
async function rpc(cfg, method, params, note) {
  const h = { "Content-Type": "application/json", Accept: "application/json, text/event-stream" };
  if (cfg.token) h.Authorization = "Bearer " + cfg.token;
  if (mcpSession && mcpSession.url === cfg.url && mcpSession.id) h["Mcp-Session-Id"] = mcpSession.id;
  const body = note ? { jsonrpc: "2.0", method, params } : { jsonrpc: "2.0", id: rpcId++, method, params };
  let r; try { r = await fetch(cfg.url, { method: "POST", headers: h, body: JSON.stringify(body) }); } catch { throw NA("the MCP server did not answer (or does not allow calls from Office: it must send CORS headers)"); }
  if (note) return null;
  if (r.status === 401 || r.status === 403) throw NA("the MCP server refused the token: check Data > Data source");
  if (r.status === 404 && mcpSession) { mcpSession = null; throw NA("the MCP session ended: recalculate to start a new one"); }
  if (!r.ok) throw NA(`the MCP server answered ${r.status}`);
  const sid = r.headers.get("Mcp-Session-Id"); if (sid) mcpSession = { url: cfg.url, id: sid };
  const type = r.headers.get("Content-Type") || "", txt = await r.text();
  let msg = null;
  if (/event-stream/.test(type)) { for (const ev of txt.split(/\r?\n\r?\n/)) { const d = ev.split(/\r?\n/).filter(l => l.startsWith("data:")).map(l => l.slice(5).trim()).join("\n"); if (!d) continue; try { const j = JSON.parse(d); if (j.id === body.id) msg = j; } catch { /* keep-alive */ } } }
  else { try { msg = JSON.parse(txt); } catch { throw NA("the MCP server did not answer in JSON"); } }
  if (!msg) throw NA("the MCP server gave no answer to the request");
  if (msg.error) throw NA(`MCP: ${msg.error.message || JSON.stringify(msg.error)}`);
  return msg.result;
}
let mcpReady = null;
async function mcpInit(cfg) {
  if (mcpReady && mcpReady.url === cfg.url) return mcpReady.p;
  mcpSession = null;
  const p = (async () => { await rpc(cfg, "initialize", { protocolVersion: "2025-03-26", capabilities: {}, clientInfo: { name: "analyst-kit", version: "team" } }); await rpc(cfg, "notifications/initialized", {}, true); })();
  mcpReady = { url: cfg.url, p }; p.catch(() => { mcpReady = null; }); return p;
}
/* "a.b.0.c" into an object; "" or "." is the object itself */
const dig = (o, path) => !path || path === "." ? o : String(path).split(".").reduce((x, k) => x == null ? undefined : x[/^\d+$/.test(k) && Array.isArray(x) ? +k : k], o);
/* args template: "{co}" is replaced by the parameter; "{date:iso}" by the date read the kit's way; an argument whose parameter is empty is left out */
function fill(tpl, params) {
  const one = v => { if (typeof v !== "string") return v; const m = v.match(/^\{(\w+)(?::(iso))?\}$/); if (m) { const x = params[m[1]]; return x === undefined || x === null || x === "" ? undefined : m[2] === "iso" ? parseDate(x) : x; } return v.replace(/\{(\w+)\}/g, (_, k) => params[k] ?? ""); };
  const walk = t => Array.isArray(t) ? t.map(walk) : t && typeof t === "object" ? Object.fromEntries(Object.entries(t).map(([k, v]) => [k, walk(v)]).filter(([, v]) => v !== undefined)) : one(t);
  return walk(tpl || {});
}
/* out: {key: "path"} picks fields; {key: {each: "path", row: ["a","b"]}} turns a list of objects into rows; no out = the result as it is */
function shape(res, out) {
  if (!out) return res;
  const o = {}; for (const [k, v] of Object.entries(out)) o[k] = v && typeof v === "object" && v.each !== undefined ? (dig(res, v.each) || []).map(r => v.row.map(f => dig(r, f))) : typeof v === "string" ? dig(res, v) : v;
  return o;
}
async function mcpGet(path, params, cfg) {
  if (!cfg.url) throw NA("no MCP server address: Data > Data source");
  const m = (cfg.map || {})[path]; if (!m || !m.tool) throw NA(`the MCP mapping has no tool for '${path}': Data > Data source`);
  await mcpInit(cfg);
  const r = await rpc(cfg, "tools/call", { name: m.tool, arguments: fill(m.args, params) });
  if (r && r.isError) throw NA("MCP tool: " + ((r.content || []).map(c => c.text).join(" ") || "failed").slice(0, 200));
  let res = r && r.structuredContent; if (res === undefined) { const t = ((r && r.content) || []).filter(c => c.type === "text").map(c => c.text).join(""); try { res = JSON.parse(t); } catch { res = t; } }
  if (m.result) res = dig(res, m.result);
  if (res && typeof res === "object" && res.error) throw NA(String(res.error));
  return shape(res, m.out);
}

// ---------- FactSet: the place to add it. Fields are kept; no endpoint is called until the adapter is written (PROVIDERS.md) ----------
const FACTSET = {}; // path -> async (params, cfg) => contract shape. Empty on purpose: fill from FactSet's API docs and test with a real key.
async function factsetGet(path, params, cfg) {
  const f = FACTSET[path]; if (!f) throw NA("FactSet adapter not set up yet (see PROVIDERS.md)");
  if (!cfg.user || !cfg.key) throw NA("FactSet needs a user name and API key: Data > Data source");
  return f(params, cfg);
}

/* the one entry point. Paths and their JSON: PROVIDERS.md */
async function get(path, params = {}) {
  const s = settings();
  if (path === "fx" && s.ecbFx) return ecbFx(params);
  if (s.source === "mcp") return mcpGet(path, params, s.mcp);
  if (s.source === "factset") return factsetGet(path, params, s.factset);
  throw NA(path === "fx" ? "no data source chosen: Analyst Kit > Data > Data source (or tick FX from the ECB)" : "no data source chosen: Analyst Kit > Data > Data source");
}
const label = () => { const s = settings(); return ({ none: "None", mcp: "MCP server", factset: "FactSet" }[s.source] || "None") + (s.ecbFx ? ", FX from the ECB" : ""); };
/* a quick try of the chosen source: the tools an MCP server offers, or an FX rate */
async function test() {
  const s = settings(), out = [];
  if (s.ecbFx) { const r = await ecbFx({ from: "EUR", to: "USD" }); out.push(`ECB: 1 EUR = ${r.rate.toFixed(4)} USD on ${r.date}`); }
  if (s.source === "mcp") { await mcpInit(s.mcp); const t = await rpc(s.mcp, "tools/list", {}); const names = ((t && t.tools) || []).map(x => x.name); out.push(`MCP: ${names.length} tools${names.length ? ": " + names.slice(0, 12).join(", ") + (names.length > 12 ? " …" : "") : ""}`); const miss = ["price", "fx", "num", "co"].filter(p => !(s.mcp.map || {})[p] && !(p === "fx" && s.ecbFx)); if (miss.length) out.push(`Not mapped yet: ${miss.join(", ")}`); }
  if (s.source === "factset") out.push("FactSet: the adapter is not written yet, so data functions say so.");
  if (s.source === "none" && !s.ecbFx) out.push("No source: data functions show #N/A with the reason.");
  return out;
}

// ---------- Excel to Word on one PC: what Excel sends is kept in this browser's storage ----------
const IK = "ak.items.", hashOf = s => { let h = 2166136261; for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619); } return (h >>> 0).toString(16).padStart(8, "0") + s.length.toString(16).slice(-4).padStart(4, "0"); };
const SLUG = /^[a-z0-9][a-z0-9-]{0,39}$/;
const readItem = id => { try { return JSON.parse(ls.get(IK + id) || "null"); } catch { return null; } };
const ids = () => { const out = []; try { for (let i = 0; i < root.localStorage.length; i++) { const k = root.localStorage.key(i); if (k && k.startsWith(IK) && !k.endsWith(".png")) out.push(k.slice(IK.length)); } } catch { /* no storage */ } return out; };
const visible = o => JSON.stringify([o.cells && o.cells.map(r => r.map(c => Object.fromEntries(Object.entries(c).filter(([k]) => !["v", "nf", "fc"].includes(k))))), o.text, o.png_sha]);
function forms(o) { if (o.kind === "number") return ["text"]; if (o.kind === "chart") return ["picture"]; return ["table"].concat(ls.get(IK + o.id + ".png") ? ["picture"] : []); }
function publish(o) {
  if (!o || typeof o !== "object") throw new Error("send an object");
  const id = String(o.id || "").trim().toLowerCase(); if (!SLUG.test(id)) throw new Error("id: lower-case letters, digits and hyphens");
  if (!["table", "number", "chart"].includes(o.kind)) throw new Error("kind must be table, number or chart");
  const keep = {}; ["title", "kind", "cells", "text", "value", "colwidths", "source", "workbook", "sheet", "address", "chart", "width_pt", "height_pt", "note", "as", "series", "cats", "axis_nf", "axis2_nf", "chart_title"].forEach(k => { if (o[k] !== undefined) keep[k] = o[k]; }); keep.id = id;
  let png = null; if (o.kind === "chart" || (o.kind === "table" && o.png_b64)) { png = String(o.png_b64 || ""); if (!/^iVBORw0KGgo/.test(png)) throw new Error("the chart image is not a PNG"); if (o.kind === "chart") keep.png_sha = hashOf(png); }
  if (o.kind === "table" && !(Array.isArray(keep.cells) && keep.cells.length)) throw new Error("a table needs cells");
  if (o.kind === "number" && (keep.text === undefined || keep.text === "")) throw new Error("a number needs text");
  keep.hash = hashOf(visible(keep)).slice(0, 12);
  const old = readItem(id), now = new Date().toISOString().replace(/\.\d+Z$/, "Z");
  const put = (k, v) => { if (!ls.set(k, v)) throw new Error("This PC's add-in storage is full: delete old items in Word (Linked figures) or send smaller charts."); };
  if (old && old.hash === keep.hash && old.title === keep.title && old.source === keep.source) { put(IK + id, JSON.stringify({ ...old, ...keep })); if (png) put(IK + id + ".png", png); return { id, hash: old.hash, changed: false, published_at: old.published_at }; }
  keep.published_at = now; keep.created_at = (old && old.created_at) || now;
  if (old) keep.previous = { hash: old.hash, published_at: old.published_at, text: old.text, cells: o.kind === "table" ? old.cells : null };
  if (png) put(IK + id + ".png", png); put(IK + id, JSON.stringify(keep));
  return { id, hash: keep.hash, changed: true, published_at: now };
}
function items(q) {
  const out = ids().map(readItem).filter(Boolean).map(o => { const s = {}; ["id", "title", "kind", "workbook", "sheet", "address", "published_at", "hash", "text", "source", "as"].forEach(k => s[k] = o[k] ?? null); s.forms = forms(o); if (o.kind === "table") s.size = `${o.cells.length}x${Math.max(...o.cells.map(r => r.length))}`; return s; })
    .filter(s => !q || JSON.stringify(s).toLowerCase().includes(String(q).toLowerCase()));
  out.sort((a, b) => (b.published_at || "").localeCompare(a.published_at || "")); return { items: out };
}
/* Fallback when Excel and Word do not share this storage: everything sent, as one text to paste in Word */
const B64 = { to: s => btoa(unescape(encodeURIComponent(s))), from: s => decodeURIComponent(escape(atob(s))) }, BUNDLE = "AKIT1:";
function bundle() {
  const list = ids().map(id => ({ o: readItem(id), png: ls.get(IK + id + ".png") })).filter(x => x.o);
  if (!list.length) throw new Error("Nothing has been sent yet: use Send to Word first.");
  return { text: BUNDLE + B64.to(JSON.stringify(list)), count: list.length };
}
function take(text) {
  const t = String(text || "").replace(/\s+/g, ""); if (!t.startsWith(BUNDLE)) throw new Error("That is not text from Copy for Word in Excel.");
  let list; try { list = JSON.parse(B64.from(t.slice(BUNDLE.length))); } catch (e) { throw new Error("The pasted text is cut off or changed: copy it again in Excel."); }
  if (!Array.isArray(list)) throw new Error("The pasted text is not a list of items.");
  let n = 0; for (const x of list) {
    const o = x && x.o; if (!o || !SLUG.test(String(o.id || "")) || !["table", "number", "chart"].includes(o.kind)) continue;
    if (x.png && !/^iVBORw0KGgo/.test(x.png)) continue;
    if (!ls.set(IK + o.id, JSON.stringify(o)) || (x.png && !ls.set(IK + o.id + ".png", x.png))) throw new Error("This PC's add-in storage is full: delete old items or paste fewer.");
    n++;
  }
  if (!n) throw new Error("Nothing in the pasted text could be read.");
  return { count: n };
}
const AKStore = {
  items, publish, forms, bundle, take,
  item: id => { const o = readItem(id); if (!o) throw new Error(`no published item '${id}' on this PC`); return o; },
  png: id => { const b = ls.get(IK + id + ".png"); if (!b) throw new Error("The chart image is missing on this PC: send it again from Excel."); return b; },
  remove: id => { const had = !!readItem(id); ls.del(IK + id); ls.del(IK + id + ".png"); return { deleted: had }; }
};
/* the panes' load()/post() paths, answered here instead of by a server */
async function local(method, path, body) {
  const [p, qs] = path.split("?"), q = Object.fromEntries(new URLSearchParams(qs || ""));
  if (method === "POST") { if (p === "items") return AKStore.publish(body); const m = p.match(/^items\/([a-z0-9-]+)\/delete$/); if (m) return AKStore.remove(m[1]); throw new Error(`unknown action ${p}`); }
  if (p === "items") return AKStore.items(q.q);
  const m = p.match(/^items\/([a-z0-9-]+)$/); if (m) return AKStore.item(m[1]);
  if (p === "ping") return { ok: true, version: "team" };
  return get(p, q);
}

root.AKData = { get, settings, save, onChange, label, test, parseDate, ecbFx, local, mcp: { rpc, init: mcpInit, fill, shape, dig, reset: () => { mcpReady = null; mcpSession = null; } }, FACTSET, DEFAULTS };
root.AKStore = AKStore;
if (typeof module === "object" && module.exports) module.exports = root.AKData;
})(typeof self !== "undefined" ? self : globalThis);
