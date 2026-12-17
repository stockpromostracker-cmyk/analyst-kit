/* Analyst Kit core: pure logic, no Office calls. Used by the panes, the custom functions and the node tests. */
(function (root, make) { if (typeof module === "object" && module.exports) module.exports = make(); else root.AKCore = make(); })(this, function () {
"use strict";
const isNum = v => typeof v === "number" && isFinite(v);
const isF = f => typeof f === "string" && f.length > 1 && f[0] === "=";

// ---------- periods: "2025", "2025A", "FY25", "Q3 2025", "3Q25", "2025Q3", "2025/3A", "Q3'25" ----------
function parsePeriod(x) {
  if (x === null || x === undefined || x === "" || typeof x === "boolean") return null;
  const s = String(x).trim().toUpperCase();
  const yr = y => { y = +y; if (y < 100) y += 2000; return y >= 1990 && y <= 2060 ? y : null; };
  const est = /\d(E|F)$/.test(s);
  let m;
  if ((m = s.match(/^Q([1-4])[\s\-/']*(?:FY)?(\d{4}|\d{2})[AEF]?$/)) || (m = s.match(/^([1-4])Q[\s\-/']*(\d{4}|\d{2})[AEF]?$/))) { const y = yr(m[2]); return y && { y, q: +m[1], est, key: `${y}Q${m[1]}` }; }
  if ((m = s.match(/^(\d{4})[\s\-/]*Q([1-4])[AEF]?$/)) || (m = s.match(/^(\d{4})\/([1-4])[AEF]?$/))) { const y = yr(m[1]); return y && { y, q: +m[2], est, key: `${y}Q${m[2]}` }; }
  if ((m = s.match(/^(?:FY\s*'?)?(\d{4})[AEF]?$/)) || (m = s.match(/^FY\s*'?(\d{2})[AEF]?$/))) { const y = yr(m[1]); return y && { y, q: 0, est, key: String(y) }; }
  return null;
}
/* a period, or a date cell: 46203 -> 2026Q2 */
const toPeriod = x => { if (isNum(x) && x > 30000 && x < 80000) { const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(x) * 864e5), y = d.getUTCFullYear(), q = Math.floor(d.getUTCMonth() / 3) + 1; return { y, q, est: false, key: `${y}Q${q}` }; } const t = typeof x === "string" && /^\s*(\d{4})-(\d\d)-\d\d\s*$/.exec(x); if (t) { const q = Math.ceil(t[2] / 3); return { y: +t[1], q, est: false, key: `${+t[1]}Q${q}` }; } return parsePeriod(x); };
/* a label style given by example: "2026/1A", "Q1 2026", "1Q26", "2026Q1", "FY26", "2026A". Any year and quarter will do. */
function styleOf(sample) {
  const s = String(blank(sample) ? "Q1 2026" : sample).trim(), p = parsePeriod(s); need(p, `style '${s}' not understood: write one label the way you want them, e.g. "2026/1A" or "Q1 2026"`);
  const suf = /[AEF]$/i.test(s) ? s.slice(-1) : "", core = suf ? s.slice(0, -1) : s, y4 = String(p.y), yy = y4.slice(2), four = core.includes(y4), yr = y => four ? String(y) : String(y).slice(2);
  const at = four ? core.indexOf(y4) : core.lastIndexOf(yy), pre = core.slice(0, at), post = core.slice(at + (four ? 4 : 2)), qn = (t, q) => p.q ? t.replace(String(p.q), q) : t;
  const est = /[a-z]/.test(suf) ? (suf === "a" ? "f" : suf) : suf === "A" ? "F" : suf, act = /[a-z]/.test(suf) ? "a" : "A";
  const tail = a => suf ? (a ? act : est) : "";
  return { dated: !!suf, year: !p.q, label: ({ y, q }, actual) => q ? (p.q ? qn(pre, q) + yr(y) + qn(post, q) : `Q${q} ${y}`) + tail(actual) : (p.q ? String(y) : pre + yr(y) + post) + tail(actual) };
}
/* which columns: Q quarters, Y years, QQQQY each year after its quarters, YQQQQ before them, YQQQQY one opening year and then QQQQY */
function layoutOf(s) {
  const t = String(blank(s) ? "Q" : s).toUpperCase().replace(/[\s+,]/g, ""); if (/^Q+$/.test(t)) return "Q"; if (/^Y+$/.test(t)) return "Y";
  need(["QQQQY", "YQQQQ", "YQQQQY"].includes(t), `layout '${s}' not understood: use "Q", "Y", "QQQQY", "YQQQQ" or "YQQQQY"`); return t;
}
function periodKeys(from, to, layout) {
  const a = toPeriod(from), b = toPeriod(to), L = layoutOf(layout); need(a, `first period '${from}' not understood, use 2023 or 2023Q1`); need(b, `last period '${to}' not understood, use 2028 or 2028Q4`);
  const out = [], Y = y => ({ y, q: 0, key: String(y) }), Q = (y, q) => ({ y, q, key: `${y}Q${q}` }), n0 = a.y * 4 + (a.q || 1) - 1, n1 = b.y * 4 + (b.q || 4) - 1; need(L === "Q" ? n1 >= n0 : b.y >= a.y, "the last period comes before the first"); need(b.y - a.y <= 60, "more than 60 years");
  if (L === "Q") for (let n = n0; n <= n1; n++) out.push(Q(Math.floor(n / 4), n % 4 + 1));
  else for (let y = a.y; y <= b.y; y++) { if (L === "Y" || (L === "YQQQQY" && y === a.y)) { out.push(Y(y)); continue; } if (L === "YQQQQ") out.push(Y(y)); for (let q = 1; q <= 4; q++) out.push(Q(y, q)); if (L !== "YQQQQ") out.push(Y(y)); }
  return out;
}
const iso = (y, m) => new Date(Date.UTC(y, m, 0)).toISOString().slice(0, 10);   // last day of month m
/* period end: the company's own when a report is on file, else worked out from its financial year; info = api/periods, or nothing for calendar dates */
function periodEnd(p, info) {
  if (!info) return { end: iso(p.y, p.q ? p.q * 3 : 12), own: false };
  const r = (p.q ? info.quarters : info.years)[p.key]; if (r) return { end: r.end, own: true };
  const any = Object.values(info.quarters)[0], m = info.fye || (p.q && any ? +any.end.slice(5, 7) : 0); need(m, `the financial year end of ${info.company} is not on file; leave the company out for calendar dates`);
  return { end: iso(p.y, p.q ? [p.q * 3 - 2, p.q * 3 - 1, p.q * 3].find(k => (k - m) % 3 === 0) : m), own: false };
}
/* info or a typed period decides what is actual; mixed layouts need a year that ends in the fourth calendar quarter */
function timeline(from, to, layout, sample, info, actual) {
  const L = layoutOf(layout), st = styleOf(sample), keys = periodKeys(from, to, layout), la = blank(actual) ? null : toPeriod(actual); need(blank(actual) || la, `last actual '${actual}' not understood, use 2026Q3`);
  if (info && L.length > 1) need(!info.fye || info.fye >= 10, `${info.company}'s financial year ends in month ${info.fye}, so the four calendar quarters do not add up to it; use "Q" or "Y"`);
  const num4 = p => p.y * 4 + (p.q || 4), upto = la ? num4(la) : info && info.last_q ? num4(parsePeriod(info.last_q)) : null, isAct = p => !p.q && !la && info && info.last_y ? p.y <= +info.last_y : upto !== null && num4(p) <= upto;
  if (st.dated) need(la || info && (keys.every(k => !k.q) ? info.last_y : info.last_q), info ? `no quarterly reports on file for ${info.company}: give the last reported quarter, e.g. "2026Q3"` : 'this style marks actuals and estimates: give the last reported quarter ("2026Q3") or the company');
  return keys.map(p => { const label = st.label(p, isAct(p)); return { ...p, label: /^\d{4}$/.test(label) ? +label : label, actual: isAct(p) }; });
}
function relabel(period, sample, shift, info, actual) {
  const p = toPeriod(period), st = styleOf(sample); need(p, `period '${period}' not understood, use 2025 or 2025Q3`); const k = Math.round(+shift || 0), n = p.y * 4 + p.q - 1 + k, r = p.q ? { y: Math.floor(n / 4), q: n % 4 + 1 } : { y: p.y + k, q: 0 };
  if (st.year && r.q) r.q = 0; r.key = r.q ? `${r.y}Q${r.q}` : String(r.y);
  const sure = !blank(actual) || info; if (st.dated && k) need(sure, 'this style marks actuals and estimates: give the last reported quarter ("2026Q3") or the company as the fourth argument');
  const l = sure && st.dated ? timeline(r.key, r.key, r.q ? "Q" : "Y", sample, info, actual)[0].label : st.label(r, !p.est); return /^\d{4}$/.test(l) ? +l : l;
}
/* the header row: most distinct periods among the first rows (or the rows above `before`) */
function findHeader(values, before) {
  const end = Math.min(values.length, before === undefined ? 15 : before);
  let best = null;
  for (let r = 0; r < end; r++) {
    const p = values[r].map(parsePeriod), n = new Set(p.filter(Boolean).map(x => x.key)).size;
    if (n >= 3 && (!best || n > best.n)) best = { row: r, periods: p, n };
  }
  return best;
}

// ---------- formulas ----------
const TOK = new RegExp([
  '("(?:[^"]|"")*")',                                                    // 1 string
  "(#(?:REF!|N/A|VALUE!|NAME\\?|DIV/0!|NUM!|NULL!|SPILL!|CALC!))",       // 2 error
  "([A-Za-z_][\\w.]*)\\(",                                               // 3 function
  "((?:'(?:[^']|'')+'!|(?:\\[[^\\]]+\\])?[A-Za-z_][\\w.]*!)?(?:\\$?[A-Za-z]{1,3}\\$?\\d+(?::\\$?[A-Za-z]{1,3}\\$?\\d+)?|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}|\\$?\\d+:\\$?\\d+))(?![\\w(])", // 4 reference
  "(\\d+\\.?\\d*(?:[eE][+-]?\\d+)?|\\.\\d+)",                            // 5 number
  "((?:'(?:[^']|'')+'!|[A-Za-z_][\\w.]*!)?[A-Za-z_\\\\][\\w.]*(?:\\[[^\\]]*\\])?)", // 6 name or table column
  "(<>|<=|>=|[-+*/^&=<>(),%{};:@#!]|\\s+|.)"                             // 7 operator
].join("|"), "g");
function tokens(f) {
  const out = []; let m; TOK.lastIndex = 1;
  while ((m = TOK.exec(f))) {
    const i = [1, 2, 3, 4, 5, 6, 7].find(k => m[k] !== undefined);
    if (i === 7 && /^\s+$/.test(m[7])) continue;
    out.push({ t: ["", "str", "err", "fn", "ref", "num", "name", "op"][i], v: m[i], at: m.index });
  }
  return out;
}
const STRUCT = new Set(("ROUND ROUNDUP ROUNDDOWN MROUND INT INDEX MATCH XMATCH VLOOKUP HLOOKUP XLOOKUP LOOKUP OFFSET LEFT RIGHT MID REPT CHOOSE TEXT DATE EDATE EOMONTH YEARFRAC " +
  "IFERROR IFNA LARGE SMALL QUARTILE PERCENTILE SEQUENCE TAKE DROP MOD SUBTOTAL AGGREGATE INDIRECT ADDRESS COLUMN ROW WEEKDAY FIND SEARCH SUBSTITUTE CHAR MAX MIN").split(" "));
const FINE = new Set([0, 1, 2, 3, 4, 10, 12, 100, 360, 365, 366, 1000, 10000, 1000000]);
/* numbers typed inside a formula that also refers to cells: "=B5*1.03" -> [1.03] */
function hardcodes(f) {
  if (!isF(f) || f.includes("…")) return [];
  const pos = /\b(COLUMN|ROW)S?\(/i.test(f);                              // =…COLUMN()-11…: a position, not an assumption
  const t = tokens(f); if (!t.some(x => x.t === "ref" || x.t === "name")) return [];
  const st = [], out = []; let brace = 0;
  t.forEach((x, i) => {
    if (x.t === "fn") return void st.push(x.v.toUpperCase().replace(/^_XLFN\./, ""));
    if (x.v === "(" && x.t === "op") return void st.push("");
    if (x.v === ")" && x.t === "op") return void st.pop();
    if (x.v === "{") brace++; if (x.v === "}") brace--;
    if (x.t !== "num" || brace > 0) return;
    const pct = t[i + 1] && t[i + 1].v === "%", v = +x.v / (pct ? 100 : 1);
    if (FINE.has(v) || (v > 0 && v <= 0.001) || (pos && Number.isInteger(v) && v < 100)) return;
    const fn = [...st].reverse().find(Boolean) || "";
    if (STRUCT.has(fn) || fn.startsWith("AK.")) return;
    const near = [t[i - 1], t[i + (pct ? 2 : 1)], t[i - 1] && t[i - 1].v === "-" ? t[i - 2] : null];
    if (near.some(n => n && n.t === "op" && /^(=|<>|<=|>=|<|>|\^)$/.test(n.v))) return;
    out.push(x.v + (pct ? "%" : ""));
  });
  return out;
}
const external = f => isF(f) && /'[^']*\[[^\]]+\][^']*'!|\[[^\]]+\][\w. ]*!/.test(f.replace(/"(?:[^"]|"")*"/g, '""'));
const pureLink = f => isF(f) && /^=[+]?(?:'(?:[^']|'')+'|[\w.\[\]]+)!\$?[A-Za-z]{1,3}\$?\d+$/.test(f);
/* colour class: input (typed number, or a sum of typed numbers), link (only points at another sheet), formula */
function classify(f, v) {
  if (isF(f)) {
    if (pureLink(f)) return "link";
    const t = tokens(f);
    if (isNum(v) && t.some(x => x.t === "num") && t.every(x => x.t === "num" || (x.t === "op" && /^[-+*/^()%]$/.test(x.v)))) return "input";
    return "formula";
  }
  return isNum(f) ? "input" : null;
}
const colNum = s => [...s.toUpperCase()].reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0);
const colName = n => { let s = ""; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - 1 - r) / 26; } return s; };
const addr = (r, c) => colName(c + 1) + (r + 1);                          // zero-based
/* relative form of a formula at zero-based (r,c), so copies along a row compare equal */
function relative(f, r, c) {
  if (!isF(f)) return f;
  const one = s => s.replace(/^(\$?)([A-Za-z]{1,3})?(\$?)(\d+)?$/, (_, a, C, b, R) => {
    if (C === undefined) { const fixed = a || b; return "R" + (fixed ? R : `[${R - r - 1}]`); }
    const cc = "C" + (a ? colNum(C) : `[${colNum(C) - c - 1}]`);
    return R === undefined ? cc : "R" + (b ? R : `[${R - r - 1}]`) + cc;
  });
  return "=" + tokens(f).map(x => {
    if (x.t !== "ref") return x.t === "fn" ? x.v + "(" : x.v;
    const k = x.v.lastIndexOf("!"), sh = k < 0 ? "" : x.v.slice(0, k + 1);
    return sh + x.v.slice(k + 1).split(":").map(one).join(":");
  }).join("");
}

// ---------- model scan ----------
const labelOf = row => { for (let c = 0; c < Math.min(4, row.length); c++) if (typeof row[c] === "string" && row[c].trim().length > 1) return row[c].trim(); return ""; };
const isErr = v => typeof v === "string" && /^#(REF!|N\/A|VALUE!|NAME\?|DIV\/0!|NUM!|NULL!|SPILL!|CALC!)/.test(v);
const KINDS = {
  error: "Cells showing an error", typed: "A typed number in a row of formulas", odd: "A formula unlike its neighbours",
  balance: "Balance sheet does not balance", check: "A check row that is not zero", tie: "Year does not match its quarters",
  cash: "Cash does not follow from the cash flow", impossible: "A figure that cannot be right", stuck: "Copied, but every column reads the same cell", timeline: "The period labels jump or repeat",
  status: "Actual or estimate looks wrong", hard: "A number typed inside a formula", external: "Links to another workbook"
};
/* sheet: {name, formulas, values, top, left} (top/left zero-based offset of the block). Findings: {kind, sheet, address, label, text} */
function scanSheet(s) {
  const F = s.formulas, V = s.values, top = s.top || 0, left = s.left || 0, out = [];
  const push = (kind, r, c0, c1, text) => out.push({ kind, sheet: s.name, address: addr(r + top, c0 + left) + (c1 > c0 ? ":" + addr(r + top, c1 + left) : ""), label: labelOf(V[r]), text, n: c1 - c0 + 1 });
  const runs = (r, kind, test, say) => {                                  // neighbouring hits with the same text become one finding
    let a = -1, key = null;
    for (let c = 0; c <= F[r].length; c++) {
      const k = c < F[r].length ? test(c) : null;
      if (k !== key) { if (key) push(kind, r, a, c - 1, say(key, a)); a = c; key = k; }
    }
  };
  const h = findHeader(V), per = h && h.periods;
  for (let r = 0; r < F.length; r++) {
    const row = F[r].map((f, c) => isF(f) && f === V[r][c] ? "" : f), any = row.some(isF);   // text that starts with "=" is not a formula
    runs(r, "error", c => isErr(V[r][c]) ? V[r][c] : null, k => `Shows ${k}`);
    if (!any) continue;
    const twin = {}; row.forEach((f, c) => { if (isF(f) && !/\b(COLUMN|ROW)S?\(/i.test(f) && tokens(f).some(t => t.t === "ref" && slides(t.v))) (twin[f] ??= []).push(c); });
    for (const [f, cs] of Object.entries(twin)) if (cs.length >= 6) push("stuck", r, cs[0], cs[cs.length - 1], `${cs.length} cells hold exactly ${short(f)}`);
    runs(r, "hard", c => hardcodes(row[c]).join(", ") || null, (k, c) => `${k} is typed inside ${short(row[c])}`);
    runs(r, "external", c => external(row[c]) ? "x" : null, (k, c) => short(row[c]));
    const rel = row.map((f, c) => isF(f) ? relative(f, r + top, c + left) : null), count = {};
    rel.forEach(x => { if (x) count[x] = (count[x] || 0) + 1; });
    for (let c = 1; c < row.length - 1; c++) {
      const L = rel[c - 1], R = rel[c + 1];
      if (!L || L !== R || rel[c] === L) continue;
      if (per && r > h.row) {                                             // a year between quarters, or a column outside the timeline, is meant to differ
        const p = per[c], a = per[c - 1], b = per[c + 1];
        if (!p || !a || !b || !!p.q !== !!a.q || !!p.q !== !!b.q) continue;
      } else if (count[L] < 5) continue;
      if (isNum(row[c])) push("typed", r, c, c, `${fmt(row[c])} is typed; both neighbours are formulas`);
      else if (rel[c] && count[rel[c]] === 1 && count[L] >= 3) push("odd", r, c, c, `${short(row[c])}, while its neighbours follow ${short(row[c - 1])}`);
    }
  }
  const errs = out.filter(f => f.kind === "error");
  if (errs.length > 12) {                                                 // a dead data feed is one finding, not three thousand
    const n = errs.reduce((a, f) => a + f.n, 0), rest = out.filter(f => f.kind !== "error");
    rest.push({ ...errs[0], text: `${n.toLocaleString("en-GB")} cells on this sheet show an error (first: ${errs[0].text.slice(6)})`, n });
    return rest.concat(balance(s), sanity(s));
  }
  return out.concat(balance(s), sanity(s));
}
const slides = v => v.slice(v.lastIndexOf("!") + 1).split(":").some(x => /^[A-Za-z]{1,3}\$?\d+$/.test(x));   // a reference whose column should move when copied to the right
/* columns that belong to the same table as the label: stop at the next text cell after the numbers have started */
function tableCols(row) { const out = []; let on = false; for (let c = 0; c < row.length; c++) { if (isNum(row[c])) { on = true; out.push(c); } else if (on && typeof row[c] === "string" && row[c].trim().length > 3 && !isErr(row[c])) break; } return out; }
const short = (f, n = 60) => f.length > n ? f.slice(0, n - 1) + "…" : f;
const fmt = v => isNum(v) ? v.toLocaleString("en-GB", { maximumFractionDigits: Math.abs(v) < 10 ? 3 : 1 }) : String(v);
const ASSETS = /^(total assets|summa tillgångar|tillgångar totalt)$/i;
const CLAIMS = /^(total (shareholders'? |shareholders’ )?(equity (and|&) (total )?liabilities|liabilities (and|&) (total )?(shareholders'? )?equity)|summa (eget kapital och skulder|skulder och eget kapital))$/i;
function balance(s) {
  const V = s.values, top = s.top || 0, left = s.left || 0, out = [], lab = V.map(labelOf);
  let a = -1;
  for (let r = 0; r < V.length; r++) {
    if (ASSETS.test(lab[r])) a = r;
    else if (CLAIMS.test(lab[r]) && a >= 0) {
      tableCols(V[r]).forEach(c => {
        const v = V[r][c], w = V[a][c];
        if (isNum(v) && isNum(w) && Math.abs(v - w) > Math.max(0.5, Math.abs(w) * 1e-4)) out.push({ kind: "balance", sheet: s.name, address: addr(r + top, c + left), label: lab[r], text: `${fmt(w)} in assets, ${fmt(v)} here: ${fmt(w - v)} apart`, n: 1 });
      });
      a = -1;
    } else if (/\b(check|kontroll)\b/i.test(lab[r])) {
      const nums = V[r].map((v, c) => [v, c]).filter(x => isNum(x[0])), bad = nums.filter(x => Math.abs(x[0]) > 0.5);
      if (nums.length >= 4 && bad.length && bad.length <= nums.length * 0.4) bad.forEach(([v, c]) => out.push({ kind: "check", sheet: s.name, address: addr(r + top, c + left), label: lab[r], text: `${fmt(v)}; the rest of the row is zero`, n: 1 }));
    }
  }
  return out;
}
/* cash against the cash flow, figures that cannot be right, and a broken timeline. Each rule learns from the row first, so reported oddities do not drown the real faults */
const CLOSE = /^(cash( and| &) cash equivalents|closing cash|cash at (the )?(end|year[- ]?end).*|cash,? end of (the )?(period|year)|likvida medel( vid periodens slut)?|cash balance)( \(.*\))?$/i, FLOW = /^((net )?(change|increase) in cash( and cash equivalents)?|(total |net )?cash ?flow for the (period|year)|net cash ?flow|periodens kassaflöde|årets kassaflöde)( \(.*\))?$/i, FXC = /(fx|currency|translation|exchange).*cash|cash.*(fx|currency|exchange)|kursdifferens/i;
const PLUS = /^(total )?(net sales|revenues?|total revenues?|sales|total assets|nettoomsättning|summa tillgångar|inventor(y|ies)|trade receivables|accounts receivable|cash and cash equivalents|shares outstanding.*|number of shares.*)$/i;
function sanity(s) {
  const V = s.values, top = s.top || 0, left = s.left || 0, out = [], h = findHeader(V); if (!h) return out; const at = (r, c) => addr(r + top, c + left), P = h.periods, lab = V.map((x, r) => r > h.row ? labelOf(x) : "");
  const add = (kind, r, c, text) => out.push({ kind, sheet: s.name, address: at(r, c), label: lab[r] || "", text, n: 1 }), one = re => { const l = lab.map((x, r) => re.test(x) ? r : -1).filter(r => r >= 0 && V[r].filter(isNum).length >= 3); return l; };
  const prev = P.map((p, c) => { if (!p) return -1; for (let k = c - 1; k >= 0; k--) if (P[k] && !!P[k].q === !!p.q) return P[k].y * 4 + P[k].q === (p.q ? p.y * 4 + p.q - 1 : (p.y - 1) * 4) ? k : -1; return -1; });
  const cl = one(CLOSE), fl = one(FLOW), fx = one(FXC); const best = {};                          // for each cash row the flow that ties most often, apart for estimates and reported periods (those carry currency effects)
  for (const a of cl) for (const b of fl) for (const x of [-1, ...fx]) { if (a === b || x === a || x === b) continue; for (const est of [true, false, null]) { const t = []; P.forEach((p, c) => { const k = prev[c]; if (!p || est !== null && p.est !== est || k < 0 || !isNum(V[a][c]) || !isNum(V[a][k]) || !isNum(V[b][c])) return; const d = V[a][c] - V[a][k] - V[b][c] - (x >= 0 && isNum(V[x][c]) ? V[x][c] : 0); t.push({ c, k, d, ok: Math.abs(d) <= Math.max(.15, Math.abs(V[a][c]) * .002) }); }); const ok = t.filter(z => z.ok).length; if (t.length >= 4 && ok >= 3 && ok >= t.length * .65 && (!best[a + "|" + est] || ok > best[a + "|" + est].ok)) best[a + "|" + est] = { a, b, t, ok }; } }
  const told = new Set(); for (const best_ of Object.values(best)) best_.t.filter(z => !z.ok && !best_.t.some(y => y.c === z.k && !y.ok && Math.abs(y.d + z.d) < 1e-6 * Math.max(1, Math.abs(z.d))) && !told.has(best_.a + "," + z.c) && told.add(best_.a + "," + z.c)).forEach(z => add("cash", best_.a, z.c, `${fmt(V[best_.a][z.k])} before and ${fmt(V[best_.b][z.c])} of cash flow give ${fmt(V[best_.a][z.c] - z.d)}; the cell shows ${fmt(V[best_.a][z.c])}`));
  V.forEach((row, r) => { const l = lab[r]; if (!l) return; const n = P.map((p, c) => p && isNum(row[c]) ? c : -1).filter(c => c >= 0); if (n.length < 4) return;
    if (PLUS.test(l) && n.filter(c => Math.abs(row[c]) > 1.5).length > n.length / 2) { const neg = n.filter(c => row[c] < 0); if (neg.length && neg.length <= n.length * .3) neg.forEach(c => add("impossible", r, c, `${fmt(row[c])}: ${l.toLowerCase()} cannot be below zero`)); }
    if (/^((adj\.?|adjusted|group|total) )?(gross margin|bruttomarginal)[ ,]*(%|\(%\))?$/i.test(l)) { const k = n.some(c => Math.abs(row[c]) > 5) && n.filter(c => Math.abs(row[c]) > 1.5).length > n.length / 2 ? 100 : 1; n.filter(c => row[c] > k * 1.0001).forEach(c => add("impossible", r, c, `A gross margin of ${fmt(row[c] / k * 100)}%`)); } });
  let q = null, y = null; P.forEach((p, c) => { if (!p) return; const o = p.q ? q : y, n = p.q ? p.y * 4 + p.q : p.y, step = o ? n - o.n : 1; if (step === 0 || step < 0 && step > -3 || step > 1 && step <= 4) out.push({ kind: "timeline", sheet: s.name, address: at(h.row, c), label: "Period labels", text: `${V[h.row][c]} comes after ${V[h.row][o.c]}`, n: 1 }); if (p.q) q = { n, c }; else y = { n, c }; });
  return out;
}
/* Is each period marked actual exactly when it should be? today: ISO date. info: report dates from the server, or null. rw: estimates() and history() from rewrite.js */
const dateOf = v => { if (isNum(v) && v > 30000 && v < 80000) return new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 864e5).toISOString().slice(0, 10); let m = /^(\d{4})-(\d\d)-(\d\d)/.exec(v); if (m) return m[0]; m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(v).trim()); return m ? `${m[3]}-${m[1].padStart(2, "0")}-${m[2].padStart(2, "0")}` : null; };
function scanStatus(sheets, today, info, rw) {
  const out = [], S = [], seen = {}, rep = {}, own = {}, days = (a, b) => (Date.parse(b) - Date.parse(a)) / 864e5, mid = l => [...l].sort((a, b) => a - b)[Math.floor(l.length / 2)] || 0, names = l => l.slice(0, 3).join(", ") + (l.length > 3 ? ` and ${l.length - 3} more` : "");
  for (const s of sheets) { const h = findHeader(s.values); if (!h) continue; const P = h.periods.map((p, c) => p && /\d\s*[AFE]$/i.test(String(s.values[h.row][c]).trim()) ? { ...p, c } : null).filter(Boolean); if (!P.some(p => p.est) || !P.some(p => !p.est)) continue; S.push({ s, h, P });
    s.values.forEach(r => { const l = labelOf(r), k = /^report date$/i.test(l) ? rep : /^period[- ]end( \(calendar\))?$/i.test(l) ? own : null; if (k) P.forEach(p => { const d = dateOf(r[p.c]); if (d && p.q) k[p.key] ??= d; }); }); P.forEach(p => { const l = seen[p.key] ??= []; if (!l.some(x => x.s === s)) l.push({ s, h, p }); }); }
  const add = (s, r, c, label, text, red, to) => out.push({ kind: "status", sheet: s.name, address: addr(r + (s.top || 0), c + (s.left || 0)), label, text, n: 1, red: !!red, ...(to ? { to } : {}) });
  for (const [key, l] of Object.entries(seen)) { const es = l.filter(x => x.p.est).length, { s, h, p } = es && es < l.length ? l.find(x => !!x.p.est === es * 2 <= l.length) : l[0], say = (t, red, to) => add(s, h.row, p.c, key, t, red, to), odd = l.find(x => !!x.p.est !== !!p.est);
    if (odd) { say(`Marked as ${p.est ? "an estimate" : "an actual"} here and as ${odd.p.est ? "an estimate" : "an actual"} on ${odd.s.name}`, true); continue; }
    if (!p.q) { const q = [1, 2, 3, 4].map(i => (seen[key + "Q" + i] || [{}])[0].p); if (q.every(Boolean)) { if (p.est && q.every(x => !x.est)) say("All four quarters are actuals, but the year is marked as an estimate", true, "A"); if (!p.est && q.some(x => x.est)) say(`The year is marked as an actual, but ${q.filter(x => x.est).map(x => x.key).join(", ")} ${q.filter(x => x.est).length > 1 ? "are estimates" : "is an estimate"}`, true, "F"); } continue; }
    const f = info && info.quarters[key], end = own[key] || f && f.end || iso(p.y, p.q * 3), r = f && f.report || rep[key];
    if (p.est && r && r < today && end < today && days(end, r) >= 0) say(`The report came out on ${r}, but the quarter is still marked as an estimate`, true, "A"); else if (p.est && !r && days(end, today) > 100) say(`The quarter ended on ${end}, more than three months ago, and is still marked as an estimate`);
    if (!p.est && end >= today) say(`Marked as an actual, but the quarter does not end until ${end}`, true, "F"); else if (!p.est && r && r > today && days(end, r) < 150) say(`Marked as an actual, but the report is not due until ${r}`, true, "F"); }
  for (const { s, h, P } of S) {                                                // a sheet where reported figures are typed: actual quarters are full, estimates empty
    const Q = P.filter(p => p.q), A = Q.filter(p => !p.est), F = Q.filter(p => p.est), typed = c => s.formulas.map((r, i) => i > h.row && isNum(r[c]) && labelOf(s.values[i]) ? i : -1).filter(i => i >= 0); if (A.length < 4 || !F.length) continue; const full = mid(A.slice(-9, -1).map(p => typed(p.c).length)); if (full < 3 || Math.min(...F.map(p => typed(p.c).length)) > full * .1) continue;
    A.slice(-2).forEach(p => { const b = A.slice(0, A.indexOf(p)).slice(-4); if (b.length < 3) return; const gone = s.values.map((r, i) => i).filter(i => i > h.row && s.formulas[i][p.c] === "" && labelOf(s.values[i]) && b.every(q => isNum(s.formulas[i][q.c]))); if (gone.length) add(s, gone[0], p.c, p.key, `Marked as an actual, but ${gone.length === 1 ? "one line is" : gone.length + " lines are"} empty that had a figure in each of the four quarters before: ${names(gone.map(i => labelOf(s.values[i])))}`, gone.length > full * .4); });
    F.forEach(p => { const t = typed(p.c); if (t.length) add(s, t[0], p.c, p.key, `${t.length === 1 ? "One reported figure is" : t.length + " reported figures are"} typed in, but the quarter is still marked as an estimate: ${names(t.map(i => labelOf(s.values[i])))}`); });
  }
  let last = null; for (const l of Object.values(seen)) { const p = l[0].p; if (p.q && !p.est && (!last || p.y * 4 + p.q > last.y * 4 + last.q)) last = p; }
  for (const s of sheets) s.values.forEach((r, i) => { if (last && /^latest report entered$/i.test(labelOf(r))) { const c = r.findIndex((x, j) => j && parsePeriod(x)), p = c > 0 && parsePeriod(r[c]); if (p && p.q && p.key !== last.key) add(s, i, c, "Latest report entered", `Says ${r[c]}, but the latest quarter marked as an actual is ${last.key}`); } });
  if (!rw) return out; const es = sheets.map(s => [s, rw.estimates(s)]).find(x => x[1]), hs = sheets.map(s => [s, rw.history(s)]).find(x => x[1]);
  if (es) for (const p of es[1]) { const [s] = es, R = p.rows, f = R.filter(x => isF(x.f)), both = R.filter(x => isNum(x.mine) && isNum(x.act)), hit = both.filter(x => Math.abs(x.mine - x.act) <= 1e-9 * Math.max(1, Math.abs(x.act))), gap = p.est ? [] : R.filter(x => isNum(x.mine) && x.a >= 0 && x.act === "");
    if (f.length) add(s, f[0].r, p.c, p.label, `MY ESTIMATE is a formula on ${f.length === 1 ? "one line" : f.length + " lines"}, so it moves with the model and is not a record: ${names(f.map(x => x.label))}`); if (hit.length >= 3 && hit.length >= both.length / 2) add(s, hit[0].r, p.c, p.label, `MY ESTIMATE equals the outcome exactly on ${hit.length} of ${both.length} lines; it looks filled in after the report`); if (gap.length) add(s, gap[0].a, p.c, p.label, `There is an estimate but no actual for ${names(gap.map(x => x.label))}`); }
  if (es && hs) { const [s, H] = hs, done = new Set(); for (const p of es[1]) if (!p.est) for (const x of p.rows) for (const h of H.rows) { if (h.p.key !== p.key || h.metric.toLowerCase() !== x.label.toLowerCase() || !isNum(x.act) || done.has(p.key + h.metric)) continue; if (h.act === "") { done.add(p.key + h.metric); add(s, h.r, H.at.act, `${p.label} ${h.metric}`, "The quarter is reported, but the history has no actual. Tools, Archive estimates fills it"); } else if (isNum(h.act) && Math.abs(h.act - x.act) > Math.max(/%/.test(h.metric) ? .0005 : .05, Math.abs(x.act) * .002)) { done.add(p.key + h.metric); add(s, h.r, H.at.act, `${p.label} ${h.metric}`, `The history says ${fmt(h.act)}; the model now says ${fmt(x.act)}. Restated, or typed wrong`); } } }
  return out;
}
/* Years against quarters, on one sheet or across sheets with the same row label. Learns from the row itself whether the year is the
   sum (P&L) or the last quarter (balance sheet); only then are the years that break the pattern listed. */
const RATIO = /%|margin|growth|yoy|y\/y|qoq|ratio|return|roic|roe\b|roce|multiple|per share|\beps\b|\bdps\b|\/share|price|rate|days|conversion|book-to-bill|yield|beta|wacc|shares|employees|turnover|\bev\/|\bp\/e|\bx\b/i;
function scanTies(sheets) {
  const Q = [], Y = [], out = [];
  for (const s of sheets) {
    const h = findHeader(s.values); if (!h) continue;
    const seen = {};
    s.values.forEach((row, r) => { if (r > h.row) { const l = labelOf(row).toLowerCase(); if (l) seen[l] = (seen[l] || 0) + 1; } });
    s.values.forEach((row, r) => {
      if (r <= h.row) return; const l = labelOf(row), k = l.toLowerCase(); if (!l || seen[k] > 1 || RATIO.test(l)) return;
      const q = {}, y = {};
      h.periods.forEach((p, c) => { if (p && isNum(row[c])) (p.q ? q : y)[p.key] = { v: row[c], c }; });
      if (Object.keys(q).length >= 8) Q.push({ s, r, k, l, q });
      if (Object.keys(y).length >= 2) Y.push({ s, r, k, l, y });
    });
  }
  const near = (a, b) => Math.abs(a - b) <= Math.max(0.15, Math.abs(b) * 0.002), done = new Set();
  for (const y of Y) for (const q of Q) {
    if (y.k !== q.k || (y.s !== q.s && q.s.values === y.s.values)) continue;
    const rows = Object.entries(y.y).map(([k, o]) => ({ k, o, qs: [1, 2, 3, 4].map(i => q.q[k + "Q" + i]) })).filter(x => x.qs.every(Boolean) && x.o.v && x.qs[3].v);
    if (rows.length < 3) continue;
    const modes = { "the sum of the quarters": a => a.reduce((p, x) => p + x.v, 0), "the fourth quarter": a => a[3].v };
    const best = Object.entries(modes).map(([n, f]) => ({ n, f, ok: rows.filter(x => near(f(x.qs), x.o.v)).length })).sort((a, b) => b.ok - a.ok)[0];
    if (best.ok === rows.length || best.ok < 2 || best.ok < rows.length * 0.65) continue;
    for (const x of rows) if (!near(best.f(x.qs), x.o.v)) {
      const a = addr(y.r + (y.s.top || 0), x.o.c + (y.s.left || 0)), id = y.s.name + a; if (done.has(id)) continue; done.add(id);
      out.push({ kind: "tie", sheet: y.s.name, address: a, label: y.l, est: !!(findHeader(y.s.values).periods[x.o.c] || {}).est && Math.abs(best.f(x.qs) - x.o.v) > Math.abs(x.o.v) * .02, sum: { sheet: q.s.name, last: best.n !== "the sum of the quarters", cells: x.qs.map(k => ({ r: q.r + (q.s.top || 0), c: k.c + (q.s.left || 0) })) }, text: `${x.k} is ${fmt(x.o.v)}; ${best.n}${q.s === y.s ? "" : ` on ${q.s.name}`} is ${fmt(best.f(x.qs))}`, n: 1 });
    }
  }
  return out;
}

// ---------- compare a model row with reported figures ----------
/* mine/rep: {key: number}. Finds the unit (m, k, units, bn) and sign that fit most periods. */
function compareRow(mine, rep) {
  const keys = Object.keys(mine).filter(k => isNum(mine[k]) && isNum(rep[k]));
  if (!keys.length) return { rows: [], scale: 1, unit: "m" };
  let best = null;
  for (const [unit, m] of [["m", 1], ["thousands", 1e3], ["units", 1e6], ["bn", 1e-3]]) for (const sg of [1, -1]) {
    const ok = keys.filter(k => Math.abs(mine[k] - rep[k] * m * sg) <= Math.max(0.06 * Math.max(1, m), Math.abs(rep[k] * m) * 0.005)).length;
    const err = keys.reduce((a, k) => a + Math.min(9, Math.abs(Math.log10((Math.abs(mine[k]) + 1e-9) / (Math.abs(rep[k] * m) + 1e-9)))), 0);
    if (!best || ok > best.ok || (ok === best.ok && err < best.err - 1e-9)) best = { unit, m, sg, ok, err };
  }
  const rows = keys.sort().map(k => { const r = rep[k] * best.m * best.sg, d = mine[k] - r; return { key: k, mine: mine[k], rep: r, diff: d, ok: Math.abs(d) <= Math.max(0.06 * Math.max(1, best.m), Math.abs(r) * 0.005) }; });
  return { rows, unit: best.unit, scale: best.m * best.sg, flipped: best.sg < 0 };
}

// ---------- formula edits and number formats ----------
const wrapped = f => /^=IFERROR\(/i.test(f) && matchParen(f, 8) === f.length - 1;
function matchParen(f, open) { let d = 0, q = false; for (let i = open; i < f.length; i++) { const c = f[i]; if (c === '"') q = !q; else if (!q && c === "(") d++; else if (!q && c === ")" && --d === 0) return i; } return -1; }
const wrapError = (f, alt = '"n.a."') => !isF(f) || wrapped(f) ? f : `=IFERROR(${f.slice(1)},${alt})`;
function unwrapError(f) {
  if (!isF(f) || !wrapped(f) || !/,\s*"n\.a\."\)$/.test(f)) return f;        // the model's own fallbacks, IFERROR(x,0), are left alone
  let d = 0, q = false, cut = -1;
  for (let i = 9; i < f.length - 1; i++) { const c = f[i]; if (c === '"' ) q = !q; else if (!q) { if ("({".includes(c)) d++; else if (")}".includes(c)) d--; else if (c === "," && d === 0) cut = i; } }
  return cut < 0 ? f : "=" + f.slice(9, cut);
}
const CYCLES = {
  number: ["#,##0.0;\\-#,##0.0;\\-", "#,##0;\\-#,##0;\\-", "#,##0.00;\\-#,##0.00;\\-", "#,##0.0;(#,##0.0);\\-"],
  percent: ["0.0%;\\-0.0%;\\-", "0%;\\-0%;\\-", "\\+0.0%;\\-0.0%;0.0%", "0.00%;\\-0.00%;\\-"],
  multiple: ['0.0"x";\\-0.0"x";\\-', '0.00"x";\\-0.00"x";\\-', '0"x";\\-0"x";\\-'],
  points: ['\\+0.0" pp";\\-0.0" pp";0.0" pp"', '\\+0" bps";\\-0" bps";0" bps"'],
  date: ["yyyy\\-mm\\-dd", "mmm yy", "d mmm yyyy"]
};
const normFmt = s => String(s || "").replace(/\\/g, "").replace(/"/g, "").toLowerCase();
function nextFormat(kind, current) { const l = CYCLES[kind], i = l.findIndex(x => normFmt(x) === normFmt(current)); return l[(i + 1) % l.length]; }
function decimals(f, by) {
  if (!f || f === "General") return by > 0 ? "0.0" : "0";
  return f.split(";").map(p => p.replace(/(0|#)(\.(0+))?(?=[^0#.]*$)/, (_, a, b, z) => { const n = Math.max(0, (z || "").length + by); return a + (n ? "." + "0".repeat(n) : ""); })).join(";");
}

// ---------- finance functions ----------
class NA extends Error {}
const need = (c, m) => { if (!c) throw new NA(m); };
const flat = a => (Array.isArray(a) ? a : [[a]]).flat();
const blank = v => v === "" || v === null || v === undefined;
const fin = {
  cagr(a, b, n) { need(isNum(a) && isNum(b) && isNum(n), "start, end and years must be numbers"); need(n > 0, "years must be above zero"); need(a > 0 && b > 0, "no growth rate when the start or end is zero or negative"); return Math.pow(b / a, 1 / n) - 1; },
  yoy(now, before) { need(isNum(now) && isNum(before), "both values must be numbers"); need(before > 0, "not meaningful: the earlier value is zero or negative"); return now / before - 1; },
  safediv(a, b, alt) { if (isNum(a) && isNum(b) && b !== 0) return a / b; if (!blank(alt)) return alt; throw new NA(b === 0 ? "divided by zero" : "both values must be numbers"); },
  ltm(range) { const v = flat(range).filter(x => !blank(x)); need(v.length >= 4, `needs four quarters, found ${v.length}`); const l = v.slice(-4); need(l.every(isNum), "one of the last four cells is not a number"); return l.reduce((a, x) => a + x, 0); },
  fy(values, periods, year, mode) {
    const v = flat(values), p = flat(periods).map(parsePeriod), y = parsePeriod(year); need(y && !y.q, "year not understood, use 2025"); need(v.length === p.length, "the values and the periods have different lengths");
    const got = [1, 2, 3, 4].map(q => { const i = p.findIndex(x => x && x.y === y.y && x.q === q); return i < 0 ? undefined : v[i]; }), miss = got.map((x, i) => isNum(x) ? 0 : i + 1).filter(Boolean), m = String(mode || "sum").toLowerCase();
    need(["sum", "end", "avg"].includes(m), "use \"sum\", \"end\" or \"avg\"");
    if (m === "end") { need(isNum(got[3]), `no Q4 ${y.y}`); return got[3]; }
    need(!miss.length, `Q${miss.join(", Q")} ${y.y} missing`); const s = got.reduce((a, x) => a + x, 0); return m === "avg" ? s / 4 : s;
  },
  revision(now, old, pts) { need(isNum(now) && isNum(old), "both values must be numbers"); if (pts) return (now - old) * 100; need(old !== 0, "the old estimate is zero"); return (now - old) / Math.abs(old); },
  fade(from, to, n, shape) { need(isNum(from) && isNum(to), "start and end must be numbers"); n = Math.round(n); need(n >= 1 && n <= 200, "steps must be 1 to 200"); const k = blank(shape) ? 1 : +shape; need(k > 0, "shape must be above zero"); return [Array.from({ length: n }, (_, i) => from + (to - from) * Math.pow((i + 1) / n, 1 / k))]; },
  implied(full, ytd) { need(isNum(full), "the full-year figure must be a number"); const v = flat(ytd).filter(x => !blank(x)); need(v.length && v.every(isNum), "the quarters so far must be numbers"); return full - v.reduce((a, x) => a + x, 0); }
};
/* one figure out of api/num. basis "latest" = restated when restated, "first" = as first reported */
function pickNum(d, period, basis) {
  const p = parsePeriod(period); need(p, `period '${period}' not understood, use 2025 or 2025Q3`);
  const list = p.q ? d.quarterly : d.annual, r = list.find(x => x.period === p.key), b = String(basis || "latest").toLowerCase();
  need(b === "latest" || b === "first", 'basis is "latest" or "first"');
  need(r, `${d.company}: no ${d.item} for ${p.key}` + (list.length ? ` (on file: ${list[0].period} to ${list[list.length - 1].period})` : p.q ? " (no quarterly figures on file)" : " (no annual reports on file)"));
  const v = b === "first" ? r.first_reported_m ?? (r.restated ? null : r.value_m) : r.value_m;
  need(isNum(v), r.note || `${p.key} is not on file`);
  return { value: v, row: r };
}

// ---------- what a formula adds up: evaluated from the cells it reads ----------
/* cells(ref) gives {v: number|string|"", rows: values[][], } for a ref. parts: the terms at the top level with sign and value; ok false when a function is not known here */
function explain(f, cells) {
  const T = tokens(f); let i = 0; const refs = [];
  const bad = w => { const e = new Error(w); e.unknown = true; throw e; }, n = v => Array.isArray(v) ? n(v.length === 1 && v[0].length === 1 ? v[0][0] : bad("range")) : v === "" || v === null || v === undefined ? 0 : v === true ? 1 : v === false ? 0 : isErr(v) ? bad("an error") : isNum(v) ? v : String(v).trim() !== "" && isFinite(v) ? +v : bad("text");
  const flat = a => a.flatMap(v => Array.isArray(v) ? v.flat().filter(isNum) : [n(v)]);
  const FN = { SUM: a => flat(a).reduce((x, y) => x + y, 0), AVERAGE: a => { const l = flat(a); return l.length ? l.reduce((x, y) => x + y, 0) / l.length : bad("nothing to average"); }, MIN: a => Math.min(...flat(a)), MAX: a => Math.max(...flat(a)), ABS: a => Math.abs(n(a[0])), ROUND: a => { const k = 10 ** n(a[1] ?? 0), v = n(a[0]); return Math.sign(v) * Math.round(Math.abs(v) * k + 1e-9) / k; }, N: a => n(a[0]), PRODUCT: a => flat(a).reduce((x, y) => x * y, 1) };
  const peek = () => T[i] && T[i].v, op = v => T[i] && T[i].t === "op" && T[i].v === v;
  function args() { const a = []; if (op(")")) { i++; return a; } for (;;) { a.push(cmp()); if (op(",") || op(";")) { i++; continue; } if (op(")")) { i++; return a; } bad("a part of the formula"); } }
  function atom() {
    const t = T[i]; if (!t) bad("the end of the formula"); i++;
    if (t.t === "num") return parseFloat(t.v); if (t.t === "str") return t.v.slice(1, -1); if (t.t === "ref") { const v = cells(t.v); if (v === undefined) bad(t.v); refs.push(t.v); return v; }
    if (t.t === "fn") { const k = t.v.replace(/\($/, "").replace(/^_xlfn\./i, "").toUpperCase();
      if (k === "IFERROR" || k === "IFNA") { const a0 = i; try { const v = cmp(); skip(); return v; } catch (e) { i = a0; bad(k); } }
      if (k === "IF") { const c = cmp(); if (!op(",") && !op(";")) bad("IF"); i++; if (truth(c)) { const v = cmp(); skip(); return v; } hop(); if (op(")")) { i++; return false; } i++; const v = cmp(); skip(); return v; }
      if (!FN[k]) bad(k); return FN[k](args()); }
    if (t.v === "(") { const v = cmp(); if (!op(")")) bad("a bracket"); i++; return v; } if (t.v === "-") return -n(pow()); if (t.v === "+") return n(pow()); bad(t.v);
  }
  const truth = v => typeof v === "boolean" ? v : !!n(v);
  const hop = () => { let d = 0; while (T[i]) { const t = T[i]; if (t.v === "(" || t.t === "fn") d++; else if (t.v === ")") { if (!d) return; d--; } else if (!d && (t.v === "," || t.v === ";")) return; i++; } };   // past one argument
  const skip = () => { for (hop(); op(",") || op(";"); hop()) i++; if (!op(")")) bad("a bracket"); i++; };
  function pct() { let v = atom(); while (op("%")) { i++; v = n(v) / 100; } return v; }
  function pow() { let v = pct(); while (op("^")) { i++; v = n(v) ** n(pct()); } return v; }
  function mul() { let v = pow(); while (op("*") || op("/")) { const o = T[i++].v, w = n(pow()); if (o === "/" && !w) bad("division by zero"); v = o === "*" ? n(v) * w : n(v) / w; } return v; }
  function add() { let v = mul(); while (op("+") || op("-")) { const o = T[i++].v, w = n(mul()); v = o === "+" ? n(v) + w : n(v) - w; } return v; }
  function cmp() { let v = add(); const C2 = { "=": (a, b) => a === b, "<>": (a, b) => a !== b, "<": (a, b) => a < b, ">": (a, b) => a > b, "<=": (a, b) => a <= b, ">=": (a, b) => a >= b }; while (T[i] && C2[peek()]) { const o = T[i++].v, w = add(), q = z => typeof z === "string" ? z.toLowerCase() : n(z); v = C2[o](q(v), q(w)); } return v; }
  const parts = []; let op0 = "+"; if (op("-")) { op0 = "-"; i++; } else if (op("+")) i++;
  const at = k => T[k] ? T[k].at : f.length;
  for (;;) {                                                                // terms at the top: a ± b ± c
    const s = i, r0 = refs.length, p = { op: op0 }; try { p.value = n(mul()); } catch (e) { if (!e.unknown) throw e; p.unknown = e.message; i = s; let d = 0; while (T[i]) { const t = T[i]; if (t.v === "(" || t.t === "fn") d++; else if (t.v === ")") d--; else if (!d && i > s && (t.v === "+" || t.v === "-") && !(T[i - 1].t === "op" && T[i - 1].v !== ")" && T[i - 1].v !== "%")) break; i++; } }
    p.text = f.slice(at(s), at(i)).trim(); p.refs = refs.slice(r0); p.only = i - s === 1 && T[s].t === "ref"; p.sum = /^SUM\([^(),;]+\)$/i.test(p.text) ? p.text.slice(4, -1) : ""; parts.push(p);
    if (op("+") || op("-")) { op0 = T[i++].v; continue; } break;
  }
  const whole = i >= T.length; if (!whole) parts.forEach(p => { p.unknown ||= "the rest of the formula"; });
  const known = whole && parts.every(p => !p.unknown); return { parts, known, total: known ? parts.reduce((a, p) => a + (p.op === "-" ? -p.value : p.value), 0) : null };
}
/* the AK calls in a formula with their arguments as text */
function akCalls(f) {
  const out = [], re = /(?:^|[^A-Za-z0-9_.])(?:_xldudf_)?AK[._]([A-Z]+)\(/gi; let m;
  while ((m = re.exec(f))) { let d = 1, q = "", k = re.lastIndex, s = k; const a = []; for (; k < f.length && d; k++) { const c = f[k]; if (q) { if (c === q) q = ""; continue; } if (c === '"' || c === "'") q = c; else if (c === "(") d++; else if (c === ")") { d--; if (!d) { if (k > s || a.length) a.push(f.slice(s, k).trim()); } } else if (d === 1 && (c === "," || c === ";")) { a.push(f.slice(s, k).trim()); s = k + 1; } } out.push({ fn: m[1].toUpperCase(), args: a, text: f.slice(re.lastIndex - m[1].length - 4, k).replace(/^[^A]*/i, "") }); }
  return out;
}

// ---------- Excel -> Word ----------
const slug = s => String(s || "").toLowerCase().replace(/å|ä/g, "a").replace(/ö|ø/g, "o").replace(/æ/g, "ae").replace(/&/g, " and ").replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 40).replace(/-+$/, "");
const tagOf = (id, hash) => `ak:${id}:${hash}`;
const parseTag = t => { const m = /^ak:([a-z0-9-]+):([0-9a-f]+)(?::([ptoc]))?$/.exec(t || ""); return m && { id: m[1], hash: m[2], form: m[3] || "" }; };   // form: p picture, t tabbed, o Excel object, c Word chart
// ---------- chart series: refs are {sheet, r, c, h, w}, dir "row" when the periods run across ----------
const parseRef = s => { const t = String(s || "").replace(/^=/, "").trim(), k = t.lastIndexOf("!"), sheet = k < 0 ? "" : t.slice(0, k).replace(/^'|'$/g, "").replace(/''/g, "'"), m = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/.exec(t.slice(k + 1)); if (!m || (k > 0 && !/^(?:'(?:[^']|'')+'|[^'!,:]+)$/.test(t.slice(0, k)))) return null;                    // several ranges are not one series range
  const r = +m[2] - 1, c = colNum(m[1]) - 1, r2 = m[4] ? +m[4] - 1 : r, c2 = m[3] ? colNum(m[3]) - 1 : c; return { sheet, r, c, h: r2 - r + 1, w: c2 - c + 1 }; };
const refText = o => addr(o.r, o.c) + (o.h * o.w > 1 ? ":" + addr(o.r + o.h - 1, o.c + o.w - 1) : "");
const dirOf = (vals, cat) => vals.w > vals.h ? "row" : vals.h > vals.w ? "col" : cat && cat.r !== vals.r && cat.c === vals.c ? "row" : "col";
/* moves the two ends by a and b periods */
const moveRef = (o, dir, a, b) => { const row = dir === "row", n = (row ? o.w : o.h) - a + b, at = (row ? o.c : o.r) + a; if (n < 1) throw new Error("One period has to stay in the chart."); if (at < 0) throw new Error("The chart already starts at the edge of the sheet."); return row ? { ...o, c: at, w: n } : { ...o, r: at, h: n }; };
/* the series the selected cells stand for: one per selected row (or column), over the same periods as the chart */
const likeRef = (sel, o, dir) => Array.from({ length: dir === "row" ? sel.h : sel.w }, (_, i) => dir === "row" ? { ...o, sheet: sel.sheet, r: sel.r + i } : { ...o, sheet: sel.sheet, c: sel.c + i });
const THEMES = {
  red: { name: "Redeye", band: "DE4147", head: "24242E", font: "Inter 18pt", size: 16 },
  plain: { name: "Document font", band: "3F3F46", head: "3F3F46", font: "", size: 0 }
};
const x = s => String(s ?? "").replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const hex = c => /^#?[0-9a-f]{6}$/i.test(c || "") ? c.replace("#", "").toUpperCase() : "";
const lum = h => { const n = [0, 2, 4].map(i => parseInt(h.slice(i, i + 2), 16)); return (n[0] * 299 + n[1] * 587 + n[2] * 114) / 1000; };
/* item.cells: rows of {t text, n is number, b, i, fill, al}. Input colours from the model are dropped: in a note every figure is dark. */
function tableXml(item, theme, withSource = true) {
  const T = THEMES[theme] || THEMES.red, rows = item.cells, nc = Math.max(...rows.map(r => r.length)), src = withSource && item.source;
  const w = Array.from({ length: nc }, (_, c) => Math.max(1, (item.colwidths || [])[c] || 50)), tot = w.reduce((a, b) => a + b, 0), tw = w.map(v => Math.round(v / tot * 9000));
  const numeric = Array.from({ length: nc }, (_, c) => { const b = rows.slice(1).map(r => r[c]).filter(k => k && k.t !== ""); return c > 0 && b.length > 0 && b.filter(k => k.n || /^(n\.?[am]\.?|[-–])$/i.test(k.t)).length >= b.length / 2; });
  const rpr = (o) => `<w:rPr>${T.font ? `<w:rFonts w:ascii="${T.font}" w:hAnsi="${T.font}" w:cs="${T.font}"/>` : ""}${o.b ? "<w:b/>" : ""}${o.i ? "<w:i/>" : ""}<w:color w:val="${o.c}"/>${T.size ? `<w:sz w:val="${o.s || T.size}"/>` : ""}</w:rPr>`;
  const isBand = r => { const f = r.map(k => hex(k && k.fill)).filter(Boolean); return f.length >= r.length / 2 && f.some(h => lum(h) < 150); };
  const labels = r => r && !isBand(r) && !r.some((k, i) => i && k && k.n) && r.some((k, i) => i && k && /\d/.test(k.t));
  const firstHead = !isBand(rows[0]) ? 0 : rows.length > 2 && labels(rows[1]) ? 1 : -1;   // under a band, the next row is a header only when it holds labels such as 2025
  const body = rows.map((r, ri) => {
    const band = isBand(r), head = ri === firstHead && rows.length > 1, last = ri === rows.length - 1;
    const line = head ? `<w:bottom w:val="single" w:sz="6" w:space="0" w:color="${T.head}"/>` : last ? (src ? `<w:bottom w:val="nil"/>` : `<w:bottom w:val="single" w:sz="6" w:space="0" w:color="BFBFBF"/>`) : `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="DCDCDC"/>`;
    return `<w:tr><w:trPr><w:cantSplit/>${ri <= Math.max(0, firstHead) ? "<w:tblHeader/>" : ""}</w:trPr>` + Array.from({ length: nc }, (_, c) => {
      const k = r[c] || { t: "" }, f = band ? T.band : hex(k.fill), light = f && f !== "FFFFFF" && lum(f) > 225 ? f : band ? f : "";
      const al = c === 0 ? "left" : k.n || numeric[c] ? "right" : k.al === "Right" ? "right" : k.al === "Center" ? "center" : "left";
      return `<w:tc><w:tcPr><w:tcW w:w="${tw[c]}" w:type="dxa"/><w:tcBorders>${line}</w:tcBorders>${light ? `<w:shd w:val="clear" w:color="auto" w:fill="${light}"/>` : ""}<w:vAlign w:val="center"/></w:tcPr>` +
        `<w:p><w:pPr>${last && !src ? "" : "<w:keepNext/>"}<w:spacing w:before="20" w:after="20" w:line="240" w:lineRule="auto"/><w:jc w:val="${al}"/></w:pPr><w:r>${rpr({ b: k.b || band || head, i: k.i, c: band ? "FFFFFF" : "24242E" })}<w:t xml:space="preserve">${x(k.t)}</w:t></w:r></w:p></w:tc>`;
    }).join("") + "</w:tr>";
  }).join("");
  const srcP = src ? `<w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="6" w:space="1" w:color="BFBFBF"/></w:pBdr><w:spacing w:before="20" w:after="120" w:line="240" w:lineRule="auto"/></w:pPr><w:r>${rpr({ i: 1, c: "808080", s: 14 })}<w:t xml:space="preserve">${x(/^source/i.test(item.source) ? item.source : "Source: " + item.source)}</w:t></w:r></w:p>` : "";
  return `<w:sdt><w:sdtPr><w:alias w:val="${x((item.title || item.id).slice(0, 60))}"/><w:tag w:val="${tagOf(item.id, item.hash)}"/></w:sdtPr><w:sdtContent><w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="50" w:type="dxa"/><w:right w:w="50" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
    `<w:tblGrid>${tw.map(v => `<w:gridCol w:w="${v}"/>`).join("")}</w:tblGrid>${body}</w:tbl>${srcP}</w:sdtContent></w:sdt>`;
}
const wrapPackage = inner => `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>` +
  `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${inner}</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>`;
/* cell texts that differ between a Word table (array of arrays) and the published item; null when the shape changed */
function tableDiff(now, item) {
  const c = item.cells, nc = Math.max(...c.map(r => r.length));
  if (now.length !== c.length || now.some(r => r.length !== nc)) return null;
  const out = []; c.forEach((r, i) => { for (let j = 0; j < nc; j++) { const t = r[j] ? r[j].t : ""; if (String(now[i][j]).trim() !== String(t).trim()) out.push({ r: i, c: j, from: now[i][j], to: t }); } });
  return out;
}
const serial = iso => Math.round((Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 864e5);

/* the ones that leave no room for judgement: shown in red at the top */
const clear = f => ["balance", "cash", "impossible", "stuck", "timeline"].includes(f.kind) || f.kind === "tie" && !!f.est || !!f.red;
/* a formula as it would read when copied dr rows down and dc columns right */
function slide(f, dr, dc) {
  if (!isF(f)) return f; let out = f, off = 0;
  for (const t of tokens(f)) { if (t.t !== "ref") continue; const k = t.v.lastIndexOf("!") + 1, n = t.v.slice(0, k) + t.v.slice(k).split(":").map(p => p.replace(/^(\$?)([A-Za-z]{1,3})?(\$?)(\d+)?$/, (m, a, c, b, r) => c === undefined ? (a || b ? m : String(+r + dr)) : a + (a ? c : colName(colNum(c) + dc)) + b + (r === undefined ? "" : b ? r : +r + dr))).join(":"); out = out.slice(0, t.at + off) + n + out.slice(t.at + off + t.v.length); off += n.length - t.v.length; }
  return out;
}
/* what would put a finding right: {say, set: [{s, r, c, f}] where one click is safe to try, btn}. Nothing is written here. B: the blocks that were read */
function suggest(x, B) {
  const b = B.find(k => k.name === x.sheet), o = parseRef(x.address); if (!b || !o) return null; const top = b.top || 0, left = b.left || 0, r = o.r - top, c = o.c - left, F = b.formulas, V = b.values, fa = (i, j) => F[i] && F[i][j] !== undefined ? F[i][j] : "", cell = (i, j, f) => ({ s: b.name, r: i + top, c: j + left, f }), at = (i, j) => addr(i + top, j + left), f = fa(r, c);
  const side = () => { const l = fa(r, c - 1), k = fa(r, c + 1); return isF(l) && !/#REF!/.test(l) ? slide(l, 0, 1) : isF(k) && !/#REF!/.test(k) ? slide(k, 0, -1) : ""; };
  /* a typed number whose sign is unlike the rest of its row */
  const odd = (i, j) => { const v = fa(i, j); if (!isNum(v) || !v) return false; const n = (V[i] || []).filter((q, k) => k !== j && isNum(q) && q); return n.length >= 4 && n.filter(q => Math.sign(q) !== Math.sign(v)).length >= n.length * .8; };
  const signs = g => isF(g) ? tokens(g).filter(t => t.t === "ref").map(t => parseRef(t.v)).filter(q => q && (!q.sheet || q.sheet === b.name) && q.h * q.w === 1).map(q => [q.r - top, q.c - left]).filter(([i, j]) => odd(i, j)) : [];
  switch (x.kind) {
    case "typed": case "odd": { const n = side(); return n && n !== f ? { say: `${x.kind === "typed" ? "If it is an assumption of yours, Ignore. Otherwise the" : "The"} neighbours would give ${short(n, 90)}`, set: [cell(r, c, n)], btn: "Put it in" } : null; }
    case "stuck": { const set = []; for (let j = c + 1; j < c + o.w; j++) if (fa(r, j) === f) set.push(cell(r, j, slide(f, 0, j - c))); return set.length ? { say: `If ${at(r, c)} is right, the next cell should read ${short(set[0].f, 80)}, and so on to the right`, set, btn: `Correct ${set.length} cells` } : null; }
    case "impossible": { const l = odd(r, c) ? [[r, c]] : signs(f); if (l.length) { const [i, j] = l[0], v = fa(i, j); return { say: `${labelOf(V[i]) || at(i, j)} in ${at(i, j)} is ${fmt(v)}, the opposite sign of the rest of its row. It should probably be ${fmt(-v)}`, set: [cell(i, j, -v)], btn: "Change the sign" }; } return { say: isF(f) ? "Use Audit cell to see which input is off" : "Compare it with the report" }; }
    case "balance": { const t = /: ([-\d,.]+) apart/.exec(x.text); let a = -1; for (let i = r - 1; i >= 0; i--) if (ASSETS.test(labelOf(V[i]))) { a = i; break; } const d = a < 0 ? null : V[a][c] - V[r][c]; if (d === null || !t) return null; const near = (p, q) => Math.abs(Math.abs(p) - Math.abs(q)) < Math.max(.05, Math.abs(q) * 5e-4), hit = (k) => { for (let i = Math.max(0, a - 40); i < r; i++) if (i !== a && isNum(V[i][c]) && V[i][c] && near(V[i][c], k)) return i; return -1; };
      const i1 = hit(d), i2 = hit(d / 2), typed = [a, r].filter(i => isNum(fa(i, c)) && F[i].filter(isF).length >= 3), prev = c > 0 && isNum(V[a][c - 1]) && isNum(V[r][c - 1]) ? V[a][c - 1] - V[r][c - 1] : null;
      return { say: i1 >= 0 ? `${labelOf(V[i1])} (${at(i1, c)}) is exactly the difference: it is probably left out of a total, or counted twice` : i2 >= 0 ? `${labelOf(V[i2])} (${at(i2, c)}) is half the difference: it probably has the wrong sign` : typed.length ? `${labelOf(V[typed[0]])} is typed here and calculated elsewhere in the row` : prev !== null && Math.abs(prev - d) < .05 && Math.abs(d) > .05 ? "The same gap as the period before, so the fault is there or earlier" : prev !== null && Math.abs(prev) < .05 ? `The period before balances, so look at what is new in ${at(h0(b), c)}` : "Compare each line with the report, totals first" }; }
    case "cash": { const t = /give ([-\d,.]+);/.exec(x.text); return { say: isF(f) ? "A line is missing from the cash flow, or a currency effect is not in it. Use Audit cell" : `The figure is typed. Check it against the report; if the cash flow is right it should be ${t ? t[1] : "the sum"}, plus any currency effect` }; }
    case "tie": { const u = x.sum; if (!u) return null; const same = u.sheet === x.sheet ? "" : /^\w+$/.test(u.sheet) ? u.sheet + "!" : `'${u.sheet.replace(/'/g, "''")}'!`, q = u.cells, run = q.every((k, i) => !i || k.r === q[0].r && k.c === q[i - 1].c + 1), n = u.last ? `=${same}${addr(q[3].r, q[3].c)}` : run ? `=SUM(${same}${addr(q[0].r, q[0].c)}:${addr(q[3].r, q[3].c)})` : "=" + q.map(k => same + addr(k.r, k.c)).join("+"); return n === f ? { say: "The formula is right, so one of the quarters is off" } : { say: isF(f) ? `Now ${short(f, 60)}. From the quarters it would be ${n}` : `The year is typed. From the quarters it would be ${n}. If the year is right, one of the quarters is off`, ...(isF(f) || x.est ? { set: [cell(r, c, n)], btn: "Use the quarters" } : {}) }; }
    case "check": return { say: "The fault is in this column only. Audit cell shows the two sides" };
    case "error": { const e = String(V[r][c]), n = side(); if (/^#REF/.test(e) && isF(f) && /#REF!/.test(f)) return n ? { say: `The cell it pointed at is gone. The neighbours have ${short(n, 80)}`, set: [cell(r, c, n)], btn: "Put it in" } : { say: "The cell it pointed at has been deleted. Point the formula at the new one" }; if (/^#DIV/.test(e)) return o.w === 1 && isF(f) ? { say: "Division by zero or an empty cell. Fill the cell below the line, or show n.a. here", set: [cell(r, c, wrapError(f))], btn: "Show n.a." } : { say: "Division by zero or an empty cell. Format, Show n.a. on errors changes the whole row" }; if (/^#NAME/.test(e)) return { say: /AK\./i.test(f) ? 'Tools, "AK cells show #NAME?" enters it again' : "A name or function Excel does not know: look for a spelling mistake or an add-in that is not loaded" }; if (/^#N\/A/.test(e)) return { say: /AK\./i.test(f) ? "Audit cell gives the reason" : "The lookup finds no match: the label is spelt differently or the period is missing" }; if (/^#VALUE/.test(e)) return { say: "One of the cells it uses holds text. Audit cell lists them" }; return { say: "Audit cell shows where it starts" }; }
    case "timeline": { const j = (() => { for (let k = c - 1; k >= 0; k--) { const p = parsePeriod(V[r][k]), q = parsePeriod(V[r][c]); if (p && q && !!p.q === !!q.q) return k; } return -1; })(); if (j < 0 || isF(f)) return { say: "Follow the labels from the left; the first one that breaks is the fault" }; const p = parsePeriod(V[r][j]), n = p.q ? p.y * 4 + p.q : p.y, sf = /[AEF]$/i.exec(String(V[r][c]).trim()), l = styleOf(String(V[r][j])).label(p.q ? { y: Math.floor(n / 4), q: n % 4 + 1 } : { y: n + 1, q: 0 }, true); const t = sf ? String(l).replace(/[AEF]$/i, sf[0]) : l; return String(t) === String(V[r][c]) ? null : { say: `After ${V[r][j]} comes ${t}`, set: [cell(r, c, typeof t === "string" && /^\d{4}[\/-]\d$/.test(t) ? "'" + t : t)], btn: `Write ${t}` }; }
    case "status": { if (!x.to) return x.red ? { say: "Change the letter on the sheet that is wrong, then look at the rows that read it" } : null; const t = String(V[r][c]).trim(); if (isF(f) || !/[AEF]$/i.test(t)) return { say: `The label should end in ${x.to}` }; return { say: `The label should be ${t.slice(0, -1) + x.to}${x.to === "A" ? ". Put in the reported figures first" : ""}`, set: [cell(r, c, t.slice(0, -1) + x.to)], btn: `Write ${t.slice(0, -1) + x.to}` }; }
    case "hard": return { say: `Put ${x.text.split(" is typed")[0]} in a cell of its own, in blue, and point the formula at it` };
    case "external": return { say: "Data, Edit links shows the file. Break the link there to keep the value" };
  }
  return null;
}
const h0 = b => { const h = findHeader(b.values); return h ? h.row : 0; };
return { slide, suggest, scanStatus, clear, toPeriod, styleOf, layoutOf, periodKeys, periodEnd, timeline, relabel, isNum, isF, parsePeriod, findHeader, tokens, hardcodes, external, pureLink, classify, colNum, colName, addr, relative, labelOf, KINDS, scanSheet, sanity, slides, scanTies, compareRow,
  wrapError, unwrapError, CYCLES, nextFormat, decimals, NA, fin, pickNum, explain, akCalls, slug, tagOf, parseTag, parseRef, refText, dirOf, moveRef, likeRef, THEMES, tableXml, wrapPackage, tableDiff, serial, fmt, short, isErr, hex, lum };
});
