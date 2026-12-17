/* Rewrites formulas: AK functions into ordinary Excel, and long INDEX/MATCH lookups into plain references. Pure, no Office calls. */
(function (root, make) { const n = typeof require === "function" && typeof module === "object", C = n ? require("./core.js") : root.AKCore, B = n ? require("./blocks.js") : root.AKBlocks; if (n) module.exports = make(C, B); else root.AKRewrite = make(C, B); })(typeof self !== "undefined" ? self : globalThis, function (C, B) {
"use strict";
const isNum = C.isNum, quote = s => /^[A-Za-z_][\w.]*$/.test(s) && !/^[A-Za-z]{1,3}\d+$/.test(s) ? s : `'${s.replace(/'/g, "''")}'`;
const lit = v => isNum(v) ? (v < 0 ? `(${v})` : String(v)) : typeof v === "boolean" ? String(v).toUpperCase() : `"${String(v ?? "").replace(/"/g, '""')}"`;
const none = a => a === undefined || a === "";
const P = a => /^(?:'(?:[^']|'')+'!)?[\w.$!]+%?$/.test(a) || /^"(?:[^"]|"")*"$/.test(a) ? a : `(${a})`;
class No extends Error {}
const no = w => { throw new No(w); };

/* X: what a translation may ask for. box(arg) = a range with its values, val(arg) = the value of a single argument, own(i, j) = a cell of the result itself */
const T = {
  YOY: ([a, b]) => `IF(${P(b)}>0,${P(a)}/${P(b)}-1,NA())`,
  CAGR: ([a, b, n]) => `IF(AND(${P(a)}>0,${P(b)}>0),(${P(b)}/${P(a)})^(1/${P(n)})-1,NA())`,
  REVISION: ([a, b, p]) => { const pc = `(${P(a)}-${P(b)})/ABS(${P(b)})`, pp = `(${P(a)}-${P(b)})*100`; return none(p) || /^(FALSE|0)$/i.test(p) ? pc : /^(TRUE|1)$/i.test(p) ? pp : `IF(${P(p)},${pp},${pc})`; },
  IMPLIED: ([a, r]) => `${P(a)}-SUM(${r})`,
  SAFEDIV: ([a, b, c]) => `IFERROR(${P(a)}/${P(b)},${none(c) ? "NA()" : c})`,
  LTM: ([r], X) => { const b = X.box(r), k = b.w >= b.h ? "COLUMN" : "ROW"; if (b.w > 1 && b.h > 1) no("the range has several rows"); return `IF(SUMPRODUCT(--(${r}<>""))<4,NA(),SUMPRODUCT(--(${k}(${r})>=LARGE(INDEX((${r}<>"")*${k}(${r}),0),4)),${r}))`; },
  FY: ([v, h, y, m], X) => {
    const V = X.box(v), H = X.box(h), Y = C.parsePeriod(X.val(y)), mode = none(m) ? "sum" : String(X.val(m)).toLowerCase(); if (!Y) no("the year is not a year"); const at = [1, 2, 3, 4].map(q => H.list.findIndex(x => { const p = C.parsePeriod(x); return p && p.y === Y.y && p.q === q; }));
    if (mode === "end") return at[3] < 0 ? no("no fourth quarter") : V.cell(at[3]); if (at.some(i => i < 0)) no("a quarter is missing"); const run = at.every((i, k) => !k || i === at[k - 1] + 1), list = run ? V.span(at[0], at[3]) : at.map(i => V.cell(i)).join(","); return `${mode === "avg" ? "AVERAGE" : "SUM"}(${list})`;
  },
  FADE: ([a, b, n, k], X) => { const N = Math.round(X.val(n)); if (!isNum(N) || N < 1 || N > 200) no("steps"); return [Array.from({ length: N }, (_, i) => `=${P(a)}+(${P(b)}-${P(a)})*${none(k) || k === "1" ? `${i + 1}/${N}` : `(${i + 1}/${N})^(1/${P(k)})`}`)]; },
  ATTRIB: ([p0, p1, e0, e1], X) => [[`=${P(p1)}/${P(p0)}-1`, `=${P(e1)}/${P(e0)}-1`, `=(${P(p1)}/${P(e1)})/(${P(p0)}/${P(e0)})-1`, `=IF(ABS(${X.own(0, 0)})<0.005,"",LN(${P(e1)}/${P(e0)})/LN(${P(p1)}/${P(p0)}))`, `=IF(${X.own(0, 3)}="","",1-${X.own(0, 3)})`]],
  DIFF: ([a, b, l], X) => { const A = X.box(a), K = X.box(b), pp = X.pct(l, A.h); return X.fill(A.h, A.w, (i, j) => { const x = A.at(i, j), y = K.at(i, j); return pp[i] ? `=IF(AND(ISNUMBER(${x}),ISNUMBER(${y})),(${x}-${y})*100,"")` : `=IF(AND(ISNUMBER(${x}),N(${y})<>0),(${x}-${y})/ABS(${y}),"")`; }); },
  REVTABLE: ([s, c, l], X) => {
    const S = X.box(s), K = X.box(c), pp = X.pct(l, S.h); return X.fill(S.h, 5, (i, j) => { const R = S.row(i), x = K.cell(i), last = `LOOKUP(2,1/(${R}<>""),${R})`, n = S.w;
      if (j === 0) return `=IF(ISNUMBER(${x}),IFERROR((${x}-${last})${pp[i] ? "*100" : ""},""),"")`; if (j === 1) return pp[i] ? "" : `=IF(ISNUMBER(${x}),IFERROR((${x}-${last})/ABS(${last}),""),"")`; if (j === 2) return `=IFERROR(INDEX(${R},MATCH(TRUE,INDEX(ISNUMBER(${R}),0),0)),"")`;
      const f = X.own(i, 2); if (j === 3) return `=IF(${X.own(i, 1)}="","",IFERROR(IF(OR(SIGN(${f})<>SIGN(${x}),ABS((${x}-${f})/ABS(${f}))>2),"n.m.",(${x}-${f})/ABS(${f})),"n.m."))`;
      const a = S.part(i, 0, n - 2), b = S.part(i, 1, n - 1), ok = `(${a}<>"")*(${b}<>"")`; return n < 2 ? `=IF(${X.own(i, 0)}="",0,SIGN(${X.own(i, 0)}))` : `=IF(ISNUMBER(${x}),SUMPRODUCT(${ok}*(${b}>${a}))-SUMPRODUCT(${ok}*(${b}<${a}))+IF(${X.own(i, 0)}="",0,SIGN(${X.own(i, 0)})),"")`; });
  },
  TABLE: ([s, r, p, m, g], X) => { const S = X.box(s), M = B.tableMap(S.v, X.box(r).v, X.box(p).v), miss = none(m) ? '""' : m; return M.map(l => l.map(o => { if (typeof o === "string") return o; const x = S.at(o.r, o.c), e = `IF(ISERROR(${x}),${miss},IF(${x}="",${miss},${x}))`; return none(g) ? "=" + e : `=IF(ISERROR(${x}),${miss},IF(${x}="",${miss},IF(N(${x})<0,${g},${x})))`; })); },
  HITRATE: ([a, b, c, l, w], X) => {
    const M = X.box(a), K = X.box(b), A = X.box(c), pp = X.pct(l, M.h), W = none(w) || w === "0" ? null : w; return X.fill(M.h, W ? 6 : 5, (i, j) => { const m = M.row(i), k = K.row(i), t = A.row(i), ok = `ISNUMBER(${m})*ISNUMBER(${k})*ISNUMBER(${t})${pp[i] ? "" : `*(${t}<>0)`}`, n = X.own(i, 0), d = x => pp[i] ? `ABS(${x}-${t})` : `ABS(${x}/${t}-1)`, s = x => `SUM(IF(${ok},${x},0))`, f = x => `=IF(${n}=0,"",${x})`;
      return j === 0 ? `=SUMPRODUCT(${ok})` : j === 1 ? f(`${s(`--(ABS(${m}-${t})<ABS(${k}-${t}))`)}/${n}`) : j === 2 ? f(`${s(d(m))}/${n}`) : j === 3 ? f(`${s(d(k))}/${n}`) : j === 4 ? f(`IF(${s(`--(${m}>${t})`)}>${n}/2,"High",IF(${s(`--(${m}<${t})`)}>${n}/2,"Low","Mixed"))`) : f(`${s(`--(${d(m)}<=${W})`)}/${n}`); });
  },
  GROWTHBLOCK: ([s, g, o, n, e, h, z], X) => {
    const S = X.box(s), G = X.box(g), O = none(o) || o === "0" ? null : X.box(o), W = S.n, N = none(n) ? Math.max(1, W - 4) : Math.round(X.val(n)), zero = !none(z) && X.val(z) === true, lo = none(e) ? "0" : e, hi = none(h) ? "0.1" : h, num = x => zero ? `ISNUMBER(${x})` : `N(${x})<>0`, den = x => `N(${x})<>0`;
    return X.fill(9, N, (i, j) => { const c = W - N + j, at = (b, k) => k >= 0 ? b.cell(k) : null, x = at(S, c), y = at(S, c - 4), yy = at(S, c - 12), y2 = at(S, c - 8), v = at(G, c), v4 = at(G, c - 4), q = X.own(1, j), r = X.own(2, j), b = X.own(7, j), gr = k => k ? `=IF(AND(${num(x)},${den(k)}),${x}/${k}-1,"")` : "";
      return [() => `=IF(${num(x)},${x},"")`, () => gr(y), () => O ? `=IF(ISNUMBER(${O.cell(c)}),${O.cell(c)},"")` : "", () => O && y ? `=IF(AND(ISNUMBER(${q}),ISNUMBER(${r})),(${q}-${r})*100,"")` : "", () => y ? `=IF(AND(${num(x)},${num(y)},${den(v4)}),(${x}-${y})/${v4}*100,"")` : "", () => `=IF(AND(${num(x)},${den(v)}),${x}/${v},"")`, () => gr(y2), () => yy ? `=IFERROR(IF(N(${y})/N(${yy})>0,(${y}/${yy})^0.5-1,""),"")` : "", () => yy ? `=IF(${b}="","",IF(${b}<${lo},"EASY",IF(${b}>${hi},"HARD","NORMAL")))` : ""][i](); });
  },
  SIGNAL: ([g, k, f, n], X) => {
    const G = X.box(g), W = G.n, N = none(n) ? W : Math.round(X.val(n)), K = none(k) || k === "0" ? "1.5" : P(k), F = none(f) || f === "0" ? "0.02" : P(f), d = i => i < 1 ? '""' : `IF(AND(ISNUMBER(${G.cell(i)}),ISNUMBER(${G.cell(i - 1)})),${G.cell(i)}-${G.cell(i - 1)},"")`, t = i => { if (i < 9) return F; const a = G.span(i - 8, i - 1), b = G.span(i - 9, i - 2); return `IF(COUNT(${G.span(i - 9, i - 1)})<9,${F},MAX(${F},${K}*1.4826*MEDIAN(ABS((${a}-${b})-MEDIAN(${a}-${b})))))`; };
    return X.fill(3, N, (i, j) => { const c = W - N + j, D = X.own(0, j), H = X.own(1, j), pd = j ? X.own(0, j - 1) : d(c - 1), pt = j ? X.own(1, j - 1) : c < 1 ? F : t(c - 1); return i === 0 ? (c < 1 ? "" : "=" + d(c)) : i === 1 ? "=" + t(c) : `=IF(${D}="","",IF(${D}>=${H},IF(AND(ISNUMBER(${pd}),N(${pd})>=${pt}),"ACCEL 2Q+","ACCEL"),IF(${D}<=-${H},IF(AND(ISNUMBER(${pd}),N(${pd})<=-${pt}),"DECEL 2Q+","DECEL"),"—")))`; });
  },
  DCFGRID: ([f, s, m, y, w, mm, g, tax, nd, sh, left], X) => {
    const F = X.box(f), S = X.box(s), M = X.box(m), Y = X.box(y), Wc = X.box(w), Mg = X.box(mm), i0 = F.list.findIndex(isNum), i1 = F.n - 1 - [...F.list].reverse().findIndex(isNum), L = none(left) || left === "0" ? "1" : P(left), n = i1 - i0, r = F.span(i0, i1), yr = Y.span(i0, i1), y0 = Y.cell(i0);
    return X.fill(Mg.n, Wc.n, (i, j) => { const k = Wc.cell(j), q = Mg.cell(i), G = P(g); return `=IF(${k}<=${G},"n.m.",(SUMPRODUCT(${r}*(1+${k})^-(${yr}-${y0}+${L}))${L === "1" ? "" : `-${F.cell(i0)}*(1-${L})*(1+${k})^-${L}`}+(${F.cell(i1)}+${S.cell(i1)}*(${q}-${M.cell(i1)})*(1-${P(tax)}))*(1+${G})/(${k}-${G})*(1+${k})^-(${n}+${L})-${P(nd)})/${P(sh)})`; });
  }
};
const DATA = new Set(["PRICE", "HIST", "FX", "MCAP", "SHARES", "NUM", "SOURCE", "CO", "REPORTDATE", "PERIODEND", "VOLUME", "RETURN", "BETA", "MULTIPLE", "REACTION", "SHORTS", "INSIDERS", "FUNDS", "OWNERCOST"]), LABELS = new Set(["PERIODS", "LABEL"]), SOLVED = new Set(["COSTBASIS", "PRICEDIN", "TRACKRECORD"]);
/* the ranges whose values a translation needs */
const refsOf = f => [...new Set(C.tokens(f).filter(t => t.t === "ref").map(t => t.v))].filter(t => { const o = C.parseRef(t); return o && o.w * o.h <= 60000; });

/* f: the formula; cells(ref) -> values[][]; at: {r, c} of the cell; run(call) -> the value of one AK call that has to become a number.
   -> {cells: formulas or values[][], how: "formula" | "mixed" | "value", data: [calls that became numbers], why} */
async function toExcel(f, { cells, at, run }) {
  const X = {
    box(a) { const o = C.parseRef(a), v = o && cells(a); if (!v) no(`${a} is not a plain range`); const pre = o.sheet ? quote(o.sheet) + "!" : "", at = (i, j) => pre + C.addr(o.r + i, o.c + j), wide = o.h === 1, n = o.w * o.h, pos = k => wide ? [0, k] : o.w === 1 ? [k, 0] : [Math.floor(k / o.w), k % o.w], span = (i, j) => at(...pos(i)) + (i === j ? "" : ":" + C.addr(o.r + pos(j)[0], o.c + pos(j)[1])); return { v, h: o.h, w: o.w, n, list: v.flat(), at, cell: k => at(...pos(k)), span, row: i => at(i, 0) + (o.w > 1 ? ":" + C.addr(o.r + i, o.c + o.w - 1) : ""), part: (i, a, b) => at(i, a) + (b > a ? ":" + C.addr(o.r + i, o.c + b) : "") }; },
    val(a) { const e = C.explain("=" + a, r => cells(r)); if (/^"/.test(a)) return a.slice(1, -1); if (/^(TRUE|FALSE)$/i.test(a)) return /^t/i.test(a); const o = C.parseRef(a); if (o && o.w * o.h === 1) return cells(a)[0][0]; return e.known ? e.total : no(`${a} cannot be worked out here`); },
    pct(l, n) { if (none(l) || /^(FALSE|0)$/i.test(l)) return Array(n).fill(false); if (/^TRUE$/i.test(l)) return Array(n).fill(true); return X.box(l).list.map(x => String(x).includes("%")); },
    own: (i, j) => C.addr(at.r + i, at.c + j), fill: (h, w, g) => Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => g(i, j)))
  };
  let t = f, n = 0; const data = [];
  for (;;) {
    const calls = C.akCalls(t); if (!calls.length) break; const k = calls[calls.length - 1], i = t.lastIndexOf(k.text), whole = t.slice(1).replace(/^\+/, "").trim() === k.text; if (i < 0 || ++n > 40) return { how: "value", data, why: "not understood" };
    let out = null; try { if (T[k.fn]) out = T[k.fn](k.args, X); } catch (e) { if (!(e instanceof No) && !(e instanceof C.NA)) throw e; return { how: "value", data, why: e.message }; }
    if (Array.isArray(out)) return whole ? { cells: out, how: "formula", data } : { how: "value", data, why: "a block inside another formula" };
    if (out !== null) { t = t.slice(0, i) + (whole ? out : `(${out})`) + t.slice(i + k.text.length); continue; }
    if (DATA.has(k.fn)) data.push(k.text); if (whole) return { how: "value", data, why: DATA.has(k.fn) ? "data" : LABELS.has(k.fn) ? "label" : SOLVED.has(k.fn) ? "worked out by the add-in" : "no Excel version" };
    let v; try { v = await run(k); } catch (e) { return { how: "value", data, why: e.message }; } if (Array.isArray(v)) return { how: "value", data, why: "a block inside another formula" }; t = t.slice(0, i) + lit(v) + t.slice(i + k.text.length);
  }
  return { cells: [[t]], how: data.length ? "mixed" : "formula", data };
}

// ---------- INDEX($35:$35,MATCH(AE$6-10,$6:$6,0)) -> AA$35 ----------
const ROW = /^\$?(\d+):\$?(\d+)$/, SKIP = /^(database output|dcf output|biotech dcf output|sotp output)$/i, cut = v => { const k = v.lastIndexOf("!"); return [k < 0 ? "" : v.slice(0, k + 1), v.slice(k + 1)]; };
function lookups(f) {                                                        // the parts of a formula that are such a lookup
  const t = C.tokens(f), out = [], is = (i, v) => t[i] && t[i].t === "op" && t[i].v === v;
  for (let i = 0; i < t.length; i++) {
    if (t[i].t !== "fn" || t[i].v.toUpperCase() !== "INDEX" || !t[i + 1] || t[i + 1].t !== "ref" || !is(i + 2, ",") || !t[i + 3] || t[i + 3].t !== "fn" || t[i + 3].v.toUpperCase() !== "MATCH") continue; const [sh, r] = cut(t[i + 1].v), m = ROW.exec(r); if (!m || m[1] !== m[2]) continue;
    let d = 0, j = i + 4; for (; j < t.length; j++) { if (t[j].t === "fn" || is(j, "(")) d++; else if (is(j, ")")) d--; else if (!d && is(j, ",")) break; if (d < 0) break; } if (!is(j, ",") || !t[j + 1] || t[j + 1].t !== "ref") continue; const [hs, hr] = cut(t[j + 1].v), h = ROW.exec(hr); if (!h || h[1] !== h[2] || !is(j + 2, ",") || !t[j + 3] || t[j + 3].v !== "0" || !is(j + 4, ")") || !is(j + 5, ")")) continue;
    const key = t.slice(i + 4, j), refs = key.filter(x => x.t === "ref"); if (!refs.length || !refs.every(x => C.slides(x.v) && !x.v.includes(":")) || key.some(x => x.t === "name")) continue;
    out.push({ from: t[i].at, to: t[j + 5].at + 1, sheet: sh, row: +m[1], hsheet: hs, hrow: +h[1], key: f.slice(t[i + 4].at, t[j].at) }); i = j + 5;
  } return out;
}
const bare = s => s.replace(/!$/, "").replace(/^'|'$/g, "").replace(/''/g, "'");
/* blocks: [{name, formulas, values, top, left}]; only: names of the sheets to change -> {list: [{s, r, c, old, f}], patterns, uneven, missing} */
function shorten(blocks, only) {
  const by = new Map(blocks.map(b => [b.name, b])), get = (s, r, c) => { const b = by.get(s); if (!b) return undefined; const row = b.values[r - (b.top || 0)]; return row ? row[c - (b.left || 0)] ?? "" : ""; }, heads = new Map();
  const head = (s, r) => { const k = s + "|" + r; if (!heads.has(k)) { const m = new Map(), b = by.get(s); if (b) (b.values[r - 1 - (b.top || 0)] || []).forEach((v, i) => { const z = typeof v === "string" ? v.toLowerCase() : v; if (v !== "" && !m.has(z)) m.set(z, i + (b.left || 0)); }); heads.set(k, m); } return heads.get(k); };
  const hit = [], pat = new Map(); let missing = 0;
  for (const b of blocks) { if (SKIP.test(b.name) || only && !only.includes(b.name)) continue; b.formulas.forEach((row, i) => row.forEach((f, j) => {
    if (!C.isF(f) || !/INDEX\(/i.test(f) || f === b.values[i][j]) return; const r = i + (b.top || 0), c = j + (b.left || 0), L = lookups(f); if (!L.length) return; const parts = [];
    L.forEach(l => { const e = C.explain("=" + l.key, ref => { const o = C.parseRef(ref); return o && o.w * o.h === 1 ? get(o.sheet || b.name, o.r, o.c) : undefined; }); let col; if (e.known || e.parts.length === 1 && !e.parts[0].unknown) col = head(l.hsheet ? bare(l.hsheet) : b.name, l.hrow).get(e.total); if (col === undefined) return void missing++; const id = [b.name, r, l.sheet, l.row, l.hrow, C.relative("=" + l.key, r, c)].join("|"); if (!pat.has(id)) pat.set(id, { off: new Set(), n: 0 }); const p = pat.get(id); p.off.add(col - c); p.n++; parts.push({ l, col, id }); });
    if (parts.length) hit.push({ s: b.name, r, c, old: f, parts });
  })); }
  const good = id => pat.get(id).off.size === 1 && pat.get(id).n >= 3, list = []; hit.forEach(h => { let f = h.old; const p = h.parts.filter(x => good(x.id)); if (!p.length) return; [...p].reverse().forEach(({ l, col }) => { f = f.slice(0, l.from) + l.sheet + C.colName(col + 1) + "$" + l.row + f.slice(l.to); }); const b = by.get(h.s), vr = b.values[h.r - (b.top || 0)]; list.push({ s: h.s, r: h.r, c: h.c, old: h.old, f, n: p.length, label: C.labelOf(vr), v: vr[h.c - (b.left || 0)] }); });
  return { list, patterns: pat.size, uneven: [...pat.values()].filter(p => p.off.size > 1).length, missing };
}

// ---------- clutter ----------
/* names: [{name, formula}], sheets: [{name, visibility}], blocks of every sheet that was read -> what could go, with the reason; tick = safe enough to be ticked */
function clutter({ names, sheets, blocks, skipped, chartRefs }) {
  const out = [], live = blocks.filter(b => !/^(zz_|__)/i.test(b.name)), bak = sheets.filter(s => s.visibility !== "Visible" && /^zz_|bak|backup|\bold\b/i.test(s.name)), used = new Map(), rows = new Map();
  const note = (from, f) => C.tokens(f).forEach(t => { if (t.t !== "ref") return; const [sh, r] = cut(t.v), s = sh ? bare(sh) : from, m = r.replace(/\$/g, "").match(/^[A-Z]*(\d+)(?::[A-Z]*(\d+))?$/i); if (s !== from) used.set(s, (used.get(s) || 0) + 1); if (m && (+(m[2] || m[1])) - m[1] < 400) for (let k = +m[1]; k <= +(m[2] || m[1]); k++) { if (!rows.has(s)) rows.set(s, new Set()); rows.get(s).add(k); } else if (m) (rows.get(s) || rows.set(s, new Set()).get(s)).add("all"); });
  live.forEach(b => b.formulas.forEach(r => r.forEach(f => { if (C.isF(f)) note(b.name, f); }))); names.filter(n => !/#REF!/.test(n.formula)).forEach(n => note("", n.formula)); (chartRefs || []).forEach(r => note("", "=" + r));
  bak.forEach(s => { const b = blocks.find(x => x.name === s.name), n = b ? b.formulas.flat().filter(f => f !== "").length : 0, u = used.get(s.name) || 0; out.push({ kind: "sheet", id: s.name, text: u ? `${u} formulas, names or charts still read it` : skipped.includes(s.name) ? "hidden, too large to count" : `hidden, ${n.toLocaleString("en-GB")} cells, nothing reads it`, tick: !u && !skipped.length, lock: !!u }); });
  names.filter(n => /#REF!/.test(n.formula)).forEach(n => out.push({ kind: "name", id: n.name, text: n.formula, tick: !/^_xl|^_?fds|factset|^IQ_|^BLP/i.test(n.name) }));
  live.forEach(b => { if (SKIP.test(b.name)) return; const h = C.findHeader(b.values); if (!h) return; const R = rows.get(b.name) || new Set(); if (R.has("all")) return; for (let i = 0; i < Math.min(b.formulas.length, 15); i++) { if (i === h.row) continue; const n = b.formulas[i].filter(C.isF).length, r = i + (b.top || 0) + 1; if (n >= 8 && !R.has(r) && /^(days|key|fact ?set|fiscal|period|year|quarter|a\/f|calendar|date|month)/i.test(C.labelOf(b.values[i]))) out.push({ kind: "row", id: `${b.name}|${r}`, sheet: b.name, row: r, text: `${C.labelOf(b.values[i]) || "no label"}: ${n} formulas that no other formula reads`, tick: false }); } });
  return out;
}

// ---------- estimates locked before a report ----------
/* the Revisions sheet: the next empty snapshot column and what goes into it */
function snapshot(b) {
  const V = b.values, r0 = V.findIndex(r => r.some(x => /^snap(shot)? \d/i.test(String(x))) && r.some(x => /^current/i.test(String(x)))); if (r0 < 0) return null; const cur = V[r0].findIndex(x => /^current/i.test(String(x))), snaps = V[r0].map((x, c) => /^snap(shot)? \d/i.test(String(x)) ? c : -1).filter(c => c >= 0), made = V.findIndex((r, i) => i > r0 && i < r0 + 4 && /when/i.test(C.labelOf(r)));
  const rows = []; V.forEach((r, i) => { if (i > r0 && i !== made && C.isF(b.formulas[i][cur]) && isNum(r[cur])) rows.push(i); }); const filled = snaps.filter(c => made >= 0 && b.formulas[made][c] !== "" || rows.some(i => b.formulas[i][c] !== "")), next = snaps.find(c => c > Math.max(-1, ...filled)); return { cur, made, rows, filled, head: r0, next: next ?? null, name: next === undefined ? "" : String(V[r0][next]), last: filled.length && made >= 0 ? String(V[made][filled[filled.length - 1]]) : "" };
}
/* the estimates sheet: the live block and the locked block for one period */
function lockBlock(b, key) {
  const V = b.values, find = re => V.findIndex(r => re.test(C.labelOf(r))), a = find(/^live model value/i), z = find(/^my estimate \(/i), h = C.findHeader(V, a > 0 ? a : undefined); if (a < 0 || z < 0 || !h) return null; const c = h.periods.findIndex(p => p && p.key === key); if (c < 0) return { missing: true };
  const rows = []; for (let i = 1; a + i < V.length; i++) { const l = C.labelOf(V[a + i]); if (!l || a + i === z) break; const t = z + i; if (C.labelOf(V[t] || []) !== l) throw new Error(`Row ${t + 1 + (b.top || 0)} on ${b.name} should be "${l}"; the two blocks are not in the same order.`); if (isNum(V[a + i][c])) rows.push([a + i, t]); } return { c, rows, filled: rows.filter(([, t]) => b.formulas[t][c] !== "").length };
}
/* the estimates sheet as figures: [{key, label, est, rows: [{label, mine, cons, act, r, c}]}] for the quarters with a locked estimate */
function estimates(b) {
  const V = b.values, find = re => V.findIndex(r => re.test(C.labelOf(r))), z = find(/^my estimate \(/i), k = find(/^consensus/i), a = find(/^actual( \(|$)/i); if (z < 0 || a < 0) return null; const h = C.findHeader(V, z); if (!h) return null;
  const rows = []; for (let i = 1; z + i < V.length; i++) { const l = C.labelOf(V[z + i]); if (!l || [k, a].includes(z + i)) break; const same = s => s >= 0 && C.labelOf(V[s + i] || []) === l ? s + i : -1; rows.push({ l, z: z + i, k: same(k), a: same(a) }); }
  return h.periods.map((p, c) => { if (!p || !p.q) return null; const label = String(V[h.row][c]), val = r => r >= 0 && isNum(V[r][c]) ? V[r][c] : ""; return { ...p, label, c, rows: rows.map(x => ({ label: x.l, mine: val(x.z), cons: val(x.k), act: p.est ? "" : val(x.a), r: x.z, a: x.a, k: x.k, f: b.formulas[x.z][c] })) }; }).filter(Boolean);
}
/* the history table: where its columns are and what each row holds. One row per period, metric and snapshot */
function history(b) {
  const V = b.values, low = V.map(r => r.map(x => String(x).trim().toLowerCase())), hr = low.findIndex(r => r.includes("metric") && r.some(x => /^(period|quarter)$/.test(x)) && r.some(x => /^(my )?estimate/.test(x)) && r.some(x => /^actual/.test(x))); if (hr < 0) return null; const H = low[hr], col = re => H.findIndex(x => re.test(x));
  const at = { period: col(/^(period|quarter)$/), key: col(/^key$/), type: col(/^type$/), metric: col(/^metric$/), snap: col(/^snap(shot)? ?(#|no|number)/), label: col(/label/), est: col(/^(my )?estimate/), act: col(/^actual/), cons: col(/^consensus/), on: col(/^archived/) }, c0 = H.findIndex(x => x !== ""); let c1 = c0; while (c1 + 1 < H.length && H[c1 + 1] !== "") c1++;
  let end = hr; while (end + 1 < V.length && V[end + 1].slice(c0, c1 + 1).some(x => x !== "")) end++; const rows = []; for (let r = hr + 1; r <= end; r++) { const p = C.parsePeriod(V[r][at.period]); if (p) rows.push({ r, p, metric: String(V[r][at.metric]).trim(), label: at.label < 0 ? "" : String(V[r][at.label]), est: V[r][at.est], act: V[r][at.act], cons: at.cons < 0 ? "" : V[r][at.cons] }); }
  return { head: hr, c0, c1, end, at, rows };
}
const alike = (x, y) => isNum(x) && isNum(y) && Math.abs(x - y) <= 1e-6 * Math.max(1e-3, Math.abs(x), Math.abs(y)), plain = l => l.toLowerCase().replace(/\([^)]*\)/g, "").replace(/[^a-z0-9%åäö]+/g, " ").trim();
/* what is missing from the history: new rows, and blanks that can now be filled. A metric is the same when the name is, or when estimate and actual are */
function archive(E, H, snaps = []) {
  const out = [], names = new Map(), pair = (p, x) => { const R = H ? H.rows.filter(h => h.p.key === p.key) : [], n = R.filter(h => plain(h.metric) === plain(x.label) || names.has(x.label) && h.metric === names.get(x.label)); if (n.length) return n; const taken = new Set(p.rows.filter(o => o !== x).map(o => plain(o.label))), v = R.filter(h => !taken.has(plain(h.metric)) && alike(h.est, x.mine) && (h.act === "" || x.act === "" || alike(h.act, x.act))); return new Set(v.map(h => h.metric)).size === 1 ? v : v.filter(h => plain(h.metric).split(" ")[0] === plain(x.label).split(" ")[0]).slice(0, 1); };
  for (const p of E) for (const x of p.rows) if (isNum(x.mine)) { const m = pair(p, x); if (m.length && m[0].metric !== x.label) names.set(x.label, m[0].metric); }
  for (const p of E) {
    const q = { key: p.key, label: p.label, est: p.est, n: p.y * 10 + p.q, add: [], fill: [], kept: 0 }, s = [...snaps].reverse().find(s => /^preview/i.test(s.label) && (C.parsePeriod((/\d{4}\/\d[AFE]?/i.exec(s.label) || [""])[0]) || {}).key === p.key); q.snap = s || { n: 1, label: `Preview ${p.label}` };
    for (const x of p.rows) { if (!isNum(x.mine)) continue; const m = pair(p, x); if (!m.length) { q.add.push({ ...x, metric: names.get(x.label) || x.label }); continue; } q.kept++;
      for (const [i, h] of m.entries()) { const now = h.act === "" && isNum(x.act); if (now) q.fill.push({ r: h.r, a: x.a, what: "act", metric: h.metric, v: x.act, was: "" }); if (i === m.length - 1 && isNum(x.cons) && (h.cons === "" || now && !alike(h.cons, x.cons))) q.fill.push({ r: h.r, k: x.k, what: "cons", metric: h.metric, v: x.cons, was: h.cons }); } }
    if (q.add.length || q.fill.length) out.push(q);
  }
  return out;
}
return { estimates, history, archive, toExcel, refsOf, lookups, shorten, clutter, snapshot, lockBlock, DATA, quote };
});
