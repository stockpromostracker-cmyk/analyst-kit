/* Word pane: content controls tagged ak:<id>:<hash of the version shown>. The tag travels with copy and paste, so nothing else has to be stored. */
(function () {
"use strict";
const { $, esc, icn, say, act, load, ago, plural } = UI, C = AKCore;
const wd = fn => Word.run(fn), store = { get: k => { try { return localStorage.getItem("akw." + k); } catch { return null; } }, set: (k, v) => { try { localStorage.setItem("akw." + k, v); } catch { /* private mode */ } } };
document.addEventListener("DOMContentLoaded", () => { Object.keys(FLT).forEach(k => { const e = $("#" + k), v = store.get(k); if (k !== "fBook" && v !== null && [...e.options].some(o => o.value === v)) e.value = v; e.addEventListener("change", () => { store.set(k, e.value); list(); }); }); $("#items").addEventListener("click", e => { if (!e.target.closest("#fAll")) return; $("#q").value = ""; Object.entries(FLT).forEach(([k, v]) => { if (k === "fSort") return; $("#" + k).value = v; store.set(k, v); }); list(); }); });
let items = [], links = [], full = new Map();
const item = async id => { const m = items.find(i => i.id === id), k = id + (m ? m.hash : ""); if (!full.has(k)) full.set(k, await load("items/" + id)); return full.get(k); };
async function png(id) { return window.AKStore.png(id); }   // team edition: kept on this PC by the Excel pane

// ---------- what is in the document ----------
async function scan() {
  items = (await load("items")).items;
  await wd(async ctx => {
    const cc = ctx.document.contentControls; cc.load("items/tag,items/text,items/title,items/id"); await ctx.sync();
    const mine = cc.items.map(c => ({ c, t: C.parseTag(c.tag) })).filter(x => x.t), tabs = mine.map(x => { const m = items.find(i => i.id === x.t.id); if (!m || m.kind !== "table" || x.t.form) return null; const t = x.c.tables; t.load("items/values"); return t; }); await ctx.sync();
    links = []; for (let i = 0; i < mine.length; i++) {
      const { c, t } = mine[i], m = items.find(x => x.id === t.id), o = { ccid: c.id, id: t.id, title: m ? m.title : c.title || t.id, form: t.form, at: m && m.published_at, kind: m && m.kind, state: !m ? "gone" : m.hash === t.hash ? "current" : "old" };
      if (m && o.state === "old" && m.kind === "number") o.say = `${c.text} becomes ${m.text}`;
      if (m && o.state === "current") {                                     // same version as published, but the text was changed here
        if (m.kind === "number" && c.text.trim() !== String(m.text).trim()) { o.state = "edited"; o.say = `${c.text} here, ${m.text} in Excel`; }
        if (m.kind === "table" && tabs[i] && !t.form) { const v = tabs[i].items[0], d = v && C.tableDiff(v.values, await item(m.id)); if (!v || !d || d.length) { o.state = "edited"; o.say = !v ? "the table was removed" : d ? `${plural(d.length, "cell")} typed over here` : "rows or columns changed here"; } }
      }
      links.push(o);
    }
  }); draw();
}
const TAG = { old: ["warn", "new version"], edited: ["", "edited here"], gone: ["bad", "no longer sent"], current: ["ok", "same"] };
function draw(note = {}) {
  const n = s => links.filter(l => l.state === s).length, old = n("old"), head = [old && plural(old, "new version"), n("edited") && `${n("edited")} changed here`, n("gone") && `${n("gone")} no longer sent`].filter(Boolean).join(", ") || "Same as last sent from Excel", order = { old: 0, gone: 1, edited: 2, current: 3 };
  $("#doc").innerHTML = `<h2>${icn("repeat")}In this document</h2>` + (links.length ? `<p class="verdict">${head}</p>
    <button class="b w ${old ? "p" : ""}" id="refresh">${old ? `Refresh ${old === links.length ? "all" : plural(old, "link")}` : "Check again"}</button>
    <div class="list">${[...links].sort((a, b) => order[a.state] - order[b.state]).map(l => `<div class="it"><button class="it grow" style="border:0;padding:0" data-go="${l.ccid}" title="Show it in the document"><span class="grow"><b>${esc(l.title)}</b>${note[l.ccid] || l.say ? `<small>${esc(note[l.ccid] || l.say)}</small>` : l.at ? `<small>${l.form ? FORMS[LONG[l.form]].toLowerCase().replace("word", "Word").replace("excel", "Excel") + ", " : ""}sent ${ago(l.at)}</small>` : ""}</span></button>${l.state === "edited" ? `<button class="b t" data-reset="${l.ccid}" title="Replace what is here with the published version">Reset</button>` : ""}<span class="tag ${TAG[l.state][0]}">${TAG[l.state][1]}</span></div>`).join("")}</div>`
    : `<p class="m s">No linked figures yet. Put the cursor where you want one and choose it below.</p>`);
  list();
}
const FLT = { fBook: "", fWhen: "0", fKind: "", fSort: "new" }, flt = k => $("#" + k).value;
/* the choices are kept; a workbook that is no longer in the list falls back to all */
function list() {
  const books = [...new Set(items.map(i => i.workbook || ""))].sort((a, b) => a.localeCompare(b)), sel = $("#fBook"), was = sel.dataset.on ? sel.value : store.get("fBook") || ""; sel.innerHTML = `<option value="">All workbooks</option>` + books.map(b => `<option value="${esc(b)}">${esc(b || "No name")}</option>`).join(""); sel.value = books.includes(was) ? was : ""; sel.dataset.on = 1;
  const q = $("#q").value.trim().toLowerCase(), days = +flt("fWhen"), l = items.filter(i => (!q || `${i.title} ${i.workbook} ${i.text || ""}`.toLowerCase().includes(q)) && (!sel.value || i.workbook === sel.value) && (!flt("fKind") || i.kind === flt("fKind")) && (!days || Date.now() - new Date(i.published_at) < days * 864e5)), by = flt("fSort"), late = (a, b) => (b.published_at || "").localeCompare(a.published_at || ""), hid = items.length - l.length; $("#q").hidden = items.length < 6; let wb = null;
  l.sort((a, b) => by === "title" ? a.title.localeCompare(b.title) : by === "book" ? (a.workbook || "").localeCompare(b.workbook || "") || late(a, b) : late(a, b));
  $("#items").innerHTML = l.map(i => (by === "book" && i.workbook !== wb ? `<p class="m s" style="padding:8px 0 2px">${esc(wb = i.workbook)}</p>` : "") + `<div class="it"><span class="grow"><b>${esc(i.title)}</b><small>${i.kind === "number" ? esc(i.text) : i.kind === "table" ? `table, ${esc((i.size || "").replace("x", " rows, "))} columns` : "chart"}, sent ${ago(i.published_at)}</small>${by !== "book" && !sel.value ? `<small>${esc(i.workbook || "")}</small>` : ""}</span>${(i.forms || []).length > 1 ? `<select data-form="${i.id}" aria-label="Insert as" style="width:112px;flex:none">${i.forms.map(f => `<option value="${f}"${f === i.as ? " selected" : ""}>${FORMS[f]}</option>`).join("")}</select>` : ""}<button class="b" data-ins="${i.id}">Insert</button></div>`).join("")
    + (items.length || !$("#pasteBox") ? "" : ($("#pasteBox").open = true, "")) + (hid ? `<p class="m s" style="padding-top:8px">${l.length ? plural(hid, "more item") + (hid === 1 ? " is" : " are") + " hidden." : "Nothing matches."} <button class="b t" id="fAll">Show everything</button></p>` : items.length ? "" : `<p class="m s" style="padding-top:8px">Nothing has been sent yet. In Excel: Analyst Kit, Send to Word.</p>`);
}

// ---------- insert ----------
const tableSize = (o, b64) => { const d = atob(b64.slice(0, 44)), n = i => d.charCodeAt(i) * 16777216 + d.charCodeAt(i + 1) * 65536 + d.charCodeAt(i + 2) * 256 + d.charCodeAt(i + 3), w = (o.colwidths || []).reduce((a, c) => a + c, 0) || n(16) * .75; return [w, w * n(20) / n(16)]; };   // width from the columns, shape from the picture
const theme = () => $("#theme").value, wrapItem = o => C.wrapPackage(C.tableXml(o, theme(), $("#src").checked));
const CODE = { picture: "p", tabbed: "t", object: "o", chart: "c" }, LONG = { p: "picture", t: "tabbed", o: "object", c: "chart" }, FORMS = { table: "Word table", picture: "Picture", tabbed: "Tabbed text", object: "Excel object", chart: "Word chart", text: "Text" };
const made = async (o, form) => { throw new Error(`${FORMS[form] || form} is not in the team edition: use a Word table or a picture.`); };   // these forms were built on a server
const name = (cc, o, form = "") => { cc.tag = C.tagOf(o.id, o.hash) + (form ? ":" + form : ""); cc.title = (o.title || o.id).slice(0, 60); };
async function insert(id) {
  const o = await item(id), sel0 = $(`[data-form="${id}"]`), form = sel0 ? sel0.value : o.kind === "chart" ? "picture" : o.kind, xml = ["tabbed", "object", "chart"].includes(form) ? await made(o, form) : "";
  await wd(async ctx => {
    const sel = ctx.document.getSelection();
    if (o.kind === "number") { const r = sel.insertText(o.text, "Replace"), cc = r.insertContentControl(); name(cc, o); cc.getRange("After").select(); }
    else if (xml) sel.paragraphs.getLast().getRange("End").insertOoxml(xml, "End");
    else if (form === "table") sel.paragraphs.getLast().getRange("End").insertOoxml(wrapItem(o), "End");
    else {
      const b = await png(id), p = sel.paragraphs.getLast().insertParagraph("", "After"), pic = p.insertInlinePictureFromBase64(b, "Start"), [pw, ph] = o.kind === "table" ? tableSize(o, b) : [o.width_pt || 370, o.height_pt || 220], w = Math.min(pw, 451); pic.lockAspectRatio = false; pic.width = w; pic.height = w * ph / pw; pic.lockAspectRatio = true; pic.altTextTitle = o.title; const cc = pic.insertContentControl(); name(cc, o, "p");
      if ($("#src").checked && o.source) { const s = p.insertParagraph(/^source/i.test(o.source) ? o.source : "Source: " + o.source, "After"); s.font.italic = true; s.font.size = 7; s.font.color = "#808080"; }
    }
    await ctx.sync();
  }); say(`"${o.title}" inserted.`); await scan();
}

// ---------- refresh ----------
async function refresh(only) {
  const todo = links.filter(l => only ? l.ccid === only : l.state === "old"), note = {}, bad = []; if (!todo.length) { await scan(); return say("Nothing new has been sent from Excel."); }
  for (const l of todo) {
    try {
      const o = await item(l.id);
      await wd(async ctx => {
        const cc = ctx.document.contentControls.getById(l.ccid);
        if (o.kind === "number") { cc.load("text"); await ctx.sync(); note[l.ccid] = `${cc.text} became ${o.text}`; cc.insertText(o.text, "Replace"); name(cc, o); }
        else if (/^[toc]$/.test(l.form)) { const xml = await made(o, LONG[l.form]); cc.getRange("After").insertOoxml(xml, "Start"); await ctx.sync(); cc.delete(false); note[l.ccid] = `${FORMS[LONG[l.form]]} replaced`; }
        else if (o.kind === "table" && !l.form) {
          const ts = cc.tables; ts.load("items/values"); await ctx.sync(); const t = ts.items[0], d = t && C.tableDiff(t.values, o);
          if (d) { d.forEach(x => { const p = t.getCell(x.r, x.c).body.paragraphs.getFirst(); p.getRange("Content").insertText(x.to, "Replace"); }); name(cc, o); note[l.ccid] = `${plural(d.length, "cell")} changed` + (d.length ? `: ${d.slice(0, 3).map(x => `${x.from || "empty"} became ${x.to || "empty"}`).join("; ")}${d.length > 3 ? " …" : ""}` : ""); }
          else { cc.getRange("After").insertOoxml(wrapItem(o), "Start"); await ctx.sync(); cc.delete(false); note[l.ccid] = "rows or columns changed, table rebuilt"; }   // own formatting in Word is lost only here
        } else {
          const ps = cc.inlinePictures; ps.load("items/width"); await ctx.sync(); const b = await png(l.id), [pw, ph] = o.kind === "table" ? tableSize(o, b) : [o.width_pt, o.height_pt], w = ps.items[0] ? ps.items[0].width : Math.min(pw, 451), pic = cc.insertInlinePictureFromBase64(b, "Replace"); pic.lockAspectRatio = false; pic.width = w; pic.height = w * ph / pw; pic.lockAspectRatio = true; pic.altTextTitle = o.title; name(cc, o, "p"); note[l.ccid] = "picture replaced, width kept";
        } await ctx.sync();
      });
    } catch (e) { bad.push(`${l.title}: ${UI.why(e)}`); }
  }
  await scan(); draw(note); if (bad.length) say(`${bad.length} not refreshed. ${bad[0]}`, { bad: true, stay: true }); else say(`${plural(todo.length, "link")} refreshed.`);
}
async function unlink(btn) {
  if (!UI.sure(btn, `Remove ${plural(links.length, "link")}? Click again`)) return;
  let n = 0; await wd(async ctx => { const cc = ctx.document.contentControls; cc.load("items/tag"); await ctx.sync(); cc.items.filter(c => C.parseTag(c.tag)).forEach(c => { c.delete(true); n++; }); await ctx.sync(); }); say(`${plural(n, "link")} removed; the figures stay as they are.`); await scan();
}

Office.onReady(info => {
  $("#theme").value = store.get("theme") || "red"; $("#theme").onchange = e => store.set("theme", e.target.value); $("#q").oninput = list; $("#unlink").onclick = e => act(() => unlink(e.currentTarget || $("#unlink")));
  $("#pasteAdd").onclick = e => act(async () => { const r = window.AKStore.take($("#pasteIn").value); $("#pasteIn").value = ""; $("#pasteBox").open = false; say(`${plural(r.count, "item")} added from Excel.`); if (info && info.host === "Word") await scan(); else { items = (await load("items")).items; list(); } }, e.currentTarget);
  document.addEventListener("click", e => { const t = e.target.closest("[data-ins],[data-go],[data-reset],#refresh"); if (!t) return; const d = t.dataset;
    act(async () => { if (d.ins) await insert(d.ins); else if (d.reset) await refresh(+d.reset); else if (d.go) await wd(async ctx => { ctx.document.contentControls.getById(+d.go).select(); await ctx.sync(); }); else { await scan(); await refresh(); } }, t); });
  if (!info || info.host !== "Word") { $("#doc").innerHTML = `<p class="m">Open this from Word.</p>`; act(async () => { items = (await load("items")).items; list(); }); return; }
  act(scan); document.addEventListener("visibilitychange", () => { if (!document.hidden) act(scan); });
});
})();
