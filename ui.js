/* shared by both panes */
(function () {
"use strict";
const $ = (s, r = document) => r.querySelector(s), $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = s => String(s ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const icn = n => `<svg class="i" viewBox="0 0 24 24" aria-hidden="true">${(window.ICONS || {})[n] || ""}</svg>`;
let timer;
function say(text, o = {}) {
  const b = $("#bar"); b.className = "on" + (o.bad ? " bad" : ""); b.innerHTML = `<span>${esc(text)}</span>`;
  if (o.undo) { const u = document.createElement("button"); u.textContent = "Undo"; u.onclick = o.undo; b.append(u); }
  clearTimeout(timer); if (!o.stay && !o.undo) timer = setTimeout(() => b.className = "", o.bad ? 9000 : 4000);
}
const why = e => { const c = e && e.code || ""; if (c === "InvalidOperationInCellEditMode") return "Finish editing the cell first (Enter or Esc)."; if (c === "AccessDenied") return "The sheet is protected."; return (e && e.message || String(e)) + (c && !/^[A-Z]{2,}/.test(c) ? ` (${c})` : ""); };
/* one action at a time; the button shows it is working and every failure is said out loud */
let busy = false;
async function act(fn, btn) {
  if (busy) return; busy = true; if (btn) btn.disabled = true;
  try { return await fn(); } catch (e) { console.error(e); say(why(e), { bad: true }); } finally { busy = false; if (btn) btn.disabled = false; }
}
/* team edition: no server. Published items stay on this PC; data paths go to the chosen source (providers.js) */
async function post(path, body) { return window.AKData.local("POST", path, body); }
async function load(path) { return window.AKData.local("GET", path); }
const ago = iso => { const m = Math.round((Date.now() - new Date(iso)) / 6e4); return m < 1 ? "just now" : m < 60 ? `${m} min ago` : m < 1440 ? `${Math.round(m / 60)} h ago` : new Date(iso).toLocaleDateString("en-GB", { day: "numeric", month: "short" }); };
const plural = (n, w, ws) => `${n.toLocaleString("en-GB")} ${n === 1 ? w : ws || w + "s"}`;
/* asks once more on the button itself; true on the second click */
function sure(btn, ask) {
  if (btn.dataset.sure) { btn.textContent = btn.dataset.sure; delete btn.dataset.sure; return true; }
  btn.dataset.sure = btn.textContent; btn.textContent = ask; setTimeout(() => { if (btn.dataset.sure) { btn.textContent = btn.dataset.sure; delete btn.dataset.sure; } }, 6000); return false;
}
window.UI = { sure, $, $$, esc, icn, say, why, act, post, load, ago, plural };
document.addEventListener("DOMContentLoaded", () => $$("[data-i]").forEach(e => e.insertAdjacentHTML("afterbegin", icn(e.dataset.i))));
})();
