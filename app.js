/* RBC League — UI. Data lives in IndexedDB on this device; teams come from uniforms.xlsx in the site folder. */
"use strict";
const $ = s => document.querySelector(s);
const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const pct = x => (x == null || isNaN(x)) ? "—" : x.toFixed(3).replace(/^0/, "");
const sgn = x => (x > 0 ? "+" : "") + x;
const f1 = x => x == null || isNaN(x) ? "—" : (x > 0 ? "+" : "") + x.toFixed(1);

// ---------- Storage (IndexedDB, one record) ----------
const Store = {
  db: null,
  open() { return this.db || (this.db = new Promise((res, rej) => { const r = indexedDB.open("rbc-league", 1); r.onupgradeneeded = () => r.result.createObjectStore("kv"); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); })); },
  async get(k) { const d = await this.open(); return new Promise((res, rej) => { const t = d.transaction("kv").objectStore("kv").get(k); t.onsuccess = () => res(t.result); t.onerror = () => rej(t.error); }); },
  async set(k, v) { const d = await this.open(); return new Promise((res, rej) => { const t = d.transaction("kv", "readwrite"); t.objectStore("kv").put(v, k); t.oncomplete = () => res(); t.onerror = () => rej(t.error); }); }
};

const App = { db: null, teams: {}, teamReport: null, S: null, pending: null, sheetStatus: "" };
async function save() { await Store.set("db", App.db); App.S = null; App.coach = null; }
// "My games" filter: All, Not mine (leave out every game the team you coached that season played), Only mine.
function gameFilter() { try { return localStorage.getItem("gameFilter") || "all"; } catch (e) { return "all"; } }
function filteredDB(mode) {
  if (mode === "all") return App.db; const cm = Core.coaching(App.db);
  const mine = g => { const c = cm[g.y]; return !!(c && c.id && (g.a === c.id || g.h === c.id)); };
  return Object.assign({}, App.db, { games: App.db.games.filter(g => mode === "only" ? mine(g) : !mine(g)) });
}
function stats() { const m = App.noFilter ? "all" : gameFilter(); if (App.S && App.Smode === m) return App.S; App.Smode = m; return App.S = Core.stats(filteredDB(m), App.teams); }
function toast(m) { const t = document.createElement("div"); t.className = "toast"; t.textContent = m; document.body.appendChild(t); setTimeout(() => t.remove(), 2600); }

async function loadTeams() {
  let rows = null;
  try {
    const r = await fetch("uniforms.xlsx", { cache: "no-store" });
    if (r.ok) { const wb = XLSX.read(await r.arrayBuffer()); const ws = wb.Sheets["Uniforms"] || wb.Sheets[wb.SheetNames[0]]; rows = XLSX.utils.sheet_to_json(ws); App.sheetStatus = "Loaded uniforms.xlsx (" + rows.length + " rows)."; }
    else App.sheetStatus = "uniforms.xlsx not found in the site folder (" + r.status + ").";
  } catch (e) { App.sheetStatus = "Couldn't read uniforms.xlsx (" + e.message + "). Using the last saved copy."; }
  const sheet = rows ? Core.teamsFromRows(rows) : (App.db.sheet || []);
  const { teams, report } = Core.syncTeams(App.db, sheet);
  App.teams = teams; App.teamReport = report; App.S = null;
  applyBadges();
  await save();
}
// Badge colors you picked on a team page override the ones from uniforms.xlsx.
function applyBadges() { const B = App.db.badges || {}; for (const id in App.teams) { const t = App.teams[id]; if (!t.auto) t.auto = { c1: t.c1 }; const o = B[id] || {}; t.c1 = o.c1 || t.auto.c1; t.ink = o.ink || null; t.ring = o.ring || null; } }

// ---------- Small render helpers ----------
const T = id => stats().T(id);
// Team badge: a coin in the main color, ringed in the third, with the team's first letter in the game's own font.
const Badge = (() => {
  const lum = h => { const c = [0, 2, 4].map(i => parseInt(h.slice(i, i + 2), 16) / 255).map(v => v <= .03928 ? v / 12.92 : ((v + .055) / 1.055) ** 2.4); return .2126 * c[0] + .7152 * c[1] + .0722 * c[2]; };
  const con = (a, b) => { const x = lum(a), y = lum(b); return (Math.max(x, y) + .05) / (Math.min(x, y) + .05); };
  const pick = (bg, list, min) => { for (const c of list) if (c && con(c, bg) >= min) return c; return con("FFFFFF", bg) >= con("111111", bg) ? "FFFFFF" : "111111"; };
  const glyphs = {};
  const glyph = ch => glyphs[ch] || (glyphs[ch] = (() => { const src = ((self.RBFONT || {})[ch] || (self.RBFONT || {}).O || [[]])[0]; let a = src.findIndex(x => x.includes("#")), b = src.length - 1; if (a < 0) return []; while (b > a && !src[b].includes("#")) b--; b = Math.max(b, a + 6); const rows = src.slice(a, b + 1); let l = 99, r = 0; rows.forEach(x => { const i = x.indexOf("#"), j = x.lastIndexOf("#"); if (i >= 0) { l = Math.min(l, i); r = Math.max(r, j); } }); return rows.map(x => x.slice(l, r + 1)); })());
  const S = 3.2; // one size for every letter; the widest (M, 7x7) keeps 3 units clear of the ring
  const cache = {};
  return t => { const k = [t.name, t.c1, t.c2, t.c3, t.ink, t.ring].join("|"); if (cache[k]) return cache[k];
    // Letter is color A unless it's hard to read on the coin, then color B; the other one is the ring.
    const A = t.c2, B = t.c3 || (t.c1 === "FFFFFF" ? "1F2937" : "FFFFFF"); let ink, ring;
    if (con(A, t.c1) >= 2.6) { ink = A; ring = B; } else if (con(B, t.c1) >= 2.6) { ink = B; ring = A; }
    else { ink = con("FFFFFF", t.c1) >= con("111111", t.c1) ? "FFFFFF" : "111111"; ring = con(A, t.c1) >= con(B, t.c1) ? A : B; }
    if (t.ink) ink = t.ink; if (t.ring) ring = t.ring;
    const ch = ((t.name || "").match(/[A-Za-z0-9]/) || ["O"])[0].toUpperCase(); const g = glyph(ch); const w = (g[0] || "").length * S, ox = 24 - w / 2, oy = 24 - 7 * S / 2;
    let px = ""; g.forEach((row, y) => [...row].forEach((v, x) => { if (v === "#") px += `<rect x="${(ox + x * S).toFixed(2)}" y="${(oy + y * S).toFixed(2)}" width="${S}" height="${S}"/>`; }));
    return cache[k] = `<svg class="badge" viewBox="0 0 48 48" aria-hidden="true"><circle cx="24" cy="24" r="21.5" fill="#${t.c1}" stroke="#${ring}" stroke-width="5"/><g fill="#${ink}" shape-rendering="crispEdges">${px}</g></svg>`; };
})();
const chip = t => Badge(t);
function team(id, opts) {
  opts = opts || {}; const t = T(id);
  return `<a class="team" href="#/team/${esc(id)}">${chip(t)}<span>${esc(opts.code ? t.code : t.name)}</span>${opts.rank ? ` <span class="rk">#${opts.rank}</span>` : ""}</a>`;
}
function rec(w, l, t) { return `${w}-${l}${t ? "-" + t : ""}`; }
function loc(g, id) { return g.n ? "N" : g.h === id ? "H" : "A"; }
function sortable(tableId) {
  const tb = document.getElementById(tableId); if (!tb) return;
  tb.querySelectorAll("th[data-k]").forEach((th, ci) => th.addEventListener("click", () => {
    const k = th.dataset.k; const dir = th.dataset.dir === "asc" ? "desc" : "asc";
    tb.querySelectorAll("th").forEach(x => { x.classList.remove("sorted"); delete x.dataset.dir; }); th.classList.add("sorted"); th.dataset.dir = dir;
    const body = tb.tBodies[0]; const rows = [...body.rows];
    rows.sort((a, b) => { const va = a.dataset[k], vb = b.dataset[k]; const na = parseFloat(va), nb = parseFloat(vb); const c = (!isNaN(na) && !isNaN(nb)) ? na - nb : String(va).localeCompare(String(vb)); return dir === "asc" ? c : -c; });
    rows.forEach(r => body.appendChild(r));
  }));
}
function gameCard(g, opts) {
  opts = opts || {};
  const aw = g.w === g.a, hw = g.w === g.h;
  const line = (id, sc, win, rk) => `<div class="ln ${win ? "win" : ""}"><span class="lt"><span class="rk rkslot">${rk ? "#" + rk : ""}</span>${team(id)}</span><span class="num">${sc}</span></div>`;
  const up = isUpset(g);
  return `<div class="game" onclick="location.hash='#/h2h?a=${g.a}&b=${g.h}'">${line(g.a, g.as, aw, g.ar)}${line(g.h, g.hs, hw, g.hr)}<div class="meta">${esc(g.label)}${g.n ? " · neutral" : ""}${g.lo ? " · " + esc(g.lo) : ""}${up ? (opts.strong ? ' · <span class="tag gold">Upset</span>' : ' <span class="upset" title="Upset">▲ upset</span>') : ""}${g.cross ? ' <span class="tag">FBS v FCS</span>' : ""}</div></div>`;
}
function isUpset(g) { if (!g.w) return false; const wr = g.w === g.a ? g.ar : g.hr, lr = g.w === g.a ? g.hr : g.ar; return lr != null && (wr == null || wr - lr >= 5); }
function upsetSize(g) { const wr = g.w === g.a ? g.ar : g.hr, lr = g.w === g.a ? g.hr : g.ar; return (wr == null ? 31 : wr) - lr; }
const sel = (name, opts, cur) => `<select data-p="${name}">${opts.map(o => `<option value="${esc(o[0])}" ${String(o[0]) === String(cur) ? "selected" : ""}>${esc(o[1])}</option>`).join("")}</select>`;
function bindParams(route) { document.querySelectorAll("[data-p]").forEach(el => el.addEventListener("change", () => { const p = new URLSearchParams(location.hash.split("?")[1] || ""); p.set(el.dataset.p, el.value); location.hash = route + "?" + p.toString(); })); }
function segBtns(name, opts, cur) { return `<span class="seg">${opts.map(o => `<button data-seg="${name}" data-v="${esc(o[0])}" aria-pressed="${String(o[0]) === String(cur)}">${esc(o[1])}</button>`).join("")}</span>`; }
function bindSeg(route) { document.querySelectorAll("[data-seg]").forEach(el => el.addEventListener("click", () => { const p = new URLSearchParams(location.hash.split("?")[1] || ""); p.set(el.dataset.seg, el.dataset.v); location.hash = route + "?" + p.toString(); })); }
function latestKey(S) { const g = S.games[S.games.length - 1]; return g ? { y: g.y, k: g.k } : null; }
function noData() { return `<div class="box"><h2>No games yet</h2><p>Import a week of screenshots to get started: all the <b>Schedule</b> pages for one week, plus the <b>Ranking</b> pages.</p><a class="btn gold" href="#/import">Import screenshots</a></div>`; }

// ---------- Rivalries ----------
const rivKey = (a, b) => [a, b].sort().join("|");
function rivals() { return (App.db.rivals || []).filter(r => App.teams[r.a] && App.teams[r.b]); }
function isRival(a, b) { return rivals().some(r => rivKey(r.a, r.b) === rivKey(a, b)); }
async function addRival(a, b, tier) { if (!a || !b || a === b || isRival(a, b)) return; (App.db.rivals = App.db.rivals || []).push({ a, b, at: Date.now(), tier: tier || "minor" }); await save(); }
function rivalOf(a, b) { return (App.db.rivals || []).find(r => rivKey(r.a, r.b) === rivKey(a, b)); }
async function setRival(a, b, patch) { const r = rivalOf(a, b); if (r) { Object.assign(r, patch); await save(); } }
// Type-to-find team box: a text field with suggestions; resolves "Name (CODE)", a name or a code.
function teamField(attrs, val) { return `<input type="text" class="tf" list="teamlist" autocomplete="off" autocapitalize="words" spellcheck="false" placeholder="Type a team" ${attrs} value="${esc(val ? T(val).name + " (" + T(val).code + ")" : "")}">`; }
function teamDatalist(S) { return `<datalist id="teamlist">${teamOptions(S).map(([id, l]) => `<option value="${esc(App.teams[id].name + " (" + App.teams[id].code + ")")}">${esc(l)}</option>`).join("")}</datalist>`; }
function teamFromField(v) { v = String(v || "").trim(); if (!v) return null; const m = v.match(/\(([^()]+)\)\s*$/); const R = Core.resolver(App.db, App.teams); return (m && R.code(m[1])) || R.any(v.replace(/\s*\([^()]*\)\s*$/, "")) || R.any(v); }
async function removeRival(a, b) { App.db.rivals = (App.db.rivals || []).filter(r => rivKey(r.a, r.b) !== rivKey(a, b)); await save(); }
// One past meeting in two lines: when and where, then the score (team a on the left).
function meetRow(g, a) {
  const b = g.a === a ? g.h : g.a; const sa = g.a === a ? g.as : g.hs, sb = g.a === a ? g.hs : g.as; const ra = g.a === a ? g.ar : g.hr, rb = g.a === a ? g.hr : g.ar;
  const where = g.n ? "neutral" : g.h === a ? "home" : "away";
  return `<div class="meet"><div class="m1">${g.y} ${esc(g.label)}${g.ti ? " · " + esc(g.ti) : ""} · ${where}${isUpset(g) ? ' <span class="upset">▲ upset</span>' : ""}</div>
    <div class="m2"><span class="${sa > sb ? "win" : ""}">${ra ? `<span class="rk">#${ra}</span> ` : ""}${team(a, { code: true })} <span class="num sc2">${sa}</span></span><span class="muted">–</span><span class="${sb > sa ? "win" : ""}"><span class="num sc2">${sb}</span> ${team(b, { code: true })}${rb ? ` <span class="rk">#${rb}</span>` : ""}</span></div></div>`;
}
function teamOptions(S) { const fv = favIds(); return Object.values(App.teams).filter(t => t.active || S.at[t.id]).sort((x, y) => (fv.includes(y.id) - fv.includes(x.id)) || x.name.localeCompare(y.name)).map(t => [t.id, (fv.includes(t.id) ? "★ " : "") + t.name + " (" + t.code + ")"]); }

// ---------- Pages ----------
const Pages = {};
// ---------- Favorites & coaching ----------
function coachMap() { return App.coach || (App.coach = Core.coaching(App.db)); }
function coachedIds() { return [...new Set(Object.values(coachMap()).map(c => c.id).filter(Boolean))]; }
function favIds() { const f = App.db.favs || []; return [...new Set([...coachedIds(), ...f])].filter(id => App.teams[id]); }
function isFav(id) { return favIds().includes(id); }
async function toggleFav(id) {
  if (coachedIds().includes(id)) { toast("Teams you've coached stay on your shortlist."); return; }
  const f = App.db.favs = App.db.favs || []; const i = f.indexOf(id); if (i >= 0) f.splice(i, 1); else f.push(id);
  await save(); render(true);
}
function favBox(S, y) {
  const ids = favIds(); if (!ids.length) return "";
  const cm = coachMap(); const L = latestKey(S);
  const rankNow = id => { const ks = S.rankKeys[y] || []; if (!ks.length) return null; const tab = S.levelOf(y, id) === "FCS" ? "minor" : "major"; const p = S.poll(y, ks[ks.length - 1], tab).find(x => x.t === id); return p ? p.r : null; };
  const lastGame = id => { const gs = S.seq(id); return gs.length ? gs[gs.length - 1] : null; };
  const row = id => {
    const r = y ? S.season(id, y) : null; const rk = rankNow(id); const g = lastGame(id);
    let res = `<span class="muted">—</span>`;
    if (g) {
      const us = g.a === id ? g.as : g.hs, th = g.a === id ? g.hs : g.as, o = g.a === id ? g.h : g.a;
      const R = us > th ? "W" : us < th ? "L" : "T"; const off = !(L && g.y === L.y && g.k === L.k);
      res = off ? `<span class="muted">Off</span>` : `<b class="${R === "W" ? "w" : R === "L" ? "l" : ""}">${R} ${us}-${th}</b> <span class="muted">${g.h === id || g.n ? "vs" : "@"}</span> <a class="code" href="#/team/${o}" onclick="event.stopPropagation()">${esc(T(o).code)}</a>`;
    }
    return `<tr class="link" onclick="location.hash='#/team/${id}'"><td class="n rk" style="width:2.6em">${rk ? "#" + rk : ""}</td><td>${team(id)}${cm[y] && cm[y].id === id ? ' <span class="tag gold">C</span>' : ""}</td><td class="n small muted">${r ? rec(r.w, r.l, r.tie) : ""}</td><td class="n small">${res}</td></tr>`;
  };
  let open = true; try { open = localStorage.getItem("favOpen") !== "0"; } catch (e) {}
  return `<details class="box favs" ${open ? "open" : ""} ontoggle="try{localStorage.setItem('favOpen',this.open?'1':'0')}catch(e){}"><summary><h2>Your teams</h2></summary>
    <table><thead><tr><th></th><th></th><th class="n">W-L</th><th class="n">${L ? esc(Core.weekLabel(Core.unkey(L.k).ph, Core.unkey(L.k).wk)) : ""}</th></tr></thead><tbody>${ids.map(row).join("")}</tbody></table>
    <p class="tiny muted">Star a team on its page to add it here. Teams you've coached are added automatically (C = coaching now).</p></details>`;
}

Pages.coach = () => {
  const S = stats(); if (!S.games.length) return noData();
  const cm = coachMap(); const ys = Object.keys(cm).map(Number).sort((a, b) => a - b);
  const mine = ys.filter(y => cm[y].id);
  const pend = ys.filter(y => !cm[y].id);
  const note = `<p class="small muted">Your team is the first game on page 1 of each week's schedule. A team that's first in 4 or more games in a season is the one you coached that year.</p>`;
  if (!mine.length) return `<div class="box"><h2>Coach</h2>${note}${pend.length ? `<p>Not enough weeks yet: ${pend.map(y => `${y} (${cm[y].n} week${cm[y].n === 1 ? "" : "s"} so far${cm[y].cand ? ", looks like " + esc(T(cm[y].cand).name) : ""})`).join(", ")}.</p>` : ""}</div>`;
  const seasons = mine.map(y => ({ y, id: cm[y].id, r: S.season(cm[y].id, y) })).filter(x => x.r);
  const games = seasons.flatMap(x => x.r.games.map(g => ({ g, id: x.id })));
  const res = (g, id) => { const us = g.a === id ? g.as : g.hs, th = g.a === id ? g.hs : g.as; return { us, th, r: us > th ? "w" : us < th ? "l" : "t", opp: g.a === id ? g.h : g.a, oppRank: g.a === id ? g.hr : g.ar }; };
  const tot = { w: 0, l: 0, t: 0, pf: 0, pa: 0, po: [0, 0], bowl: [0, 0], conf: 0, natl: 0, rankedW: 0, rankedL: 0, wr: 0, top: 0 };
  games.forEach(({ g, id }) => { const x = res(g, id); tot[x.r === "t" ? "t" : x.r]++; tot.pf += x.us; tot.pa += x.th; if (g.t === "po") tot.po[x.r === "w" ? 0 : 1]++; if (g.t === "bowl") tot.bowl[x.r === "w" ? 0 : 1]++; if (x.oppRank) { if (x.r === "w") tot.rankedW++; else if (x.r === "l") tot.rankedL++; } });
  seasons.forEach(x => { if (x.r.confChamp) tot.conf++; if (x.r.champ) tot.natl++; tot.wr += x.r.weeksRanked || 0; tot.top += x.r.weeksTop || 0; });
  // streaks across the whole career
  let cur = 0, best = 0, bestEnd = null; games.forEach(({ g, id }) => { if (res(g, id).r === "w") { cur++; if (cur > best) { best = cur; bestEnd = g; } } else cur = 0; });
  const opp = {}; games.forEach(({ g, id }) => { const x = res(g, id); const o = opp[x.opp] = opp[x.opp] || { id: x.opp, n: 0, w: 0, l: 0, t: 0, pf: 0, pa: 0 }; o.n++; o[x.r]++; o.pf += x.us; o.pa += x.th; });
  const signature = games.map(({ g, id }) => ({ g, id, x: res(g, id) })).filter(o => o.x.r === "w" && o.x.oppRank).sort((a, b) => a.x.oppRank - b.x.oppRank).slice(0, 5);
  const teamsUsed = [...new Set(seasons.map(x => x.id))];
  return `<div class="box"><h2>Coach</h2>
    <div class="tiles">
      <div class="tile"><b>${rec(tot.w, tot.l, tot.t)}</b><span>career (${pct((tot.w + tot.t / 2) / Math.max(1, tot.w + tot.l + tot.t))})</span></div>
      <div class="tile"><b>${seasons.length}</b><span>season${seasons.length === 1 ? "" : "s"} · ${teamsUsed.length} team${teamsUsed.length === 1 ? "" : "s"}</span></div>
      <div class="tile"><b>${tot.natl}</b><span>national titles</span></div>
      <div class="tile"><b>${tot.conf}</b><span>conference titles</span></div>
      <div class="tile"><b>${rec(tot.po[0], tot.po[1])}</b><span>playoff record</span></div>
      <div class="tile"><b>${rec(tot.bowl[0], tot.bowl[1])}</b><span>bowl record</span></div>
      <div class="tile"><b>${rec(tot.rankedW, tot.rankedL)}</b><span>vs ranked teams</span></div>
      <div class="tile"><b>${best}</b><span>longest win streak</span></div>
      <div class="tile"><b>${tot.wr}</b><span>weeks ranked${tot.top ? " · " + tot.top + " at #1" : ""}</span></div>
      <div class="tile"><b>${((tot.pf - tot.pa) / Math.max(1, games.length)).toFixed(1)}</b><span>avg margin</span></div>
    </div>${pend.length ? `<p class="small muted">Still working out ${pend.join(", ")} (fewer than 4 weeks in).</p>` : ""}</div>
  <div class="box"><h2>Seasons</h2><div class="scroll"><table><thead><tr><th>Year</th><th>Team</th><th class="n">W-L</th><th class="n">Conf</th><th class="n">Final</th><th class="n hide-sm">Rating</th><th>Postseason</th></tr></thead><tbody>
    ${seasons.slice().reverse().map(({ y, id, r }) => `<tr class="link" onclick="location.hash='#/team/${id}?y=${y}'"><td>${y}</td><td>${team(id)}</td><td class="n">${rec(r.w, r.l, r.tie)}</td><td class="n">${rec(r.cw, r.cl)}</td><td class="n rk">${r.finalRank ? "#" + r.finalRank : ""}</td><td class="n hide-sm">${f1(r.rt)}</td><td class="small">${[r.confChamp ? "Conf champs" : "", postShort(r) === "Conf champs" ? "" : postShort(r)].filter(Boolean).join(" · ")}</td></tr>`).join("")}
  </tbody></table></div></div>
  ${signature.length ? `<div class="box"><h2>Signature wins</h2><table><tbody>${signature.map(o => `<tr><td class="n rk">#${o.x.oppRank}</td><td>${o.x.us}-${o.x.th} ${o.g.h === o.id || o.g.n ? "vs" : "@"} ${team(o.x.opp)}</td><td class="small muted">${o.g.y} ${esc(o.g.label)}</td></tr>`).join("")}</tbody></table></div>` : ""}
  <div class="box"><h2>Against every opponent</h2><div class="scroll"><table id="cop"><thead><tr><th data-k="name">Opponent</th><th data-k="n" class="n">G</th><th data-k="pct" class="n">W-L</th><th data-k="d" class="n">Pts</th></tr></thead><tbody>
    ${Object.values(opp).sort((a, b) => b.n - a.n || (b.w - b.l) - (a.w - a.l)).map(o => `<tr data-name="${esc(T(o.id).name)}" data-n="${o.n}" data-pct="${(o.w + o.t / 2) / o.n + o.n / 1000}" data-d="${o.pf - o.pa}"><td>${team(o.id)}</td><td class="n">${o.n}</td><td class="n ${o.w > o.l ? "w" : o.l > o.w ? "l" : ""}">${rec(o.w, o.l, o.t)}</td><td class="n">${o.pf}-${o.pa}</td></tr>`).join("")}
  </tbody></table></div></div>`;
};
Pages.coach.after = () => sortable("cop");


Pages.home = () => {
  const S = stats(); if (!S.games.length) return noData() + teamsStatus();
  const L = latestKey(S); const y = L.y, k = L.k; const u = Core.unkey(k);
  const wk = S.games.filter(g => g.y === y && g.k === k);
  const featured = wk.slice().sort((a, b) => Math.min(a.ar || 99, a.hr || 99) - Math.min(b.ar || 99, b.hr || 99));
  const pk = (S.rankKeys[y] || []).filter(x => x <= k).pop(); const poll = pk != null ? S.poll(y, pk).slice(0, 10) : [];
  const ups = wk.filter(isUpset).sort((a, b) => upsetSize(b) - upsetSize(a));
  const blow = wk.slice().sort((a, b) => b.margin - a.margin)[0], hi = wk.slice().sort((a, b) => (b.as + b.hs) - (a.as + a.hs))[0];
  const unbeaten = Object.values(S.ts).filter(r => r.y === y && r.l === 0 && r.w >= 3).sort((a, b) => b.w - a.w || (b.rt || 0) - (a.rt || 0));
  const streaks = Object.values(App.teams).map(t => ({ t, s: S.streaks(t.id).current })).filter(x => x.s && x.s.r === "w" && x.s.n >= 5).sort((a, b) => b.s.n - a.s.n).slice(0, 8);
  return `${favBox(S, y)}
  <div class="box"><h2>${y} · ${esc(Core.weekLabel(u.ph, u.wk))}</h2>
    <div class="tiles">
      <div class="tile"><b>${wk.length}</b><span>games this week</span></div>
      <div class="tile"><b>${ups.length}</b><span>upsets</span></div>
      ${blow ? `<div class="tile"><b>${blow.margin}</b><span>biggest margin</span></div>` : ""}
      ${hi ? `<div class="tile"><b>${hi.as + hi.hs}</b><span>most combined points</span></div>` : ""}
    </div>
    ${ups.length ? `<h3>Upsets</h3><div class="games">${ups.slice(0, 6).map(g => gameCard(g, { strong: true })).join("")}</div>` : ""}
    <h3>Top matchups</h3><div class="games">${featured.slice(0, 12).map(g => gameCard(g)).join("")}</div>
    <p><a class="btn small" href="#/week?y=${y}&k=${k}">All ${wk.length} games</a></p>
  </div>
  <div class="grid g2">
    ${poll.length ? `<div class="box"><h2>Top 10</h2>${pollTable(S, y, pk, poll, "home-poll")}<p class="row"><a class="btn small" href="#/polls?y=${y}&k=${pk}">Full poll</a><a class="btn small" href="#/polls?y=${y}&v=cmp">Compare with mine</a></p></div>` : ""}
    <div class="box"><h2>Still unbeaten</h2>${unbeaten.length ? `<table><tbody>${unbeaten.slice(0, 12).map(r => `<tr><td>${team(r.id)}</td><td class="n">${rec(r.w, r.l)}</td><td class="n muted small">${esc(r.level)}</td></tr>`).join("")}</tbody></table>` : `<div class="empty">No unbeaten teams left.</div>`}
    ${streaks.length ? `<h3>Longest active win streaks</h3><table><tbody>${streaks.map(x => `<tr><td>${team(x.t.id)}</td><td class="n">${x.s.n} W</td></tr>`).join("")}</tbody></table>` : ""}</div>
  </div>
  ${champsBox(S)}`;
};
function pollTable(S, y, k, rows, id) {
  return `<table id="${id}"><tbody>${rows.map(r => { const mv = r.p ? r.p - r.r : null; const sr = S.season(r.t, y);
    return `<tr><td class="n rk">${r.r}</td><td>${team(r.t)}</td><td class="n">${rec(r.w, r.l)}</td><td class="n small ${mv > 0 ? "up" : mv < 0 ? "down" : "muted"}">${mv == null ? "" : mv > 0 ? "▲" + mv : mv < 0 ? "▼" + (-mv) : "–"}</td><td class="n small muted hide-sm">${sr && sr.rt != null ? f1(sr.rt) : ""}</td></tr>`; }).join("")}</tbody></table>`;
}
function champsBox(S) {
  const ys = Object.keys(S.champs).map(Number).sort((a, b) => b - a); if (!ys.length) return "";
  return `<div class="box"><h2>National champions</h2><table><thead><tr><th>Year</th><th>FBS</th><th>FCS</th></tr></thead><tbody>${ys.map(y => `<tr><td>${y}</td><td>${S.champs[y].FBS ? team(S.champs[y].FBS.t) : "—"}</td><td>${S.champs[y].FCS ? team(S.champs[y].FCS.t) : "—"}</td></tr>`).join("")}</tbody></table></div>`;
}
function teamsStatus() { const n = Object.values(App.teams).filter(t => t.active).length; return `<p class="small muted">${n} teams loaded. ${esc(App.sheetStatus)}</p>`; }

Pages.week = (q) => {
  const S = stats(); if (!S.games.length) return noData();
  const L = latestKey(S); const y = +(q.get("y") || L.y); const ks = [...new Set(S.games.filter(g => g.y === y).map(g => g.k))].sort((a, b) => a - b);
  const k = +(q.get("k") || ks[ks.length - 1]); const lv = q.get("lv") || "All";
  const gs = S.games.filter(g => g.y === y && g.k === k && (lv === "All" || S.levelOf(y, g.a) === lv || S.levelOf(y, g.h) === lv));
  return `<div class="box"><h2>Results</h2><div class="row">${sel("y", S.years.map(x => [x, x]), y)}${sel("k", ks.map(x => { const u = Core.unkey(x); return [x, Core.weekLabel(u.ph, u.wk)]; }), k)}${segBtns("lv", [["All", "All"], ["FBS", "FBS"], ["FCS", "FCS"]], lv)}</div>
  <p class="small muted">${gs.length} games</p><div class="games">${gs.map(g => gameCard(g)).join("")}</div></div>`;
};
Pages.week.after = () => { bindParams("#/week"); bindSeg("#/week"); };

Pages.standings = (q) => {
  const S = stats(); if (!S.games.length) return noData();
  const yv = q.get("y") || String(latestKey(S).y); const lv = q.get("lv") || "FBS"; const view = q.get("v") || "conf";
  const all = yv === "all";
  let rows;
  if (all) rows = Object.values(S.at).map(a => ({ ...a, conf: T(a.id).conf, level: T(a.id).level, all: true }));
  else rows = Object.values(S.ts).filter(r => r.y === +yv);
  rows = rows.filter(r => lv === "All" || r.level === lv);
  const head = `<div class="row">${sel("y", [["all", "All-time"], ...S.years.slice().reverse().map(x => [x, x])], yv)}${segBtns("lv", [["FBS", "FBS"], ["FCS", "FCS"], ["All", "All"]], lv)}${segBtns("v", [["conf", "By conference"], ["all", "One table"]], view)}</div>`;
  const tbl = (list, id, showConf) => `<div class="scroll"><table id="${id}"><thead><tr><th data-k="name">Team</th>${showConf ? `<th data-k="conf" class="hide-sm">Conf</th>` : ""}<th data-k="cpct" class="n">Conf</th><th data-k="pct" class="n">Overall</th><th data-k="pf" class="n hide-sm">PF</th><th data-k="pa" class="n hide-sm">PA</th><th data-k="d" class="n">Diff</th>${all ? `<th data-k="ct" class="n">Conf ★</th><th data-k="nt" class="n">Natl ★</th>` : `<th data-k="rk" class="n">Rank</th><th data-k="rt" class="n">Rating</th><th class="hide-sm">Post</th>`}</tr></thead><tbody>
    ${list.map(r => { const cp = (r.cw + r.cl) ? r.cw / (r.cw + r.cl) : 0; return `<tr data-name="${esc(T(r.id).name)}" data-conf="${esc(r.conf)}" data-cpct="${cp + r.cw / 1000}" data-pct="${r.pct + r.w / 1000}" data-pf="${r.pf}" data-pa="${r.pa}" data-d="${r.pf - r.pa}" data-rk="${r.finalRank || 99}" data-rt="${r.rt || 0}" data-ct="${r.confTitles || 0}" data-nt="${r.champs || 0}" class="${r.champ ? "hl" : ""}">
      <td>${team(r.id)}${r.confChamp ? ' <span class="tag gold">Conf ★</span>' : ""}${r.champ ? ' <span class="tag gold">Natl ★</span>' : ""}</td>${showConf ? `<td class="hide-sm small">${esc(r.conf)}</td>` : ""}<td class="n">${rec(r.cw, r.cl)}</td><td class="n">${rec(r.w, r.l, r.tie)}</td><td class="n hide-sm">${r.pf}</td><td class="n hide-sm">${r.pa}</td><td class="n">${sgn(r.pf - r.pa)}</td>
      ${all ? `<td class="n">${r.confTitles}</td><td class="n">${r.champs}</td>` : `<td class="n rk">${r.finalRank ? "#" + r.finalRank : ""}</td><td class="n">${f1(r.rt)}</td><td class="small hide-sm">${postShort(r)}</td>`}</tr>`; }).join("")}</tbody></table></div>`;
  const order = (a, b) => { const ca = (a.cw + a.cl) ? a.cw / (a.cw + a.cl) : 0, cb = (b.cw + b.cl) ? b.cw / (b.cw + b.cl) : 0; return cb - ca || b.pct - a.pct || (b.pf - b.pa) - (a.pf - a.pa); };
  let body = "";
  if (view === "conf") {
    const confs = {}; rows.forEach(r => (confs[r.conf] = confs[r.conf] || []).push(r));
    body = Object.keys(confs).sort().map((c, i) => `<div class="box"><h2>${esc(c)}</h2>${tbl(confs[c].sort(order), "st" + i, false)}</div>`).join("");
  } else body = `<div class="box"><h2>${all ? "All-time" : yv} standings</h2>${tbl(rows.sort((a, b) => b.pct - a.pct || (b.pf - b.pa) - (a.pf - a.pa)), "st0", true)}</div>`;
  return `<div class="box"><h2>Standings</h2>${head}<p class="small muted">Conference record counts regular-season games against teams in the same conference that season. Rating = average margin (capped at 24) adjusted for opponents' ratings.</p></div>${body}`;
};
Pages.standings.after = () => { bindParams("#/standings"); bindSeg("#/standings"); document.querySelectorAll("table[id^=st]").forEach(t => sortable(t.id)); };
function postShort(r) {
  if (r.champ) return "National champs";
  if (r.playoff) return `${r.playoff.res === "w" ? "Won" : "Lost"} ${r.playoff.round || "playoff"}`;
  if (r.bowl) return `${r.bowl.res === "w" ? "Won" : "Lost"} ${esc(r.bowl.g.ti || "bowl")}`;
  return r.confChamp ? "Conf champs" : "";
}

Pages.teams = (q) => {
  const S = stats(); const lv = q.get("lv") || "All"; const qs = (q.get("q") || "").toLowerCase();
  const favs = favIds(); const list = Object.values(App.teams).filter(t => (t.active || S.at[t.id]) && (lv === "All" || t.level === lv || (lv === "fav" && favs.includes(t.id))) && (!qs || (t.name + " " + t.code + " " + t.conf).toLowerCase().includes(qs)));
  return `<div class="box"><h2>Teams</h2><div class="row"><input type="text" id="tq" placeholder="Search name, code, conference" value="${esc(qs)}" style="flex:1;min-width:180px">${segBtns("lv", [["All", "All"], ["fav", "★"], ["FBS", "FBS"], ["FCS", "FCS"]], lv)}</div>
  <div class="scroll"><table id="tt"><thead><tr><th data-k="name">Team</th><th data-k="conf" class="hide-sm">Conference</th><th data-k="lv">Lvl</th><th data-k="pct" class="n">All-time</th><th data-k="ct" class="n">Conf ★</th><th data-k="nt" class="n">Natl ★</th><th data-k="bw" class="n hide-sm">Bowls</th><th data-k="wr" class="n hide-sm">Wks ranked</th></tr></thead><tbody>
  ${list.map(t => { const a = S.at[t.id] || { w: 0, l: 0, pct: 0, confTitles: 0, champs: 0, bowlW: 0, bowlL: 0, weeksRanked: 0 };
    return `<tr class="link" onclick="location.hash='#/team/${t.id}'" data-name="${esc(t.name)}" data-conf="${esc(t.conf)}" data-lv="${t.level}" data-pct="${a.pct + a.w / 1e4}" data-ct="${a.confTitles}" data-nt="${a.champs}" data-bw="${a.bowlW}" data-wr="${a.weeksRanked}">
    <td>${favs.includes(t.id) ? '<span class="rk">★</span> ' : ""}${team(t.id)} <span class="code">${esc(t.code)}</span></td><td class="hide-sm small">${esc(t.conf)}</td><td class="small">${t.level}</td><td class="n">${rec(a.w, a.l)}</td><td class="n">${a.confTitles || ""}</td><td class="n">${a.champs || ""}</td><td class="n hide-sm">${a.bowlW + a.bowlL ? rec(a.bowlW, a.bowlL) : ""}</td><td class="n hide-sm">${a.weeksRanked || ""}</td></tr>`; }).join("")}
  </tbody></table></div><p class="small muted">${list.length} teams</p></div>`;
};
Pages.teams.after = () => { bindSeg("#/teams"); sortable("tt"); const i = $("#tq"); let tm; i.addEventListener("input", () => { clearTimeout(tm); tm = setTimeout(() => { const p = new URLSearchParams(location.hash.split("?")[1] || ""); p.set("q", i.value); history.replaceState(null, "", "#/teams?" + p); render(true); const j = $("#tq"); j.focus(); j.setSelectionRange(j.value.length, j.value.length); }, 250); }); };

Pages.team = (q, id) => {
  const S = stats(); const t = T(id); if (!t || !t.name) return `<div class="empty">Unknown team.</div>`;
  const a = S.at[id]; const seasons = Object.values(S.ts).filter(r => r.id === id).sort((x, y) => y.y - x.y);
  const y = +(q.get("y") || (seasons[0] ? seasons[0].y : 0)); const cur = S.season(id, y);
  const st = S.streaks(id); const opps = S.opponents(id);
  const lf = q.get("loc") || "all", tf = q.get("type") || "all";
  const games = S.seq(id);
  const filt = g => (lf === "all" || loc(g, id).toLowerCase() === lf) && (tf === "all" || (tf === "post" ? g.post : !g.post));
  const oppF = {}; for (const g of games.filter(filt)) { const o = g.a === id ? g.h : g.a; const r = oppF[o] = oppF[o] || { id: o, w: 0, l: 0, t: 0, pf: 0, pa: 0, n: 0, last: null }; const us = g.a === id ? g.as : g.hs, th = g.a === id ? g.hs : g.as; r.n++; r.pf += us; r.pa += th; us > th ? r.w++ : us < th ? r.l++ : r.t++; r.last = g; }
  const res = g => { const us = g.a === id ? g.as : g.hs, th = g.a === id ? g.hs : g.as; return { us, th, r: us > th ? "W" : us < th ? "L" : "T" }; };
  const big = games.map(g => ({ g, d: res(g).us - res(g).th }));
  const bw = big.filter(x => x.d > 0).sort((p, q2) => q2.d - p.d)[0], bl = big.filter(x => x.d < 0).sort((p, q2) => p.d - q2.d)[0];
  const most = games.map(g => ({ g, s: res(g).us })).sort((p, q2) => q2.s - p.s)[0];
  return `
  <div class="hero" style="background:linear-gradient(90deg,#${t.c1} 0 70%,#${t.c2} 70% 100%);border-color:#${t.c2}">
    <div class="swatch">${Badge(t)}</div>
    <div style="text-shadow:2px 2px 0 rgba(0,0,0,.55)"><div class="big">${esc(t.name)}</div><div>${(() => { const ys = Object.entries(coachMap()).filter(([, c]) => c.id === id).map(([y]) => y); return ys.length ? `<span class="tag gold" style="margin:0 6px 0 0">Coached ${ys.join(", ")}</span>` : ""; })()}${esc(t.code)} · ${esc(t.conf)} · ${t.level}${t.active === false ? " · no longer in uniforms.xlsx" : ""}</div></div>
    <div style="margin-left:auto;display:flex;gap:8px"><button class="btn small ${isFav(id) ? "gold" : ""}" id="favB" aria-pressed="${isFav(id)}">${isFav(id) ? "★ Favorite" : "☆ Favorite"}</button><button class="btn small" id="badgeB">Badge</button><a class="btn small" href="#/h2h?a=${id}">Compare</a></div>
  </div>
  ${App.badgeOpen === id ? badgeEditor(t) : ""}
  ${a ? `<div class="tiles">
    <div class="tile"><b>${rec(a.w, a.l, a.tie)}</b><span>all-time (${pct(a.pct)})</span></div>
    <div class="tile"><b>${a.champs}</b><span>national titles</span></div>
    <div class="tile"><b>${a.confTitles}</b><span>conference titles</span></div>
    <div class="tile"><b>${rec(a.bowlW, a.bowlL)}</b><span>bowl record</span></div>
    <div class="tile"><b>${rec(a.poW, a.poL)}</b><span>playoff record</span></div>
    <div class="tile"><b>${a.weeksRanked}</b><span>weeks ranked${a.weeksTop ? " · " + a.weeksTop + " at #1" : ""}</span></div>
    ${st.current ? `<div class="tile"><b class="${st.current.r === "w" ? "w" : "l"}">${st.current.n}${st.current.r.toUpperCase()}</b><span>current streak</span></div>` : ""}
    <div class="tile"><b>${st.longestW.length}</b><span>longest win streak</span></div>
  </div>` : `<div class="empty">No games yet.</div>`}
  ${(() => { const rr = rivals().filter(r => r.a === id || r.b === id).sort((x, y) => (y.pin ? 1 : 0) - (x.pin ? 1 : 0) || (x.tier === "major" ? 0 : 1) - (y.tier === "major" ? 0 : 1)); const rv = rr.map(r => r.a === id ? r.b : r.a); const tierOf = o => (rivalOf(id, o) || {}).tier || "minor"; if (!rv.length) return "";
    return `<div class="box"><h2>Rivals</h2><table><tbody>${rv.map(o => { const h = S.h2h(id, o); return `<tr class="link" onclick="location.hash='#/h2h?a=${id}&b=${o}'"><td>${team(o)}${tierOf(o) === "major" ? ' <span class="tag gold">Main</span>' : ""}</td><td class="n ${h.w > h.l ? "w" : h.l > h.w ? "l" : ""}">${h.games.length ? rec(h.w, h.l, h.t) : '<span class="muted small">not played</span>'}</td></tr>`; }).join("")}</tbody></table></div>`; })()}
  ${seasons.length ? `<div class="box"><h2>Seasons</h2><div class="scroll"><table><thead><tr><th>Year</th><th class="n">W-L</th><th class="n">Conf</th><th class="n hide-sm">PF-PA</th><th class="n">Final</th><th class="n">Rating</th><th class="n hide-sm">SOS</th><th>Postseason</th></tr></thead><tbody>
    ${seasons.map(r => `<tr class="link ${r.y === y ? "hl" : ""}" onclick="location.hash='#/team/${id}?y=${r.y}'"><td>${r.y}</td><td class="n">${rec(r.w, r.l, r.tie)}</td><td class="n">${rec(r.cw, r.cl)}</td><td class="n hide-sm">${r.pf}-${r.pa}</td><td class="n rk">${r.finalRank ? "#" + r.finalRank : ""}</td><td class="n">${f1(r.rt)}</td><td class="n hide-sm">${f1(r.sos)}</td><td class="small">${[r.confChamp ? "Conf champs" : "", postShort(r) === "Conf champs" ? "" : postShort(r)].filter(Boolean).join(" · ")}</td></tr>`).join("")}
  </tbody></table></div></div>` : ""}
  ${cur ? `<div class="box"><h2>${y} season</h2>${pollChart(S, id, y)}
    <div class="scroll"><table><thead><tr><th>Season</th><th>Week</th><th></th><th>Opponent</th><th class="n">Result</th><th class="hide-sm"></th></tr></thead><tbody>
    ${cur.games.map(g => { const o = g.a === id ? g.h : g.a; const r = res(g); const or = g.a === id ? g.hr : g.ar; const mr = g.a === id ? g.ar : g.hr;
      return `<tr class="link" onclick="location.hash='#/h2h?a=${id}&b=${o}'"><td class="small">${esc(g.label)}</td><td class="small muted">${g.n ? "vs" : g.h === id ? "vs" : "@"}</td><td>${team(o, { rank: or })}</td><td class="n ${r.r === "W" ? "w" : r.r === "L" ? "l" : ""}">${r.r} ${r.us}-${r.th}</td><td class="small muted hide-sm">${mr ? "you #" + mr : ""}${g.n ? " · neutral" : ""}${isUpset(g) ? ' <span class="tag gold">Upset</span>' : ""}</td></tr>`; }).join("")}
    </tbody></table></div></div>` : ""}
  ${opps.length ? `<div class="box"><h2>Against every opponent</h2><div class="row">${segBtns("loc", [["all", "All"], ["h", "Home"], ["a", "Away"], ["n", "Neutral"]], lf)}${segBtns("type", [["all", "All games"], ["reg", "Regular"], ["post", "Postseason"]], tf)}</div>
    <div class="scroll"><table id="op"><thead><tr><th data-k="name">Opponent</th><th data-k="n" class="n">G</th><th data-k="pct" class="n">W-L</th><th data-k="d" class="n">Pts</th><th data-k="last" class="n hide-sm">Last</th></tr></thead><tbody>
    ${Object.values(oppF).sort((p, q2) => q2.n - p.n || (q2.w - q2.l) - (p.w - p.l)).map(o => `<tr class="link" onclick="location.hash='#/h2h?a=${id}&b=${o.id}'" data-name="${esc(T(o.id).name)}" data-n="${o.n}" data-pct="${(o.w + o.t / 2) / o.n + o.n / 1000}" data-d="${o.pf - o.pa}" data-last="${o.last.y * 1000 + o.last.k}"><td>${team(o.id)}</td><td class="n">${o.n}</td><td class="n ${o.w > o.l ? "w" : o.l > o.w ? "l" : ""}">${rec(o.w, o.l, o.t)}</td><td class="n">${o.pf}-${o.pa}</td><td class="n small muted hide-sm">${o.last.y} ${esc(o.last.label)}</td></tr>`).join("")}
    </tbody></table></div></div>` : ""}
  ${a ? `<div class="box"><h2>Program records</h2><table><tbody>
    ${bw ? `<tr><td>Biggest win</td><td>${gameLine(bw.g, id)}</td></tr>` : ""}${bl ? `<tr><td>Worst loss</td><td>${gameLine(bl.g, id)}</td></tr>` : ""}${most ? `<tr><td>Most points</td><td>${gameLine(most.g, id)}</td></tr>` : ""}
    <tr><td>Longest win streak</td><td>${st.longestW.length} ${streakSpan(st.longestW)}</td></tr><tr><td>Longest losing streak</td><td>${st.longestL.length} ${streakSpan(st.longestL)}</td></tr>
    ${(() => { const b = seasons.slice().sort((p, q2) => q2.pct - p.pct || q2.w - p.w)[0]; return b ? `<tr><td>Best season</td><td>${b.y}: ${rec(b.w, b.l)}${b.finalRank ? " · #" + b.finalRank : ""}</td></tr>` : ""; })()}
  </tbody></table></div>` : ""}`;
};
Pages.team.after = (q, id) => { const fb = $("#favB"); if (fb) fb.addEventListener("click", () => toggleFav(id));
  $("#badgeB").addEventListener("click", () => { App.badgeOpen = App.badgeOpen === id ? null : id; render(true); });
  document.querySelectorAll("[data-bpart]").forEach(el => el.addEventListener("click", async () => { const B = App.db.badges = App.db.badges || {}; const o = B[id] = B[id] || {}; const part = el.dataset.bpart, v = el.dataset.v || null; if (v) o[part] = v; else delete o[part]; if (!Object.keys(o).length) delete B[id]; applyBadges(); App.S = null; await save(); render(true); })); bindParams("#/team/" + id); bindSeg("#/team/" + id); sortable("op"); };
function badgeEditor(t) {
  const o = (App.db.badges || {})[t.id] || {};
  const choices = [...new Set([...(t.pal || []), ...(t.uni || []), "FFFFFF", "111111"])];
  const row = (part, label, cur) => `<div class="bed-row"><span class="small">${label}</span><div class="sw">
    <button class="swc auto ${cur ? "" : "on"}" data-bpart="${part}" title="Automatic">Auto</button>
    ${choices.map(c => `<button class="swc ${cur === c ? "on" : ""}" data-bpart="${part}" data-v="${c}" style="background:#${c}" title="#${c}" aria-label="#${c}"></button>`).join("")}</div></div>`;
  return `<div class="box"><h2>Badge colors</h2><div class="row" style="align-items:flex-start;gap:14px"><div style="width:84px;flex:none">${Badge(t).replace('class="badge"', 'style="width:84px;height:84px"')}</div>
    <div style="flex:1;min-width:0">${row("c1", "Coin", o.c1)}${row("ink", "Letter", o.ink)}${row("ring", "Ring", o.ring)}</div></div>
    <p class="tiny muted">Colors come from this team's palette${(t.uni || []).length ? " and home uniform" : ""}, plus white and black. "Auto" uses the rules from uniforms.xlsx. The coin color also colors the banner above. Saved on this phone, and included in backups.</p></div>`;
}
function gameLine(g, id) { const o = g.a === id ? g.h : g.a; const us = g.a === id ? g.as : g.hs, th = g.a === id ? g.hs : g.as; return `${us}-${th} ${g.h === id || g.n ? "vs" : "@"} ${team(o)} <span class="muted small">${g.y} ${esc(g.label)}</span>`; }
function streakSpan(gs) { if (!gs.length) return ""; const a = gs[0], b = gs[gs.length - 1]; return `<span class="muted small">(${a.y} ${esc(a.label)} – ${b.y} ${esc(b.label)})</span>`; }
function pollChart(S, id, y) {
  const tab = S.levelOf(y, id) === "FCS" ? "minor" : "major";
  const ks = [...new Set([...(S.rankKeys[y] || []), ...S.myKeys(y)])].sort((a, b) => a - b); if (ks.length < 2) return "";
  const gameAt = k => { const r = (S.rankKeys[y] || []).includes(k) ? S.poll(y, k, tab).find(x => x.t === id) : null; return r ? r.r : null; };
  const mineAt = k => { if (!S.myKeys(y).includes(k)) return null; const r = S.myPoll(y, k, tab).find(x => x.t === id); return r && r.r <= 30 ? r.r : null; };
  const pts = ks.map((k, i) => ({ i, k, g: gameAt(k), m: mineAt(k) }));
  if (!pts.some(p => p.g || p.m)) return `<p class="small muted">Not ranked in ${y} by either poll.</p>`;
  const W = 640, H = 180, px = i => 30 + i * (W - 44) / Math.max(1, ks.length - 1), py = r => 12 + (r - 1) * (H - 44) / 29;
  const line = f => { let d = "", on = false; pts.forEach(p => { const r = f(p); if (r) { d += (on ? "L" : "M") + px(p.i).toFixed(1) + "," + py(r).toFixed(1); on = true; } else on = false; }); return d; };
  const t = T(id); const col = "#" + (t.c1 === "FFFFFF" ? t.c2 : t.c1); const lab = k => Core.weekLabel(Core.unkey(k).ph, Core.unkey(k).wk);
  return `<svg viewBox="0 0 ${W} ${H}" style="width:100%;max-width:${W}px;display:block;margin:0 auto 4px" role="img" aria-label="Poll position by week, game's poll and mine">
    ${[1, 10, 20, 30].map(r => `<line x1="30" x2="${W - 14}" y1="${py(r)}" y2="${py(r)}" stroke="#124a94"/><text x="4" y="${py(r) + 3}">#${r}</text>`).join("")}
    <path d="${line(p => p.m)}" fill="none" stroke="#d8c48e" stroke-width="2.5" stroke-dasharray="6 4"/>
    <path d="${line(p => p.g)}" fill="none" stroke="${col}" stroke-width="3"/><path d="${line(p => p.g)}" fill="none" stroke="#fff" stroke-width="1" opacity=".5"/>
    ${pts.filter(p => p.g).map(p => `<circle cx="${px(p.i)}" cy="${py(p.g)}" r="4" fill="#fff"><title>${lab(p.k)}: game #${p.g}</title></circle>`).join("")}
    ${pts.filter(p => p.m).map(p => `<rect x="${px(p.i) - 3}" y="${py(p.m) - 3}" width="6" height="6" fill="#d8c48e"><title>${lab(p.k)}: mine #${p.m}</title></rect>`).join("")}
    ${pts.map(p => `<text x="${px(p.i) - 8}" y="${H - 16}">${Core.weekLabel(Core.unkey(p.k).ph, Core.unkey(p.k).wk, true)}</text>`).filter((_, i) => ks.length <= 12 || i % 2 === 0).join("")}
    <circle cx="36" cy="${H - 4}" r="4" fill="#fff"/><text x="44" y="${H - 1}">Game's poll</text><rect x="133" y="${H - 7}" width="6" height="6" fill="#d8c48e"/><text x="144" y="${H - 1}">My poll</text>
  </svg>`;
}

Pages.rivals = (q) => {
  const S = stats(); const sort = q.get("s") || "even"; const edit = q.get("edit") === "1";
  const list = rivals().map(r => { const h = S.h2h(r.a, r.b); const n = h.games.length; const last = n ? h.games[n - 1] : null; return { ...r, tier: r.tier || "minor", h, n, last, gap: n ? Math.abs(h.w - h.l) / n : null }; });
  const sorters = { even: (x, y) => (x.gap ?? 9) - (y.gap ?? 9) || y.n - x.n, lop: (x, y) => (y.gap ?? -1) - (x.gap ?? -1) || y.n - x.n, played: (x, y) => y.n - x.n, recent: (x, y) => (y.last ? y.last.y * 1000 + y.last.k : 0) - (x.last ? x.last.y * 1000 + x.last.k : 0) };
  list.sort(sorters[sort] || sorters.even);
  const line = r => { const { h } = r; const lead = h.w > h.l ? r.a : h.l > h.w ? r.b : null;
    return `<div class="rl" data-go="#/h2h?a=${r.a}&b=${r.b}"><span class="ta ${lead === r.a ? "win" : ""}">${team(r.a)}</span><b class="num rs">${h.w}-${h.l}${h.t ? "-" + h.t : ""}</b><span class="tb ${lead === r.b ? "win" : ""}">${team(r.b)}</span>
      ${edit ? `<span class="ctl"><button data-pin="${r.a}|${r.b}" class="${r.pin ? "on" : ""}" title="Pin to top">📌</button><button data-tier="${r.a}|${r.b}" class="${r.tier === "major" ? "on" : ""}" title="Main rival">${r.tier === "major" ? "★ Main" : "☆ Main"}</button><button data-rm="${r.a}|${r.b}" title="Remove">✕</button></span>` : ""}</div>`; };
  const sect = (title, rows, id) => rows.length ? `<div class="box" id="${id}"><h2>${title} (${rows.length})</h2>${rows.map(line).join("")}</div>` : "";
  const pinned = list.filter(r => r.pin), major = list.filter(r => !r.pin && r.tier === "major"), minor = list.filter(r => !r.pin && r.tier !== "major");
  const draft = App.rivDraft = App.rivDraft || { a: null, bs: [null], tier: "minor" };
  return `<div class="box"><h2>Add rivalries</h2>${teamDatalist(S)}
    <div class="rv-add"><div class="row"><span class="small muted" style="width:46px">Team</span>${teamField('data-ra="1"', draft.a)}</div>
      ${draft.bs.map((bId, i) => `<div class="row"><span class="small muted" style="width:46px">${i ? "" : "vs"}</span>${teamField(`data-rb="${i}"`, bId)}${i === draft.bs.length - 1 ? `<button class="btn small" id="moreB" title="Add another rival">+</button>` : ""}</div>`).join("")}
      <div class="row">${segBtns2("tier", [["minor", "Rivalry"], ["major", "★ Main rival"]], draft.tier)}<button class="btn small gold" id="addRiv">Add${draft.bs.length > 1 ? " " + draft.bs.length : ""}</button></div></div>
    <p class="tiny muted">Type to search. Tap + to give one team several rivals at once.</p></div>
  ${list.length ? `<div class="box"><h2>Sort</h2><div class="row">${segBtns("s", [["even", "Most even"], ["lop", "Most lopsided"], ["played", "Most played"], ["recent", "Latest"]], sort)}<a class="btn small ${edit ? "gold" : ""}" href="#/rivals?s=${sort}${edit ? "" : "&edit=1"}">${edit ? "Done" : "Edit"}</a></div>${edit ? `<p class="tiny muted">📌 pins a rivalry to the top · ★ Main makes it a main rival (tap again to undo) · ✕ removes it.</p>` : ""}</div>
    ${sect("📌 Pinned", pinned, "rp")}${sect("★ Main rivals", major, "rmj")}${sect("Rivalries", minor, "rmn")}` : `<div class="empty">No rivalries yet. Add some above.</div>`}`;
};
function segBtns2(name, opts, cur) { return `<span class="seg">${opts.map(o => `<button data-seg2="${name}" data-v="${esc(o[0])}" aria-pressed="${String(o[0]) === String(cur)}">${esc(o[1])}</button>`).join("")}</span>`; }
Pages.rivals.after = (q) => { bindSeg("#/rivals"); const d = App.rivDraft;
  const ra = document.querySelector("[data-ra]"); ra.addEventListener("change", () => { d.a = teamFromField(ra.value); ra.classList.toggle("bad", !!ra.value && !d.a); });
  document.querySelectorAll("[data-rb]").forEach(el => el.addEventListener("change", () => { const i = +el.dataset.rb; d.bs[i] = teamFromField(el.value); el.classList.toggle("bad", !!el.value && !d.bs[i]); }));
  document.querySelectorAll("[data-seg2=tier]").forEach(b => b.addEventListener("click", () => { d.tier = b.dataset.v; render(true); }));
  $("#moreB").addEventListener("click", () => { document.querySelectorAll("[data-rb]").forEach(el => { d.bs[+el.dataset.rb] = teamFromField(el.value); }); d.a = teamFromField(ra.value) || d.a; d.bs.push(null); render(true); setTimeout(() => { const f = document.querySelector(`[data-rb="${d.bs.length - 1}"]`); if (f) f.focus(); }, 30); });
  $("#addRiv").addEventListener("click", async () => {
    d.a = teamFromField(ra.value); document.querySelectorAll("[data-rb]").forEach(el => { d.bs[+el.dataset.rb] = teamFromField(el.value); });
    if (!d.a) { toast("Type the first team."); return; } const bs = [...new Set(d.bs.filter(x => x && x !== d.a))]; if (!bs.length) { toast("Type at least one rival."); return; }
    let n = 0; for (const b of bs) if (!isRival(d.a, b)) { await addRival(d.a, b, d.tier); n++; } else await setRival(d.a, b, { tier: d.tier });
    toast(`Added ${n} ${d.tier === "major" ? "main rival" + (n === 1 ? "" : "s") : "rivalr" + (n === 1 ? "y" : "ies")}.`); App.rivDraft = { a: d.a, bs: [null], tier: "minor" }; render(true); });
  const pair = el => el.split("|");
  document.querySelectorAll("[data-pin]").forEach(b => b.addEventListener("click", async e => { e.stopPropagation(); const [x, y] = pair(b.dataset.pin); const r = rivalOf(x, y); await setRival(x, y, { pin: !r.pin }); render(true); }));
  document.querySelectorAll("[data-tier]").forEach(b => b.addEventListener("click", async e => { e.stopPropagation(); const [x, y] = pair(b.dataset.tier); const r = rivalOf(x, y); await setRival(x, y, { tier: r.tier === "major" ? "minor" : "major" }); render(true); }));
  document.querySelectorAll("[data-rm]").forEach(b => b.addEventListener("click", async e => { e.stopPropagation(); const [x, y] = pair(b.dataset.rm); if (!confirm(`Remove ${T(x).name} vs ${T(y).name}?`)) return; await removeRival(x, y); render(true); }));
  document.querySelectorAll(".rl[data-go]").forEach(c => c.addEventListener("click", e => { if (e.target.closest("a,button")) return; location.hash = c.dataset.go; })); };

Pages.h2h = (q) => {
  const S = stats(); const fv = favIds(); const ids = Object.values(App.teams).filter(t => t.active || S.at[t.id]).sort((x, y) => (fv.includes(y.id) - fv.includes(x.id)) || x.name.localeCompare(y.name));
  const a = q.get("a") || "", b = q.get("b") || "";
  const opts = [["", "Pick a team"], ...ids.map(t => [t.id, (fv.includes(t.id) ? "★ " : "") + t.name + " (" + t.code + ")"])];
  let body = "";
  if (a && b) {
    const r = S.h2h(a, b); const A = S.at[a] || {}, B = S.at[b] || {};
    const common = (() => { const oa = Object.fromEntries(S.opponents(a).map(o => [o.id, o])), ob = Object.fromEntries(S.opponents(b).map(o => [o.id, o])); return Object.keys(oa).filter(k => ob[k] && k !== a && k !== b).map(k => ({ id: k, a: oa[k], b: ob[k] })); })();
    const row = (lab, x, y, better) => `<tr><td class="n">${x}</td><td class="muted small" style="text-align:center">${lab}</td><td>${y}</td></tr>`;
    body = `<div class="box"><h2>Series</h2><div class="row" style="justify-content:center;gap:24px"><div style="text-align:center">${team(a)}<div class="big" style="font:28px var(--px)">${r.w}</div></div><div class="muted">${r.t ? r.t + " ties" : "vs"}</div><div style="text-align:center">${team(b)}<div style="font:28px var(--px)">${r.l}</div></div></div>
      <p class="small muted" style="text-align:center">Points: ${r.pf}-${r.pa} over ${r.games.length} meeting${r.games.length === 1 ? "" : "s"}</p>
      ${r.games.length ? (() => {
        const G2 = r.games; const won = id => G2.filter(g => g.w === id); const both = G2.filter(g => g.ar && g.hr).length, oneR = G2.filter(g => (g.ar || g.hr) && !(g.ar && g.hr)).length;
        const ups = id => G2.filter(g => g.w === id && isUpset(g)).length; const post = G2.filter(g => g.post).length;
        const marg = id => { const m = won(id).map(g => Math.abs(g.as - g.hs)); return m.length ? Math.max(...m) : null; };
        const streak = id => { let best = 0, cur = 0; G2.forEach(g => { if (g.w === id) { cur++; best = Math.max(best, cur); } else cur = 0; }); return best; };
        const avgM = (G2.reduce((s2, g) => s2 + Math.abs(g.as - g.hs), 0) / G2.length).toFixed(1);
        const close = G2.filter(g => Math.abs(g.as - g.hs) <= 7).length;
        const where = id => { const hm = G2.filter(g => !g.n && g.h === id), aw = G2.filter(g => !g.n && g.a === id), nu = G2.filter(g => g.n); const r2 = l => rec(l.filter(g => g.w === id).length, l.filter(g => g.w && g.w !== id).length); return `${r2(hm)} home · ${r2(aw)} away${nu.length ? " · " + r2(nu) + " neutral" : ""}`; };
        const two = (lab, x, y) => `<tr><td class="n">${x}</td><td class="muted small" style="text-align:center">${lab}</td><td>${y}</td></tr>`;
        return `<div class="tiles" style="margin:8px 0">
          <div class="tile"><b>${G2.length}</b><span>meetings</span></div><div class="tile"><b>${both}</b><span>both ranked${oneR ? ` · ${oneR} one ranked` : ""}</span></div>
          <div class="tile"><b>${post}</b><span>postseason</span></div><div class="tile"><b>${avgM}</b><span>avg margin · ${close} within 7</span></div></div>
          <table class="small"><thead><tr><th class="n">${esc(T(a).code)}</th><th></th><th>${esc(T(b).code)}</th></tr></thead><tbody>
          ${two("Upsets", ups(a), ups(b))}${two("Biggest win", marg(a) ?? "—", marg(b) ?? "—")}${two("Longest streak", streak(a), streak(b))}
          ${two("Postseason wins", G2.filter(g => g.post && g.w === a).length, G2.filter(g => g.post && g.w === b).length)}</tbody></table>
          <p class="tiny muted" style="text-align:center">${esc(T(a).code)}: ${where(a)}</p>`; })() : ""}
      <div class="row" style="justify-content:center;margin:6px 0">${isRival(a, b) ? `${segBtns2("rtier", [["minor", "Rivalry"], ["major", "★ Main rival"]], (rivalOf(a, b).tier || "minor"))}<button class="btn small" id="rivB">Remove</button>` : `<button class="btn small" id="rivB">☆ Mark as rivalry</button>`}</div>
      ${r.games.length ? `<details class="meets" ${r.games.length <= 5 ? "open" : ""}><summary>Previous meetings (${r.games.length})</summary>${r.games.slice().reverse().map(g => meetRow(g, a)).join("")}</details>` : `<div class="empty">They haven't played yet.</div>`}</div>
      <div class="box"><h2>Side by side</h2><table><tbody>
      ${row("All-time", rec(A.w || 0, A.l || 0), rec(B.w || 0, B.l || 0))}${row("Win %", pct(A.pct), pct(B.pct))}${row("Points per game", A.w + A.l ? ((A.pf / (A.w + A.l + A.tie)).toFixed(1)) : "—", B.w + B.l ? ((B.pf / (B.w + B.l + B.tie)).toFixed(1)) : "—")}
      ${row("Allowed per game", A.w + A.l ? ((A.pa / (A.w + A.l + A.tie)).toFixed(1)) : "—", B.w + B.l ? ((B.pa / (B.w + B.l + B.tie)).toFixed(1)) : "—")}${row("National titles", A.champs || 0, B.champs || 0)}${row("Conference titles", A.confTitles || 0, B.confTitles || 0)}${row("Bowl record", rec(A.bowlW || 0, A.bowlL || 0), rec(B.bowlW || 0, B.bowlL || 0))}${row("Playoff record", rec(A.poW || 0, A.poL || 0), rec(B.poW || 0, B.poL || 0))}${row("Weeks ranked", A.weeksRanked || 0, B.weeksRanked || 0)}${row("Weeks at #1", A.weeksTop || 0, B.weeksTop || 0)}
      </tbody></table></div>
      ${common.length ? `<div class="box"><h2>Common opponents</h2><table class="cotab"><thead><tr><th class="n">${team(a, { code: true })}</th><th class="c">Opponent</th><th>${team(b, { code: true })}</th></tr></thead><tbody>
        ${common.sort((x, y) => (y.a.n + y.b.n) - (x.a.n + x.b.n)).map(c => `<tr class="link" onclick="location.hash='#/team/${c.id}'"><td class="n">${rec(c.a.w, c.a.l, c.a.t)}</td><td class="c">${team(c.id)}</td><td>${rec(c.b.w, c.b.l, c.b.t)}</td></tr>`).join("")}</tbody></table></div>` : ""}`;
  } else if (a) {
    const S2 = S.opponents(a).sort((x, y) => y.n - x.n);
    const mine = rivals().filter(r => r.a === a || r.b === a).map(r => r.a === a ? r.b : r.a);
    body = (mine.length ? `<div class="box"><h2>Your rivalries</h2><table><tbody>${mine.map(o => { const h = S.h2h(a, o); return `<tr class="link" onclick="location.hash='#/h2h?a=${a}&b=${o}'"><td>${team(o)}</td><td class="n">${h.games.length} games</td><td class="n">${rec(h.w, h.l, h.t)}</td></tr>`; }).join("")}</tbody></table></div>` : "") + `<div class="box"><h2>Most played</h2><p class="small muted">Pick a second team, or tap an opponent.</p><table><tbody>${S2.slice(0, 20).map(o => `<tr class="link" onclick="location.hash='#/h2h?a=${a}&b=${o.id}'"><td>${team(o.id)}</td><td class="n">${o.n} games</td><td class="n">${rec(o.w, o.l, o.t)}</td></tr>`).join("")}</tbody></table></div>`;
  }
  return `<div class="box"><h2>Compare</h2><div class="row">${sel("a", opts, a)}<span class="muted">vs</span>${sel("b", opts, b)}</div></div>${body}`;
};
Pages.h2h.after = (q) => { bindParams("#/h2h"); const a = q.get("a"), b = q.get("b"); const rb = $("#rivB"); if (rb) rb.addEventListener("click", async () => { if (isRival(a, b)) await removeRival(a, b); else await addRival(a, b); render(true); }); document.querySelectorAll("[data-seg2=rtier]").forEach(x => x.addEventListener("click", async () => { await setRival(a, b, { tier: x.dataset.v }); render(true); })); };

Pages.polls = (q) => {
  const S = stats(); const ys = [...new Set([...Object.keys(S.rankKeys).map(Number), ...S.years.filter(y => S.myKeys(y).length)])].sort((a, b) => b - a);
  if (!ys.length) return `<div class="empty">No polls yet. The game's poll comes from the Ranking pages; mine starts after week ${4}.</div>`;
  const y = +(q.get("y") || ys[0]); const view = q.get("v") || "game"; const tab = q.get("tab") || "major";
  const gk = S.rankKeys[y] || [], mk = S.myKeys(y);
  const ks = view === "game" ? gk : view === "mine" ? mk : mk.filter(k => gk.some(x => x <= k));
  const k = ks.includes(+q.get("k")) ? +q.get("k") : ks[ks.length - 1];
  const head = `<div class="row">${sel("y", ys.map(x => [x, x]), y)}${ks.length ? sel("k", ks.map(x => { const u = Core.unkey(x); return [x, Core.weekLabel(u.ph, u.wk)]; }), k) : ""}${segBtns("tab", [["major", "Major"], ["minor", "Minor"]], tab)}</div>
    <div class="row" style="margin-top:8px">${segBtns("v", [["game", "Game's poll"], ["mine", "My poll"], ["cmp", "Compare"]], view)}</div>`;
  const about = `<p class="tiny muted">My poll starts after week 4. It blends strength of record (65%: results against what a #25 team would expect versus the same opponents) with rating (35%: schedule-adjusted margin, capped at 24). FBS teams are Major, FCS teams are Minor.</p>`;
  if (!ks.length) return `<div class="box"><h2>Polls</h2>${head}<div class="empty">${view === "game" ? "No Ranking pages imported for " + y + "." : "My poll starts after week 4."}</div>${about}</div>`;
  if (view === "game" || view === "mine") {
    const rows = (view === "game" ? S.poll(y, k, tab) : S.myPoll(y, k, tab)).slice(0, 30);
    const prevK = ks[ks.indexOf(k) - 1];
    const other = view === "game" ? (id => S.myPoll(y, k, tab).find(x => x.t === id)) : (id => S.poll(y, gk.filter(x => x <= k).pop(), tab).find(x => x.t === id));
    const prevOf = id => { if (prevK == null) return null; const r = (view === "game" ? S.poll(y, prevK, tab) : S.myPoll(y, prevK, tab)).find(x => x.t === id); return r ? r.r : null; };
    const tops = {}; ks.forEach(k2 => { const r = (view === "game" ? S.poll(y, k2, tab) : S.myPoll(y, k2, tab))[0]; if (r) tops[r.t] = (tops[r.t] || 0) + 1; });
    return `<div class="box"><h2>${view === "game" ? "Game's poll" : "My poll"}</h2>${head}
      <table id="pt"><thead><tr><th class="n">#</th><th>Team</th><th class="n">W-L</th><th class="n"></th><th class="n">${view === "game" ? "Mine" : "Game"}</th></tr></thead><tbody>${rows.map(r => { const pv = view === "game" ? r.p : prevOf(r.t); const mv = pv ? pv - r.r : null; const o = other(r.t);
        return `<tr><td class="n rk">${r.r}</td><td>${team(r.t)}</td><td class="n">${rec(r.w, r.l)}</td><td class="n small ${mv > 0 ? "up" : mv < 0 ? "down" : "muted"}">${mv == null ? "" : mv > 0 ? "▲" + mv : mv < 0 ? "▼" + (-mv) : "–"}</td><td class="n small ${o && Math.abs(o.r - r.r) >= 8 ? "l" : "muted"}">${o && o.r <= 30 ? "#" + o.r : view === "game" ? (o ? "#" + o.r : "—") : "NR"}</td></tr>`; }).join("")}</tbody></table>${about}</div>
      <div class="box"><h2>Weeks at #1 in ${y}</h2><table><tbody>${Object.entries(tops).sort((a, b) => b[1] - a[1]).map(([t, n]) => `<tr><td>${team(t)}</td><td class="n">${n}</td></tr>`).join("")}</tbody></table></div>`;
  }
  // Compare
  const gpk = gk.filter(x => x <= k).pop(); const G30 = S.poll(y, gpk, tab).slice(0, 30); const mine = S.myPoll(y, k, tab); const M30 = mine.slice(0, 30);
  const myR = id => { const r = mine.find(x => x.t === id); return r ? r.r : null; };
  const ids = [...new Set([...G30.map(r => r.t), ...M30.map(r => r.t)])];
  const rows = ids.map(id => { const g = G30.find(r => r.t === id), m = myR(id); const rr = g || mine.find(x => x.t === id) || {}; return { id, g: g ? g.r : null, m, w: rr.w, l: rr.l }; });
  rows.sort((a, b) => Math.min(a.g || 99, a.m || 99) - Math.min(b.g || 99, b.m || 99) || (a.g || 99) - (b.g || 99));
  const gap = r => (r.g || 31) - (Math.min(r.m || 31, 31));
  const weLike = rows.filter(r => gap(r) >= 5).sort((a, b) => gap(b) - gap(a)).slice(0, 5), theyLike = rows.filter(r => gap(r) <= -5).sort((a, b) => gap(a) - gap(b)).slice(0, 5);
  // Agreement over the season: shared teams in each week's top 10, and same #1.
  const agree = mk.map(k2 => { const g2 = gk.filter(x => x <= k2).pop(); if (g2 == null) return null; const a = S.poll(y, g2, tab).slice(0, 10).map(r => r.t), b = S.myPoll(y, k2, tab).slice(0, 10).map(r => r.t); return { k: k2, n: a.filter(t => b.includes(t)).length, one: a[0] && a[0] === b[0] }; }).filter(Boolean);
  const cur = agree.find(x => x.k === k);
  return `<div class="box"><h2>Compare polls</h2>${head}
    <div class="tiles" style="margin-top:10px">
      <div class="tile"><b>${cur ? cur.n + "/10" : "—"}</b><span>top 10 in common this week</span></div>
      <div class="tile"><b>${agree.length ? (agree.reduce((a, x) => a + x.n, 0) / agree.length).toFixed(1) + "/10" : "—"}</b><span>average this season</span></div>
      <div class="tile"><b>${agree.filter(x => x.one).length}/${agree.length}</b><span>weeks with the same #1</span></div>
    </div>
    <div class="scroll" style="margin-top:10px"><table id="cmp"><thead><tr><th>Team</th><th class="n">W-L</th><th class="n">Game</th><th class="n">Mine</th><th class="n">Gap</th></tr></thead><tbody>
    ${rows.map(r => { const d = gap(r); return `<tr><td>${team(r.id)}</td><td class="n">${r.w != null ? rec(r.w, r.l) : ""}</td><td class="n rk">${r.g ? "#" + r.g : "NR"}</td><td class="n rk">${r.m && r.m <= 30 ? "#" + r.m : "NR"}</td><td class="n small ${Math.abs(d) >= 8 ? (d > 0 ? "w" : "l") : "muted"}">${d === 0 ? "=" : (d > 0 ? "▲" : "▼") + Math.abs(d) + (r.g && r.m && r.m <= 30 ? "" : "+")}</td></tr>`; }).join("")}
    </tbody></table></div><p class="tiny muted">Gap: ▲ means I rank the team higher than the game does; "+" means one poll doesn't rank them in its top 30.</p></div>
  <div class="grid g2">
    <div class="box"><h2>I like more</h2>${weLike.length ? `<table><tbody>${weLike.map(r => `<tr><td>${team(r.id)}</td><td class="n small">game ${r.g ? "#" + r.g : "NR"} · mine #${r.m}</td></tr>`).join("")}</tbody></table>` : `<div class="empty">No big gaps.</div>`}</div>
    <div class="box"><h2>The game likes more</h2>${theyLike.length ? `<table><tbody>${theyLike.map(r => `<tr><td>${team(r.id)}</td><td class="n small">game #${r.g} · mine ${r.m ? "#" + r.m : "NR"}</td></tr>`).join("")}</tbody></table>` : `<div class="empty">No big gaps.</div>`}</div>
  </div>`;
};
Pages.polls.after = () => { bindParams("#/polls"); bindSeg("#/polls"); };

Pages.post = (q) => {
  const S = stats(); if (!S.games.length) return noData();
  const yrs = [...new Set([...S.games.filter(g => g.post).map(g => g.y), ...S.years])].sort((a, b) => b - a);
  const y = +(q.get("y") || yrs[0]); const gs = S.games.filter(g => g.y === y && g.post);
  let view = q.get("v"); if (!view) { try { view = localStorage.getItem("postView") || "list"; } catch (e) { view = "list"; } }
  const blv = q.get("lv") || "FBS";
  const conf = gs.filter(g => g.t === "conf"); const bowls = gs.filter(g => g.t === "bowl"); const special = gs.filter(g => g.t === "special");
  const po = lv => gs.filter(g => g.t === "po" && (g.lv || S.levelOf(y, g.a)) === lv);
  const rounds = lv => { const by = {}; po(lv).forEach(g => (by[g.round || "Playoff"] = by[g.round || "Playoff"] || []).push(g)); return Object.entries(by).sort((a, b) => (a[1][0].ri || 0) - (b[1][0].ri || 0)); };
  const champ = lv => S.champs[y] && S.champs[y][lv];
  const BR = { FBS: S.bracket(y, "FBS"), FCS: S.bracket(y, "FCS") };
  const afterLbl = t => t && t.after != null ? Core.weekLabel(Core.unkey(t.after).ph, Core.unkey(t.after).wk) : "";
  const head = `<div class="box"><h2>Postseason</h2><div class="row">${sel("y", yrs.map(x => [x, x]), y)}${segBtns("v", [["list", "List"], ["bracket", "Bracket"]], view)}${view === "bracket" ? segBtns("lv", [["FBS", "FBS"], ["FCS", "FCS"]], blv) : ""}</div>
    <div class="tiles" style="margin-top:10px">${["FBS", "FCS"].map(lv => `<div class="tile"><span>${lv} champion</span><b style="font-size:15px">${champ(lv) ? team(champ(lv).t) : "—"}</b></div>`).join("")}</div></div>`;
  const slotLine = (n, i, t) => { const sl = n.slots[i]; const won = n.winner && n.winner === sl.id; const seed = t.mode === "projected" && sl.id ? t.seeds[sl.id] : null;
    return `<div class="bk-t ${won ? "win" : n.winner ? "lose" : ""}">${sl.id ? `<span class="lt"><span class="rk rkslot sm">${seed ? "#" + seed : ""}</span>${team(sl.id, { code: true })}</span>` : `<span class="muted small">${n.children.length && !sl.id ? (t.mode === "projected" && n.children.length === 1 ? "Winner" : "TBD") : "TBD"}</span>`}<span class="num">${sl.score ?? ""}</span></div>`; };
  const nodeCard = (n, t) => `<div class="bk-m ${n.game ? "done" : n.slots.every(x => x.id) ? "next" : ""}">${n.label ? `<div class="bk-l">${esc(n.label)}</div>` : ""}${slotLine(n, 0, t)}${slotLine(n, 1, t)}${!n.game && n.slots.every(x => x.id) ? `<div class="bk-s">${t.mode === "projected" ? "Projected" : "Up next"}</div>` : ""}</div>`;
  const bracketHtml = (t, lv) => {
    if (!t) return `<div class="empty">${lv === "FCS" ? "No FCS bracket yet. A projection needs the Minor ranking pages (top 24)." : "No bracket yet. A projection needs this season's ranking pages."}</div>`;
    const H = Math.max(...t.rounds.map(r => r.nodes.length)) * 92;
    return `${t.mode === "projected" ? `<p class="small muted">Projected from the game's poll after ${esc(afterLbl(t))}: the top ${lv === "FCS" ? 24 : 12}, with the top ${lv === "FCS" ? 8 : 4} getting byes. The real field can differ (conference champions get automatic spots).</p>` : ""}
      <div class="scroll"><div class="bk">${t.rounds.map(r => `<div class="bk-col"><div class="bk-h">${esc(r.name)}</div><div class="bk-list" style="height:${H}px">${r.nodes.map(n => nodeCard(n, t)).join("")}</div></div>`).join("")}
      <div class="bk-col"><div class="bk-h">Champion</div><div class="bk-list" style="height:${H}px"><div class="bk-m champ">${t.champion ? team(t.champion) : `<span class="muted small">TBD</span>`}</div></div></div></div></div>`;
  };
  if (view === "bracket") return head + `<div class="box"><h2>${blv} ${BR[blv] && BR[blv].mode === "projected" ? "projected bracket" : "playoff"}</h2>${bracketHtml(BR[blv], blv)}</div>` + champsBox(S);
  // List view: what's next (matchups decided but not played), or the projection before the postseason starts.
  const upNext = ["FBS", "FCS"].map(lv => { const t = BR[lv]; if (!t || t.mode !== "actual" || !t.upNext.length) return ""; return `<h3>${lv}</h3><div class="games">${t.upNext.map(n => `<div class="game"><div class="ln"><span>${team(n.slots[0].id)}</span><span class="muted small">vs</span></div><div class="ln"><span>${team(n.slots[1].id)}</span><span></span></div><div class="meta">${esc(n.round)}${n.label ? " · " + esc(n.label) : ""}</div></div>`).join("")}</div>`; }).join("");
  const proj = ["FBS", "FCS"].map(lv => { const t = BR[lv]; if (!t || t.mode !== "projected") return ""; const r1 = t.rounds[0].nodes.slice().sort((a, b) => t.seeds[a.slots[0].id] - t.seeds[b.slots[0].id]), byes = (t.rounds[1] ? t.rounds[1].nodes.map(n => n.slots[0].id).filter(Boolean) : []).sort((a, b) => t.seeds[a] - t.seeds[b]);
    return `<h3>${lv} (after ${esc(afterLbl(t))})</h3><p class="small"><b>Byes:</b> ${byes.map(id => `<span class="rk">#${t.seeds[id]}</span> ${team(id)}`).join(" · ")}</p><div class="games">${r1.map(n => `<div class="game"><div class="ln"><span class="lt"><span class="rk rkslot">#${t.seeds[n.slots[0].id]}</span>${team(n.slots[0].id)}</span><span class="muted small">home</span></div><div class="ln"><span class="lt"><span class="rk rkslot">#${t.seeds[n.slots[1].id]}</span>${team(n.slots[1].id)}</span><span></span></div><div class="meta">First round (projected)</div></div>`).join("")}</div>`; }).join("");
  return head + (upNext ? `<div class="box"><h2>Up next</h2>${upNext}</div>` : "") + (proj ? `<div class="box"><h2>Projected playoff</h2><p class="small muted">From the game's latest poll: the top ${12} FBS and top 24 FCS teams, top seeds on a bye. The real field can differ (conference champions get automatic spots).</p>${proj}</div>` : "") + `
  ${["FBS", "FCS"].map(lv => po(lv).length ? `<div class="box"><h2>${lv} playoff</h2>${rounds(lv).map(([r, list]) => `<h3>${esc(r)}</h3><div class="games">${list.map(g => gameCard(g)).join("")}</div>`).join("")}</div>` : "").join("")}
  ${conf.length ? `<div class="box"><h2>Conference championships</h2><div class="games">${conf.map(g => gameCard(g)).join("")}</div></div>` : ""}
  ${special.length ? `<div class="box"><h2>Special games</h2><div class="games">${special.map(g => gameCard(g)).join("")}</div></div>` : ""}
  ${bowls.length ? `<div class="box"><h2>Bowls</h2><div class="games">${bowls.map(g => gameCard(g)).join("")}</div></div>` : ""}
  ${!gs.length && !proj ? `<div class="empty">No postseason games for ${y} yet.</div>` : ""}
  ${champsBox(S)}`;
};
Pages.post.after = (q) => { bindParams("#/post"); bindSeg("#/post"); const v = q.get("v"); if (v) { try { localStorage.setItem("postView", v); } catch (e) {} } };

// ---------- Scorigami: every final score ever, winning score across, losing score down ----------
Pages.scorigami = (q) => {
  const S = stats(); if (!S.games.length) return noData();
  const lv = q.get("lv") || "All", yv = q.get("y") || "all"; const Y = yv === "all" ? null : +yv;
  const inLv = (y, id) => lv === "All" || S.levelOf(y, id) === lv;
  const all = S.games.filter(g => lv === "All" || (inLv(g.y, g.a) && inLv(g.y, g.h))).slice().sort((a, b) => a.y - b.y || a.k - b.k);
  const cell = {}; const first = {}; // "W-L" -> games; first game ever with that score (across all seasons)
  for (const g of all) { const w = Math.max(g.as, g.hs), l = Math.min(g.as, g.hs), k = w + "-" + l; if (!first[k]) first[k] = g; if (!Y || g.y === Y) (cell[k] = cell[k] || []).push(g); }
  const maxW = Math.max(14, ...all.map(g => Math.max(g.as, g.hs))), maxL = Math.max(7, ...all.map(g => Math.min(g.as, g.hs)));
  const maxN = Math.max(1, ...Object.values(cell).map(v => v.length));
  const news = Object.entries(first).filter(([k, g]) => !Y || g.y === Y).map(([k, g]) => ({ k, g })).sort((a, b) => b.g.y - a.g.y || b.g.k - a.g.k);
  const picked = q.get("s"); const seasonsNew = {}; Object.values(first).forEach(g => seasonsNew[g.y] = (seasonsNew[g.y] || 0) + 1);
  const impossible = (w, l) => w === 1 || l === 1; // a team can score 0, 2, 3... but not 1
  let grid = `<div class="sg" style="grid-template-columns:22px repeat(${maxW + 1},14px)"><div class="sgc h"></div>${Array.from({ length: maxW + 1 }, (_, w) => `<div class="sgc h">${w % 5 === 0 ? w : ""}</div>`).join("")}`;
  for (let l = 0; l <= maxL; l++) {
    grid += `<div class="sgc h r">${l % 5 === 0 ? l : ""}</div>`;
    for (let w = 0; w <= maxW; w++) {
      if (l > w) { grid += `<div class="sgc x"></div>`; continue; }
      const k = w + "-" + l, n = (cell[k] || []).length;
      if (!n) { grid += `<div class="sgc ${impossible(w, l) ? "imp" : "e"}${picked === k ? " sel" : ""}" ${impossible(w, l) ? "" : `data-s="${k}"`}></div>`; continue; }
      const a = 0.25 + 0.75 * Math.log(1 + n) / Math.log(1 + maxN); const isNew = Y && first[k].y === Y;
      grid += `<div class="sgc f${isNew ? " nw" : ""}${picked === k ? " sel" : ""}" data-s="${k}" style="--a:${a.toFixed(2)}" title="${k}: ${n}"></div>`;
    }
  }
  grid += `</div>`;
  const pick = picked && cell[picked] ? cell[picked] : picked ? [] : null;
  const gl = g => `${team(g.w || g.a)} ${Math.max(g.as, g.hs)}-${Math.min(g.as, g.hs)} ${team(g.l || g.h)} <span class="muted small">${g.y} ${esc(g.label)}</span>`;
  return `<div class="box"><h2>Scorigami</h2><div class="row">${sel("y", [["all", "All seasons"], ...S.years.slice().reverse().map(x => [x, x])], yv)}${segBtns("lv", [["All", "All"], ["FBS", "FBS"], ["FCS", "FCS"]], lv)}</div>
    <div class="tiles" style="margin-top:10px"><div class="tile"><b>${Object.keys(cell).length}</b><span>different final scores${Y ? " in " + Y : ""}</span></div><div class="tile"><b>${news.length}</b><span>${Y ? "new scorigamis in " + Y : "scorigamis (firsts)"}</span></div><div class="tile"><b>${Object.values(cell).reduce((a, v) => a + v.length, 0)}</b><span>games</span></div></div></div>
  <div class="box"><h2>Final scores</h2><p class="tiny muted">Winning score across, losing score down. Darker = more common${Y ? "; gold outline = first time ever, in " + Y : ""}. Gray = impossible. Tap a square.</p>
    <div class="tiny muted" style="margin:4px 0 2px 24px">Winning score →</div><div style="display:flex"><div class="tiny muted" style="writing-mode:vertical-rl;transform:rotate(180deg);margin-right:2px">Losing score →</div><div class="scroll sgwrap" style="flex:1;min-width:0">${grid}</div></div>
    ${pick ? `<div id="sgpick"><h3>${esc(picked)}: ${pick.length ? pick.length + " game" + (pick.length > 1 ? "s" : "") : "never happened"}${pick.length && first[picked] ? "" : ""}</h3>${pick.length ? `<table><tbody>${pick.slice().reverse().map(g => `<tr><td>${gl(g)}${first[picked] === g ? ' <span class="upset">first</span>' : ""}</td></tr>`).join("")}</tbody></table>` : `<p class="small muted">No game has ended ${esc(picked)}${Y ? " in " + Y : ""} yet.</p>`}</div>` : ""}</div>
  <div class="box"><h2>${Y ? "Scorigamis in " + Y : "Latest scorigamis"}</h2>${news.length ? `<table><tbody>${news.slice(0, Y ? 100 : 25).map(x => `<tr class="link" data-s="${x.k}"><td class="n rk">${x.k}</td><td>${gl(x.g)}</td></tr>`).join("")}</tbody></table>` : `<div class="empty">None.</div>`}
    ${Y ? "" : `<p class="tiny muted">New scores per season: ${Object.entries(seasonsNew).sort((a, b) => b[0] - a[0]).map(([y, n]) => `${y}: ${n}`).join(" · ")}</p>`}</div>`;
};
Pages.scorigami.after = (q) => { bindParams("#/scorigami"); bindSeg("#/scorigami");
  document.querySelectorAll("[data-s]").forEach(c => c.addEventListener("click", () => { const p = new URLSearchParams(location.hash.split("?")[1] || ""); p.set("s", c.dataset.s); history.replaceState(null, "", "#/scorigami?" + p); render(true); const pk = $("#sgpick"); if (pk) pk.scrollIntoView({ block: "nearest" }); }));
  const sel2 = document.querySelector(".sgc.sel"), wr = document.querySelector(".sgwrap"); if (sel2 && wr) wr.scrollLeft = Math.max(0, sel2.offsetLeft - wr.clientWidth / 2); };

// ---------- Stats (replaces Records): Leaders · Games · Teams · Conferences · Seasons ----------
Pages.records = (q) => { location.replace("#/stats" + (q.toString() ? "?" + q.toString() : "")); return ""; };
Pages.stats = (q) => {
  const S = stats(); if (!S.games.length) return noData();
  const tab = q.get("t") || "lead", lv = q.get("lv") || "All", yv = q.get("y") || "all";
  const Y = yv === "all" ? null : +yv;
  const inLv = (y, id) => lv === "All" || S.levelOf(y, id) === lv;
  const G = S.games.filter(g => (!Y || g.y === Y) && (lv === "All" || (inLv(g.y, g.a) && inLv(g.y, g.h))));
  const seasons = Object.values(S.ts).filter(r => (!Y || r.y === Y) && (lv === "All" || r.level === lv));
  const top = (arr, f, n) => arr.slice().sort(f).slice(0, n || 10);
  const gl = g => `${team(g.w || g.a)} ${Math.max(g.as, g.hs)}-${Math.min(g.as, g.hs)} ${team(g.l || g.h)} <span class="muted small">${g.y} ${esc(g.label)}</span>`;
  const list = (title, rows, note) => `<div class="box"><h2>${title}</h2>${note ? `<p class="tiny muted">${note}</p>` : ""}${rows.length ? `<table><tbody>${rows.join("")}</tbody></table>` : `<div class="empty">—</div>`}</div>`;
  const gp = r => Math.max(1, r.w + r.l + (r.tie || 0));
  const tabs = segBtns("t", [["lead", "Leaders"], ["games", "Games"], ["teams", "Teams"], ["conf", "Conferences"], ["years", "Seasons"]], tab);
  const filters = `<div class="row" style="margin-top:8px">${sel("y", [["all", "All seasons"], ...S.years.slice().reverse().map(x => [x, x])], yv)}${segBtns("lv", [["All", "All"], ["FBS", "FBS"], ["FCS", "FCS"]], lv)}</div>`;
  const head = `<div class="box"><h2>Stats</h2><div class="scroll">${tabs}</div>${tab === "years" ? "" : filters}</div>`;
  let body = "";

  if (tab === "lead") {
    const progs = Y ? seasons.map(r => ({ ...r, champs: r.champ ? 1 : 0, confTitles: r.confChamp ? 1 : 0 })) : Object.values(S.at).filter(a => lv === "All" || T(a.id).level === lv);
    const allStreaks = Object.values(App.teams).map(t => ({ t, s: S.streaks(t.id) })).filter(x => S.at[x.t.id] && (lv === "All" || x.t.level === lv));
    const yr = r => `<td class="muted small">${r.y}</td>`;
    body = `<div class="grid g2">
    ${list("Best seasons", top(seasons.filter(r => r.w + r.l >= 8), (a, b) => b.pct - a.pct || b.w - a.w || (b.rt || 0) - (a.rt || 0)).map(r => `<tr>${yr(r)}<td>${team(r.id)}</td><td class="n">${rec(r.w, r.l)}</td><td class="small">${postShort(r)}</td></tr>`))}
    ${list("Highest ratings", top(seasons.filter(r => r.rt != null), (a, b) => b.rt - a.rt).map(r => `<tr>${yr(r)}<td>${team(r.id)}</td><td class="n">${f1(r.rt)}</td><td class="n">${rec(r.w, r.l)}</td></tr>`), "Schedule-adjusted margin per game.")}
    ${list("Toughest schedules", top(seasons.filter(r => r.sos != null && r.w + r.l >= 8), (a, b) => b.sos - a.sos).map(r => `<tr>${yr(r)}<td>${team(r.id)}</td><td class="n">${f1(r.sos)}</td><td class="n">${rec(r.w, r.l)}</td></tr>`), "Average rating of opponents.")}
    ${list("Best offenses", top(seasons.filter(r => r.w + r.l >= 8), (a, b) => b.pf / gp(b) - a.pf / gp(a)).map(r => `<tr>${yr(r)}<td>${team(r.id)}</td><td class="n">${(r.pf / gp(r)).toFixed(1)}</td><td class="n small muted">${r.pf} pts</td></tr>`), "Points per game, one season.")}
    ${list("Best defenses", top(seasons.filter(r => r.w + r.l >= 8), (a, b) => a.pa / gp(a) - b.pa / gp(b)).map(r => `<tr>${yr(r)}<td>${team(r.id)}</td><td class="n">${(r.pa / gp(r)).toFixed(1)}</td><td class="n small muted">${r.pa} allowed</td></tr>`), "Points allowed per game, one season.")}
    ${list("Best point differential", top(seasons, (a, b) => (b.pf - b.pa) - (a.pf - a.pa)).map(r => `<tr>${yr(r)}<td>${team(r.id)}</td><td class="n">${sgn(r.pf - r.pa)}</td><td class="n">${rec(r.w, r.l)}</td></tr>`))}
    ${Y ? "" : list("Best all-time win %", top(progs.filter(a => a.w + a.l >= 10), (a, b) => b.pct - a.pct).map(a => `<tr><td>${team(a.id)}</td><td class="n">${rec(a.w, a.l)}</td><td class="n">${pct(a.pct)}</td></tr>`))}
    ${Y ? "" : list("Most wins", top(progs, (a, b) => b.w - a.w).map(a => `<tr><td>${team(a.id)}</td><td class="n">${a.w}</td><td class="n small muted">${rec(a.w, a.l)}</td></tr>`))}
    ${Y ? "" : list("Most national titles", top(progs.filter(a => a.champs), (a, b) => b.champs - a.champs).map(a => `<tr><td>${team(a.id)}</td><td class="n">${a.champs}</td></tr>`))}
    ${Y ? "" : list("Most conference titles", top(progs.filter(a => a.confTitles), (a, b) => b.confTitles - a.confTitles).map(a => `<tr><td>${team(a.id)}</td><td class="n">${a.confTitles}</td></tr>`))}
    ${list("Most weeks at #1", top(progs.filter(a => a.weeksTop), (a, b) => b.weeksTop - a.weeksTop).map(a => `<tr>${Y ? "" : ""}<td>${team(a.id)}</td><td class="n">${a.weeksTop}</td></tr>`))}
    ${list("Most weeks ranked", top(progs.filter(a => a.weeksRanked), (a, b) => b.weeksRanked - a.weeksRanked).map(a => `<tr><td>${team(a.id)}</td><td class="n">${a.weeksRanked}</td></tr>`))}
    ${Y ? "" : list("Longest win streaks", top(allStreaks.filter(x => x.s.longestW.length), (a, b) => b.s.longestW.length - a.s.longestW.length).map(x => `<tr><td class="n">${x.s.longestW.length}</td><td>${team(x.t.id)}</td><td>${streakSpan(x.s.longestW)}</td></tr>`))}
    ${Y ? "" : list("Longest losing streaks", top(allStreaks.filter(x => x.s.longestL.length), (a, b) => b.s.longestL.length - a.s.longestL.length).map(x => `<tr><td class="n">${x.s.longestL.length}</td><td>${team(x.t.id)}</td><td>${streakSpan(x.s.longestL)}</td></tr>`))}
    </div>`;
  }

  if (tab === "games") {
    const ups = G.filter(g => g.w && (g.w === g.a ? g.hr : g.ar)).map(g => ({ g, d: upsetSize(g) })).filter(x => x.d > 0);
    const lose = g => Math.min(g.as, g.hs), win = g => Math.max(g.as, g.hs);
    const decided = G.filter(g => g.as !== g.hs);
    body = `<div class="grid g2">
    ${list("Biggest wins", top(G, (a, b) => b.margin - a.margin).map(g => `<tr><td class="n">${g.margin}</td><td>${gl(g)}</td></tr>`))}
    ${list("Highest scoring", top(G, (a, b) => (b.as + b.hs) - (a.as + a.hs)).map(g => `<tr><td class="n">${g.as + g.hs}</td><td>${gl(g)}</td></tr>`))}
    ${list("Most points by one team", top(G, (a, b) => win(b) - win(a)).map(g => `<tr><td class="n">${win(g)}</td><td>${gl(g)}</td></tr>`))}
    ${list("Most points in a loss", top(decided, (a, b) => lose(b) - lose(a)).map(g => `<tr><td class="n">${lose(g)}</td><td>${gl(g)}</td></tr>`))}
    ${list("Fewest points in a win", top(decided, (a, b) => win(a) - win(b)).map(g => `<tr><td class="n">${win(g)}</td><td>${gl(g)}</td></tr>`))}
    ${list("Lowest scoring", top(G, (a, b) => (a.as + a.hs) - (b.as + b.hs)).map(g => `<tr><td class="n">${g.as + g.hs}</td><td>${gl(g)}</td></tr>`))}
    ${list("Biggest upsets", top(ups, (a, b) => b.d - a.d).map(x => `<tr><td class="n">${x.d >= 26 ? "UR" : x.d}</td><td>${gl(x.g)} <span class="small">beat #${x.g.w === x.g.a ? x.g.hr : x.g.ar}</span></td></tr>`), "Spots between the two teams in the game's poll (UR = winner unranked).")}
    ${list("Top-10 matchups", top(G.filter(g => g.ar && g.hr && g.ar <= 10 && g.hr <= 10), (a, b) => (a.ar + a.hr) - (b.ar + b.hr), 12).map(g => `<tr><td class="small rk">#${Math.min(g.ar, g.hr)} v #${Math.max(g.ar, g.hr)}</td><td>${gl(g)}</td></tr>`))}
    ${list("FCS wins over FBS", top(G.filter(g => g.w && S.levelOf(g.y, g.w) === "FCS" && S.levelOf(g.y, g.l) === "FBS"), (a, b) => b.margin - a.margin, 12).map(g => `<tr><td>${gl(g)}</td></tr>`))}
    ${list("Shutouts", top(G.filter(g => Math.min(g.as, g.hs) === 0), (a, b) => b.margin - a.margin, 12).map(g => `<tr><td>${gl(g)}</td></tr>`))}
    </div>`;
  }

  if (tab === "teams") {
    const cf = q.get("c") || "";
    let rows = Y ? seasons.map(r => ({ id: r.id, w: r.w, l: r.l, t: r.tie, pf: r.pf, pa: r.pa, rt: r.rt, sos: r.sos, wr: r.weeksRanked || 0, conf: r.conf, fr: r.finalRank }))
      : Object.values(S.at).filter(a => lv === "All" || T(a.id).level === lv).map(a => { const ss = Object.values(S.ts).filter(r => r.id === a.id && r.rt != null); return { id: a.id, w: a.w, l: a.l, t: a.tie, pf: a.pf, pa: a.pa, rt: ss.length ? ss.reduce((s2, r) => s2 + r.rt, 0) / ss.length : null, sos: ss.length ? ss.reduce((s2, r) => s2 + r.sos, 0) / ss.length : null, wr: a.weeksRanked || 0, conf: T(a.id).conf, nt: a.champs, ct: a.confTitles }; });
    const confs = [...new Set(rows.map(r => r.conf))].sort(); if (cf) rows = rows.filter(r => r.conf === cf);
    const n = r => Math.max(1, r.w + r.l + (r.t || 0));
    body = `<div class="box"><h2>${Y ? Y + " teams" : "All-time teams"}</h2><div class="row">${sel("c", [["", "All conferences"], ...confs.map(c => [c, c])], cf)}</div>
      <p class="tiny muted">Tap a column to sort. Rating = schedule-adjusted margin per game${Y ? "" : " (average of seasons)"}; SOS = average opponent rating.</p>
      <div class="scroll"><table id="stt"><thead><tr><th data-k="name">Team</th><th data-k="pct" class="n">W-L</th><th data-k="pct" class="n">Pct</th><th data-k="ppg" class="n">PPG</th><th data-k="opp" class="n">Opp</th><th data-k="mar" class="n">Mar</th><th data-k="rt" class="n">Rtg</th><th data-k="sos" class="n">SOS</th><th data-k="wr" class="n">Wks rk</th>${Y ? `<th data-k="fr" class="n">Final</th>` : `<th data-k="ct" class="n">Conf ★</th><th data-k="nt" class="n">Natl ★</th>`}</tr></thead><tbody>
      ${rows.sort((a, b) => (b.w - b.l) - (a.w - a.l) || (b.pf - b.pa) - (a.pf - a.pa)).map(r => { const p2 = (r.w + (r.t || 0) / 2) / n(r);
        return `<tr class="link" onclick="location.hash='#/team/${r.id}'" data-name="${esc(T(r.id).name)}" data-pct="${p2 + r.w / 1e4}" data-ppg="${r.pf / n(r)}" data-opp="${-r.pa / n(r)}" data-mar="${(r.pf - r.pa) / n(r)}" data-rt="${r.rt ?? -99}" data-sos="${r.sos ?? -99}" data-wr="${r.wr}" data-fr="${r.fr ? -r.fr : -99}" data-ct="${r.ct || 0}" data-nt="${r.nt || 0}">
          <td>${team(r.id)}</td><td class="n">${rec(r.w, r.l, r.t)}</td><td class="n">${pct(p2)}</td><td class="n">${(r.pf / n(r)).toFixed(1)}</td><td class="n">${(r.pa / n(r)).toFixed(1)}</td><td class="n">${f1((r.pf - r.pa) / n(r))}</td><td class="n">${f1(r.rt)}</td><td class="n">${f1(r.sos)}</td><td class="n">${r.wr || ""}</td>${Y ? `<td class="n rk">${r.fr ? "#" + r.fr : ""}</td>` : `<td class="n">${r.ct || ""}</td><td class="n">${r.nt || ""}</td>`}</tr>`; }).join("")}
      </tbody></table></div><p class="small muted">${rows.length} teams</p></div>`;
  }

  if (tab === "conf") {
    const C = {}; const cOf = (y, id) => S.confOf(y, id);
    const get = c => C[c] = C[c] || { c, teams: new Set(), ncw: 0, ncl: 0, fbsW: 0, fbsL: 0, fcsW: 0, fcsL: 0, bw: 0, bl: 0, pw: 0, pl: 0, natl: 0, vs: {}, lv: {} };
    for (const r of seasons) { const o = get(r.conf); o.teams.add(r.id); o.lv[r.level] = (o.lv[r.level] || 0) + 1; }
    for (const g of G) { if (!g.w) continue; const ca = cOf(g.y, g.a), ch = cOf(g.y, g.h); if (ca === ch && ca !== "Independent") continue;
      for (const [me, op, cm, co] of [[g.a, g.h, ca, ch], [g.h, g.a, ch, ca]]) { if (lv !== "All" && S.levelOf(g.y, me) !== lv) continue; const o = get(cm); const won = g.w === me;
        if (won) o.ncw++; else o.ncl++; const ol = S.levelOf(g.y, op); if (ol === "FBS") { won ? o.fbsW++ : o.fbsL++; } else { won ? o.fcsW++ : o.fcsL++; }
        if (g.t === "bowl") { won ? o.bw++ : o.bl++; } if (g.t === "po") { won ? o.pw++ : o.pl++; }
        const v = o.vs[co] = o.vs[co] || { w: 0, l: 0, pf: 0, pa: 0 }; won ? v.w++ : v.l++; v.pf += g.a === me ? g.as : g.hs; v.pa += g.a === me ? g.hs : g.as; } }
    for (const y in S.champs) if (!Y || +y === Y) for (const l in S.champs[y]) { if (lv !== "All" && l !== lv) continue; const c = cOf(+y, S.champs[y][l].t); get(c).natl++; }
    const list2 = Object.values(C).filter(o => o.teams.size);
    const rtAvg = o => { if (!Y) return null; const v = [...o.teams].map(id => (S.season(id, Y) || {}).rt).filter(x => x != null); return v.length ? v.reduce((a, b) => a + b, 0) / v.length : null; };
    const pc = (w, l) => w + l ? w / (w + l) : 0; const cf = q.get("c") || "";
    body = `<div class="box"><h2>Conferences</h2><p class="tiny muted">Records are against teams from other conferences, including bowls and playoffs. Tap a conference for its details.</p>
      <div class="scroll"><table id="cft"><thead><tr><th data-k="name">Conference</th><th data-k="n" class="n">Tms</th><th data-k="nc" class="n">Non-conf</th><th data-k="pct" class="n">Pct</th><th data-k="fbs" class="n">vs FBS</th><th data-k="fcs" class="n">vs FCS</th><th data-k="bowl" class="n">Bowls</th><th data-k="po" class="n">Playoff</th><th data-k="natl" class="n">Natl ★</th>${Y ? `<th data-k="rt" class="n">Avg rtg</th>` : ""}</tr></thead><tbody>
      ${list2.sort((a, b) => pc(b.ncw, b.ncl) - pc(a.ncw, a.ncl)).map(o => { const ra = rtAvg(o); const lvls = Object.keys(o.lv).join("/");
        return `<tr class="link ${cf === o.c ? "hl" : ""}" data-conf="${esc(o.c)}" data-name="${esc(o.c)}" data-n="${o.teams.size}" data-nc="${o.ncw}" data-pct="${pc(o.ncw, o.ncl)}" data-fbs="${pc(o.fbsW, o.fbsL)}" data-fcs="${pc(o.fcsW, o.fcsL)}" data-bowl="${pc(o.bw, o.bl) + o.bw / 1e3}" data-po="${pc(o.pw, o.pl) + o.pw / 1e3}" data-natl="${o.natl}" data-rt="${ra ?? -99}">
          <td>${esc(o.c)} <span class="tiny muted">${lvls}</span></td><td class="n">${o.teams.size}</td><td class="n">${rec(o.ncw, o.ncl)}</td><td class="n">${pct(pc(o.ncw, o.ncl))}</td><td class="n">${o.fbsW + o.fbsL ? rec(o.fbsW, o.fbsL) : ""}</td><td class="n">${o.fcsW + o.fcsL ? rec(o.fcsW, o.fcsL) : ""}</td><td class="n">${o.bw + o.bl ? rec(o.bw, o.bl) : ""}</td><td class="n">${o.pw + o.pl ? rec(o.pw, o.pl) : ""}</td><td class="n">${o.natl || ""}</td>${Y ? `<td class="n">${f1(ra)}</td>` : ""}</tr>`; }).join("")}
      </tbody></table></div></div>`;
    const o = C[cf];
    if (o) {
      const tms = [...o.teams].map(id => { if (Y) { const r = S.season(id, Y) || {}; return { id, w: r.w || 0, l: r.l || 0, cw: r.cw || 0, cl: r.cl || 0, ct: r.confChamp ? 1 : 0, nt: r.champ ? 1 : 0, rt: r.rt }; }
        const ss = Object.values(S.ts).filter(r => r.id === id && r.conf === cf && (lv === "All" || r.level === lv)); const s2 = f => ss.reduce((a, r) => a + (r[f] || 0), 0); return { id, w: s2("w"), l: s2("l"), cw: s2("cw"), cl: s2("cl"), ct: ss.filter(r => r.confChamp).length, nt: ss.filter(r => r.champ).length }; });
      const champsBy = S.years.filter(y => !Y || y === Y).map(y => { const r = Object.values(S.ts).find(x => x.y === y && x.conf === cf && x.confChamp); return r ? { y, id: r.id } : null; }).filter(Boolean).reverse();
      body += `<div class="box" id="confd"><h2>${esc(cf)}</h2>
        ${champsBy.length ? `<h3>Conference champions</h3><table><tbody>${champsBy.map(c => `<tr><td class="muted small">${c.y}</td><td>${team(c.id)}</td></tr>`).join("")}</tbody></table>` : ""}
        <h3>Teams${Y ? " in " + Y : " (while in this conference)"}</h3><div class="scroll"><table><thead><tr><th>Team</th><th class="n">W-L</th><th class="n">Conf</th><th class="n">Conf ★</th><th class="n">Natl ★</th>${Y ? `<th class="n">Rtg</th>` : ""}</tr></thead><tbody>
        ${tms.sort((a, b) => pc(b.cw, b.cl) - pc(a.cw, a.cl) || pc(b.w, b.l) - pc(a.w, a.l)).map(t => `<tr class="link" onclick="location.hash='#/team/${t.id}'"><td>${team(t.id)}</td><td class="n">${rec(t.w, t.l)}</td><td class="n">${rec(t.cw, t.cl)}</td><td class="n">${t.ct || ""}</td><td class="n">${t.nt || ""}</td>${Y ? `<td class="n">${f1(t.rt)}</td>` : ""}</tr>`).join("")}</tbody></table></div>
        <h3>Against other conferences</h3><div class="scroll"><table><thead><tr><th>Opponent</th><th class="n">W-L</th><th class="n">Pct</th><th class="n">Pts</th></tr></thead><tbody>
        ${Object.entries(o.vs).sort((a, b) => (b[1].w + b[1].l) - (a[1].w + a[1].l)).map(([c2, v]) => `<tr class="link" data-conf="${esc(c2)}"><td>${esc(c2)}</td><td class="n ${v.w > v.l ? "w" : v.l > v.w ? "l" : ""}">${rec(v.w, v.l)}</td><td class="n">${pct(pc(v.w, v.l))}</td><td class="n small">${v.pf}-${v.pa}</td></tr>`).join("")}</tbody></table></div></div>`;
    }
  }

  if (tab === "years") {
    const rows = S.years.slice().reverse().map(y => { const gs = S.games.filter(g => g.y === y && (lv === "All" || (inLv(y, g.a) && inLv(y, g.h)))); const nn = gs.filter(g => !g.n && g.as !== g.hs);
      const cross = gs.filter(g => g.w && S.levelOf(y, g.a) !== S.levelOf(y, g.h)); const fcsW = cross.filter(g => S.levelOf(y, g.w) === "FCS").length;
      return { y, n: gs.length, ppg: gs.length ? gs.reduce((s2, g) => s2 + g.as + g.hs, 0) / gs.length : 0, home: nn.length ? nn.filter(g => g.hs > g.as).length / nn.length : null, ups: gs.filter(isUpset).length, rr: gs.filter(g => g.ar && g.hr).length, so: gs.filter(g => Math.min(g.as, g.hs) === 0).length, close: gs.filter(g => Math.abs(g.as - g.hs) <= 3).length, cross: cross.length, fcsW, ch: S.champs[y] || {} }; });
    body = `<div class="box"><h2>Season by season</h2><div class="row">${segBtns("lv", [["All", "All"], ["FBS", "FBS"], ["FCS", "FCS"]], lv)}</div>
      <div class="scroll"><table><thead><tr><th>Year</th><th class="n">Games</th><th class="n">Pts/gm</th><th class="n">Home win</th><th class="n">Upsets</th><th class="n">Ranked v ranked</th><th class="n">Within 3</th><th class="n">Shutouts</th><th class="n">FCS over FBS</th><th>FBS champ</th><th>FCS champ</th></tr></thead><tbody>
      ${rows.map(r => `<tr><td>${r.y}</td><td class="n">${r.n}</td><td class="n">${r.ppg.toFixed(1)}</td><td class="n">${r.home == null ? "—" : Math.round(r.home * 100) + "%"}</td><td class="n">${r.ups}</td><td class="n">${r.rr}</td><td class="n">${r.close}</td><td class="n">${r.so}</td><td class="n">${r.cross ? r.fcsW + "/" + r.cross : ""}</td><td>${r.ch.FBS ? team(r.ch.FBS.t) : ""}</td><td>${r.ch.FCS ? team(r.ch.FCS.t) : ""}</td></tr>`).join("")}
      </tbody></table></div><p class="tiny muted">Pts/gm = both teams combined. Home win = share of non-neutral games won by the home team. FCS over FBS = FCS wins out of all FBS vs FCS games.</p></div>`;
  }
  return head + body;
};
Pages.stats.after = (q) => { bindSeg("#/stats"); bindParams("#/stats"); sortable("stt"); sortable("cft"); const cd = $("#confd"); if (cd) setTimeout(() => cd.scrollIntoView({ block: "start" }), 0);
  document.querySelectorAll("tr[data-conf]").forEach(tr => tr.addEventListener("click", () => { const p = new URLSearchParams(location.hash.split("?")[1] || ""); p.set("t", "conf"); p.set("c", tr.dataset.conf); location.hash = "#/stats?" + p; })); };


// ---------- Import (one week or a whole pile of weeks at once) ----------
Pages.import = () => {
  const P = App.pending;
  if (P && P.many) return reviewPage(P);
  return `<div class="box"><h2>Import screenshots</h2>
    <p>Select the screenshots for <b>one week or many weeks at once</b>. Each week needs:</p>
    <ul class="small"><li>Every <b>Schedule</b> page (a repeated last page is ignored), or every <b>Postseason / Season End</b> page including the brackets.</li><li>The <b>3 Ranking pages</b>. They give the year and check the records. The app works out which week each ranking page belongs to.</li></ul>
    <p class="small muted">Several seasons at once is fine: the app splits them by screenshot time and the year on the ranking pages. Weeks you've already saved are replaced, so re-sending a week is safe.</p>
    <label class="drop" id="drop"><input type="file" id="files" accept="image/*" multiple hidden><div style="font:14px var(--px)">Choose screenshots</div><div class="small muted">Nothing leaves your phone. The app reads the screenshots itself.</div></label>
    <div id="prog"></div></div>
    ${teamsStatus()}`;
};
Pages.import.after = () => {
  const inp = $("#files"); if (!inp) return bindReview();
  inp.addEventListener("change", () => runImport([...inp.files]));
};
async function fileToImageData(file) {
  let bmp, url; try { bmp = await createImageBitmap(file, { colorSpaceConversion: "none" }); } catch (e) { url = URL.createObjectURL(file); bmp = await new Promise((res, rej) => { const im = new Image(); im.onload = () => res(im); im.onerror = rej; im.src = url; }); }
  const c = document.createElement("canvas"); c.width = bmp.width; c.height = bmp.height; const x = c.getContext("2d", { willReadFrequently: true }); x.drawImage(bmp, 0, 0);
  const d = x.getImageData(0, 0, c.width, c.height); if (bmp.close) bmp.close(); if (url) URL.revokeObjectURL(url); c.width = c.height = 0;
  return d;
}
async function runImport(files) {
  if (!files.length) return;
  files.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }) || a.lastModified - b.lastModified);
  const prog = $("#prog"); prog.innerHTML = `<div class="bar"><i></i></div><div class="small muted" id="pt"></div>`;
  const parsed = []; const t0 = Date.now();
  for (let i = 0; i < files.length; i++) {
    const left = i ? Math.round((Date.now() - t0) / i * (files.length - i) / 1000) : null;
    $("#pt").textContent = `Reading ${i + 1} of ${files.length}…${left != null && files.length > 12 ? " about " + (left > 90 ? Math.round(left / 60) + " min" : left + " s") + " left" : ""}`; prog.querySelector("i").style.width = (100 * i / files.length) + "%";
    await new Promise(r => setTimeout(r, 10));
    try { const img = await fileToImageData(files[i]); const fn = RBScreen.nameInfo(files[i].name); const r = RBScreen.parse(img, self.RBFONT, fn); r.fn = fn; r.file = files[i].name; r.time = files[i].lastModified || 0; delete r.panel; parsed.push(r); }
    catch (e) { parsed.push({ kind: "unknown", file: files[i].name, error: "Couldn't open image (" + e.message + ")" }); }
  }
  $("#pt").textContent = "Sorting into weeks…"; await new Promise(r => setTimeout(r, 10));
  const many = Core.buildAll(App.db, App.teams, parsed);
  const last = App.db.batches[App.db.batches.length - 1]; if (last) many.batches.forEach(b => { if (!b.year) b.year = last.y; });
  many.batches.forEach(b => b.grp = String(b.year || "?"));
  App.pending = { many, sel: 0 };
  render();
}
const wkName = b => { const u = Core.unkey(b.k || 0); return Core.weekLabel(u.ph, u.wk); };
function problems(b) {
  const out = [];
  b.games.forEach(g => {
    if (g.bad || !g.a || !g.h || (g.a && g.a === g.h)) out.push({ level: "error", g, msg: g.bad ? "Couldn't read this line" : g.a && g.a === g.h ? "Same team twice" : "Unknown team code" });
    else if (g.guessed) out.push({ level: "warn", g, msg: "Best guess for " + g.guessed.map(s => `"${s === "a" ? g.at : g.ht}"`).join(" and ") + ". Check it" });
    else if (g.unsure) out.push({ level: "warn", g, msg: "Hard to read. Check it" });
  });
  if (b.ranks) for (const tab in b.ranks) b.ranks[tab].forEach((r, i) => { if (!r.t) out.push({ level: "error", rank: { tab, i, r }, msg: `Unknown ranked team "${r.name}" (#${r.r})` }); });
  return out;
}
function teamSelect(attrs, cur, first) {
  const all = Object.values(App.teams).filter(t => t.active).sort((a, b) => a.name.localeCompare(b.name));
  const top = (first || []).filter(id => App.teams[id]);
  return `<select class="pick ${cur ? "" : "bad"}" ${attrs}><option value="">Pick team…</option>${top.length ? `<optgroup label="Best guesses">${top.map(id => `<option value="${id}" ${id === cur ? "selected" : ""}>${esc(App.teams[id].name)} (${esc(App.teams[id].code)})</option>`).join("")}</optgroup><optgroup label="All teams">` : ""}${all.map(t => `<option value="${t.id}" ${t.id === cur && !top.includes(t.id) ? "selected" : ""}>${esc(t.name)} (${esc(t.code)})</option>`).join("")}${top.length ? "</optgroup>" : ""}</select>`;
}
function sideCell(bi, g, side, editable) {
  const id = g[side], txt = side === "a" ? g.at : g.ht;
  if (editable) return teamSelect(`data-b="${bi}" data-g="${g.i}" data-f="${side}"`, id, g["opts_" + side]) + (txt ? `<div class="tiny muted">screen: ${esc(txt)}</div>` : "");
  return `<button class="pickbtn" data-b="${bi}" data-g="${g.i}" data-f="${side}" data-open="1">${id ? esc(T(id).code) : "?"}</button>`;
}
function gameRow(bi, g, editable) {
  return `<tr><td>${sideCell(bi, g, "a", editable)}</td><td><input class="sc" type="number" inputmode="numeric" data-b="${bi}" data-g="${g.i}" data-f="as" value="${g.as ?? ""}"></td><td><input class="sc" type="number" inputmode="numeric" data-b="${bi}" data-g="${g.i}" data-f="hs" value="${g.hs ?? ""}"></td><td>${sideCell(bi, g, "h", editable)}</td><td class="tiny muted">${g.neutral ? "neutral" : "at home team"}${g.title ? " · " + esc(g.title) : ""}<div>read: ${esc(g.raw)}</div></td></tr>`;
}
function missingWeeks(year, extraKs) {
  const ks = new Set(App.db.games.filter(g => g.y === year && g.ph === "R").map(g => g.wk)); (extraKs || []).forEach(k => { if (k < 100) ks.add(k); });
  const max = Math.max(0, ...ks); const miss = []; for (let w = 1; w <= max; w++) if (!ks.has(w)) miss.push(w); return miss;
}
function reviewPage(P) {
  const M = P.many; const B = M.batches; const sel = Math.min(P.sel || 0, Math.max(0, B.length - 1)); const b = B[sel];
  const allP = B.map((bb, bi) => problems(bb).map(p => ({ ...p, bi })));
  const flat = allP.flat(); const errs = flat.filter(p => p.level === "error").length;
  const grps = [...new Set(B.map(x => x.grp))];
  const miss = grps.map(gp => { const bs = B.filter(x => x.grp === gp); const y = bs[0].year; return y ? { y, w: missingWeeks(y, bs.map(x => x.k)) } : null; }).filter(x => x && x.w.length);
  const other = [...M.issues.filter(i => !(M.named && /Not a schedule|Couldn't read|Unrecognized/.test(i.msg))), ...B.flatMap((bb) => bb.issues.filter(i => !/Unknown team|Couldn't read a game|Low confidence|Same team|Guessed/.test(i.msg) && !(M.named && /Missing page/.test(i.msg))).map(i => ({ ...i, msg: wkName(bb) + ": " + i.msg })))];
  const sc = (bi, g, f) => `<input class="sc" type="number" inputmode="numeric" data-b="${bi}" data-g="${g.i}" data-f="${f}" value="${g[f] ?? ""}">`;
  const fixRow = p => p.g
    ? `<div class="fix ${p.level}"><div class="small"><b>${esc(wkName(B[p.bi]))}</b> · ${esc(p.msg)}</div><div class="tiny muted">read: ${esc(p.g.raw)}${p.g.title ? " · " + esc(p.g.title) : ""}</div>
        <div class="fl"><span class="tiny muted">Away</span>${teamSelect(`data-b="${p.bi}" data-g="${p.g.i}" data-f="a"`, p.g.a, p.g.opts_a)}${sc(p.bi, p.g, "as")}</div>
        <div class="fl"><span class="tiny muted">Home</span>${teamSelect(`data-b="${p.bi}" data-g="${p.g.i}" data-f="h"`, p.g.h, p.g.opts_h)}${sc(p.bi, p.g, "hs")}</div></div>`
    : `<div class="fix error"><div class="small"><b>${esc(wkName(B[p.bi]))}</b> · ${esc(p.msg)}</div><div class="fl"><span class="tiny muted">Team</span>${teamSelect(`data-b="${p.bi}" data-r="${p.rank.tab}|${p.rank.i}"`, null, [])}</div></div>`;
  return `<div class="box"><h2>Review import</h2>
    <p class="small muted">${M.files} screenshots · ${B.length} week${B.length === 1 ? "" : "s"} · ${grps.length} season${grps.length === 1 ? "" : "s"}${M.sessions > 1 ? " · sorted by " + (M.useTime ? "screenshot time" : "file order and week numbers") : ""}</p>
    <div class="row">${grps.map(gp => { const y = B.find(x => x.grp === gp).year; return `<label class="small">Season <input type="number" class="ry" data-grp="${esc(gp)}" value="${y || ""}" style="width:84px;${y ? "" : "border-color:var(--err)"}"></label>`; }).join("")}</div>
    ${B.length ? `<div class="scroll" style="margin-top:10px"><table class="small"><thead><tr><th>Season</th><th>Week</th><th class="n">Games</th><th class="n">Ranked</th><th class="n">Poll check</th><th class="n">To fix</th></tr></thead><tbody>
      ${B.map((bb, bi) => { const pr = allP[bi]; const already = bb.year ? App.db.games.filter(g => g.y === bb.year && Core.key(g.ph, g.wk) === bb.k).length : 0; const rn = bb.ranks ? Object.values(bb.ranks).reduce((s, r) => s + r.length, 0) : 0;
        return `<tr class="link ${bi === sel ? "hl" : ""}" data-sel="${bi}"><td>${bb.year || "?"}</td><td>${esc(wkName(bb))}${already ? ' <span class="tag">replaces saved</span>' : ""}</td><td class="n">${bb.games.length}</td><td class="n">${rn || '<span class="l">none</span>'}</td><td class="n">${bb.checks ? `<span class="${bb.checks.bad.length ? "l" : "w"}">${bb.checks.ok}/${bb.checks.ok + bb.checks.bad.length}</span>` : "—"}</td><td class="n ${pr.some(p => p.level === "error") ? "l" : ""}">${pr.length || ""}</td></tr>`; }).join("")}
    </tbody></table></div>` : ""}
    ${miss.map(m => `<p class="small" style="color:var(--warn)">Not imported yet for ${m.y}: week${m.w.length > 1 ? "s" : ""} ${m.w.join(", ")}. Poll checks after ${m.w.length > 1 ? "those" : "that week"} won't match until ${m.w.length > 1 ? "they're" : "it's"} in.</p>`).join("")}
    ${other.length ? `<ul class="issues small">${other.map(i => `<li class="${i.level}">${esc(i.msg)}</li>`).join("")}</ul>` : ""}
    ${M.named ? `<details class="filechk" ${(M.fileChecks || []).some(i => i.level === "error") ? "open" : ""}><summary>File name checks (${(M.fileChecks || []).length ? (M.fileChecks || []).length + " to look at" : "all match"})</summary>
      <p class="tiny muted">${M.named} of ${M.files} screenshots have shortcut names (like 2027-W5-3). Each one is checked against what the screen says: season, week, page, and whether every page and ranking page is there.</p>
      ${(M.fileChecks || []).length ? `<ul class="issues small">${M.fileChecks.map(i => `<li class="${i.level}">${esc(i.msg)}</li>`).join("")}</ul>` : `<p class="small w">Every file matches its screen, and no pages are missing.</p>`}</details>` : ""}
    <div class="row" style="margin-top:12px"><button class="btn gold" id="saveB" ${B.length && B.every(x => x.year) && !M.block ? "" : "disabled"}>Save ${B.length > 1 ? "all " + B.length + " weeks" : "week"}</button><button class="btn" id="cancelB">Cancel</button>${errs ? `<span class="small" style="color:var(--err)">${errs} game${errs > 1 ? "s" : ""} still need a team. Unfixed ones are skipped.</span>` : ""}</div></div>
    ${flat.length ? `<div class="box"><h2>Needs a look (${flat.length})</h2><p class="small muted">Pick the right team from the list. The app remembers it, so the same code is read correctly from now on.</p>${flat.map(fixRow).join("")}</div>` : B.length ? `<p class="w" style="margin:14px 0">Everything read cleanly.</p>` : ""}
    ${b ? `<div class="box"><h2>${esc(wkName(b))}</h2>
      ${b.checks && b.checks.bad.length ? `<details><summary>Poll records that don't match (${b.checks.bad.length})</summary><p class="small muted">Usually an earlier week that isn't imported, or a game above that's still unfixed.</p><table class="small"><tbody>${b.checks.bad.map(x => `<tr><td>${esc(x.name)}</td><td>poll ${x.poll}</td><td>games ${x.games}</td></tr>`).join("")}</tbody></table></details>` : ""}
      <details><summary>All ${b.games.length} games</summary><p class="small muted">Away left, home right. Tap a code to change it.</p><div class="scroll"><table><tbody>${b.games.map(g => gameRow(sel, g, false)).join("")}</tbody></table></div></details></div>` : ""}`;
}
function bindReview() {
  const P = App.pending; if (!P || !P.many) return; const M = P.many;
  const setTeam = el => { const bb = M.batches[+el.dataset.b]; const id = el.value || null;
    if (el.dataset.r) { const [tab, i] = el.dataset.r.split("|"); bb.ranks[tab][+i].t = id; }
    else { const g = bb.games[+el.dataset.g]; g[el.dataset.f] = id; g.guessed = (g.guessed || []).filter(s => s !== el.dataset.f); if (!g.guessed.length) delete g.guessed; if (g.a && g.h && Number.isFinite(g.as) && Number.isFinite(g.hs)) { g.bad = false; g.unsure = 0; } }
    el.classList.toggle("bad", !id); };
  document.querySelectorAll("select.pick").forEach(el => el.addEventListener("change", () => setTeam(el)));
  document.querySelectorAll("button.pickbtn").forEach(el => el.addEventListener("click", () => {
    const bb = M.batches[+el.dataset.b]; const g = bb.games[+el.dataset.g]; const wrap = document.createElement("span");
    wrap.innerHTML = teamSelect(`data-b="${el.dataset.b}" data-g="${el.dataset.g}" data-f="${el.dataset.f}"`, g[el.dataset.f], g["opts_" + el.dataset.f]);
    const s = wrap.firstChild; el.replaceWith(s); s.addEventListener("change", () => setTeam(s)); s.focus();
  }));
  document.querySelectorAll("input.sc").forEach(el => el.addEventListener("input", () => { const g = M.batches[+el.dataset.b].games[+el.dataset.g]; g[el.dataset.f] = el.value === "" ? null : +el.value; if (g.a && g.h && Number.isFinite(g.as) && Number.isFinite(g.hs)) { g.bad = false; } }));
  document.querySelectorAll("[data-sel]").forEach(el => el.addEventListener("click", () => { P.sel = +el.dataset.sel; render(true); }));
  document.querySelectorAll("input.ry").forEach(el => el.addEventListener("input", () => { const y = +el.value || null; M.batches.forEach(b => { if (b.grp === el.dataset.grp) b.year = y; }); $("#saveB").disabled = M.block || !M.batches.length || !M.batches.every(b => b.year); }));
  $("#cancelB").addEventListener("click", () => { App.pending = null; render(); });
  $("#saveB").addEventListener("click", async () => {
    // Remember every code/name that was fixed or guessed, so the same screen text matches next time.
    const alias = (id, txt, field) => { if (!id || !txt) return; const r = App.db.reg.find(x => x.id === id); if (!r) return; const list = r[field] = r[field] || [field === "codes" ? r.code : r.name]; if (!list.some(c => Core.norm(c) === Core.norm(txt))) list.push(txt); };
    let added = 0, replaced = 0, learned = 0;
    for (const b of M.batches.slice().sort((x, y) => x.year - y.year || x.k - y.k)) {
      b.games.forEach(g => { for (const [id, txt] of [[g.a, g.at], [g.h, g.ht]]) if (txt && id && Core.norm(txt) !== Core.norm(T(id).code)) { alias(id, txt, "codes"); learned++; } });
      if (b.ranks) for (const tab in b.ranks) b.ranks[tab].forEach(r => { if (r.t && r.name && Core.norm(r.name) !== Core.norm(T(r.t).name)) alias(r.t, r.name, "names"); });
      const res = Core.commit(App.db, App.teams, b); added += res.added; replaced += res.replaced;
    }
    try { Core.fixPostseasonYears(App.db); } catch (e) { console.error(e); }
    await save(); const n = M.batches.length; App.pending = null;
    toast(`Saved ${n} week${n > 1 ? "s" : ""} (${[...new Set(M.batches.map(b => b.year))].join(", ")}): ${added} new games${replaced ? ", " + replaced + " replaced" : ""}.`); location.hash = "#/";
  });
}

// ---------- Data ----------
Pages.data = () => {
  const r = App.teamReport || {}; const orph = App.db.reg.filter(x => !App.teams[x.id] || !App.teams[x.id].active);
  const actives = Object.values(App.teams).filter(t => t.active).sort((a, b) => a.name.localeCompare(b.name));
  return `<div class="box"><h2>Teams file</h2><p class="small">${esc(App.sheetStatus)} ${actives.length} active teams, ${actives.filter(t => t.colorSrc === "uniform").length} with uniform colors, ${actives.filter(t => t.colorSrc === "palette").length} using palette colors, ${actives.filter(t => t.colorSrc === "neutral").length} neutral.</p>
    ${r.added && r.added.length && App.db.games.length ? `<p class="small">New this load: ${esc(r.added.join(", "))}</p>` : ""}${r.renamed && r.renamed.length ? `<p class="small">Renamed: ${esc(r.renamed.join(", "))}</p>` : ""}${r.recoded && r.recoded.length ? `<p class="small">New codes: ${esc(r.recoded.join(", "))}</p>` : ""}
    <button class="btn small" id="reloadT">Reload uniforms.xlsx</button>
    ${orph.length ? `<h3>Teams missing from uniforms.xlsx</h3><p class="small muted">If one of these is a current team whose name and code both changed, link it so its history follows.</p><table><tbody>${orph.map(o => `<tr><td>${esc(o.name)} <span class="code">${esc(o.code)}</span></td><td>${sel("link-" + o.id, [["", "Link to…"], ...actives.map(t => [t.id, t.name + " (" + t.code + ")"])], "")}</td></tr>`).join("")}</tbody></table>` : ""}</div>
  <div class="box"><h2>Imported weeks</h2>${App.db.batches.length ? `<div class="scroll"><table><tbody>${App.db.batches.slice().reverse().map(b => { const u = Core.unkey(b.k || 0); return `<tr><td>${b.y}</td><td>${esc(Core.weekLabel(u.ph, u.wk))}</td><td class="small muted">${b.added} new${b.replaced ? ", " + b.replaced + " replaced" : ""}${b.ranks ? " · poll" : ""}</td><td class="small muted hide-sm">${new Date(b.at).toLocaleString()}</td><td><button class="btn small ghost" data-del="${b.id}">Delete</button></td></tr>`; }).join("")}</tbody></table></div>` : `<div class="empty">Nothing imported yet.</div>`}</div>
  <div class="box"><h2>Backup</h2><p class="small">Your data lives in this browser on this device. Export a backup now and then (and before deleting the app from your home screen).</p>
    <div class="row"><button class="btn" id="expB">Export backup</button><label class="btn">Restore backup<input type="file" id="impB" accept=".json,application/json" hidden></label></div></div>
  <div class="box"><h2>Start over</h2><p class="small">Deletes every game and poll (teams stay).</p><button class="btn" id="wipe">Delete all data</button></div>
  <p class="tiny muted">${App.db.games.length} games · ${Object.keys(App.db.ranks).length} polls · ${App.db.reg.length} team IDs</p>`;
};
Pages.data.after = () => {
  $("#reloadT").addEventListener("click", async () => { await loadTeams(); toast("Teams reloaded"); render(); });
  document.querySelectorAll("[data-del]").forEach(b => b.addEventListener("click", async () => { if (!confirm("Delete this imported week?")) return; Core.removeBatch(App.db, b.dataset.del); await save(); render(); }));
  document.querySelectorAll("select[data-p^=link-]").forEach(s => s.addEventListener("change", async () => {
    const from = s.dataset.p.slice(5), to = s.value; if (!to || !confirm(`Move all history from ${App.db.reg.find(r => r.id === from).name} to ${App.teams[to].name}?`)) return;
    App.db.games.forEach(g => { if (g.a === from) g.a = to; if (g.h === from) g.h = to; }); for (const k in App.db.ranks) for (const tab of ["major", "minor"]) (App.db.ranks[k][tab] || []).forEach(r => { if (r.t === from) r.t = to; });
    const fr = App.db.reg.find(r => r.id === from), tr = App.db.reg.find(r => r.id === to); tr.codes = [...new Set([...(tr.codes || []), ...(fr.codes || [fr.code])])]; tr.names = [...new Set([...(tr.names || []), ...(fr.names || [fr.name])])];
    App.db.reg = App.db.reg.filter(r => r.id !== from); await loadTeams(); toast("Linked"); render();
  }));
  $("#expB").addEventListener("click", () => { const blob = new Blob([JSON.stringify(App.db)], { type: "application/json" }); const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = "rbc-league-backup-" + new Date().toISOString().slice(0, 10) + ".json"; document.body.appendChild(a); a.click(); a.remove(); });
  $("#impB").addEventListener("change", async e => { const f = e.target.files[0]; if (!f) return; try { const d = JSON.parse(await f.text()); if (!d.games || !d.reg) throw new Error("not a backup file"); if (!confirm(`Replace everything here with this backup (${d.games.length} games)?`)) return; App.db = d; await loadTeams(); toast("Backup restored"); render(); } catch (err) { alert("Couldn't restore: " + err.message); } });
  $("#wipe").addEventListener("click", async () => { if (!confirm("Delete every game and poll?")) return; const reg = App.db.reg, nextId = App.db.nextId, sheet = App.db.sheet, favs = App.db.favs, badges = App.db.badges; App.db = Core.emptyDB(); Object.assign(App.db, { reg, nextId, sheet, favs, badges }); await save(); render(); });
};

// ---------- Router ----------
const NAV = [["#/", "Home"], ["#/coach", "Coach"], ["#/standings", "Standings"], ["#/teams", "Teams"], ["#/polls", "Polls"], ["#/post", "Postseason"], ["#/stats", "Stats"], ["#/scorigami", "Scorigami"], ["#/h2h", "Compare"], ["#/rivals", "Rivals"], ["#/week", "Results"], ["#/import", "Import"], ["#/data", "Data"]];
function render(keepScroll) {
  const h = location.hash || "#/"; const [path, qs] = h.split("?"); const q = new URLSearchParams(qs || "");
  const parts = path.replace(/^#\/?/, "").split("/"); const name = parts[0] || "home"; const arg = parts[1];
  const page = Pages[name] || Pages.home;
  $("#nav").innerHTML = NAV.map(([href, lab]) => `<a class="tab" href="${href}" ${(href === "#/" ? name === "home" : href.slice(2) === name) ? 'aria-current="page"' : ""}>${lab}</a>`).join("");
  // Pages where the filter doesn't apply: importing, data tools, and the Coach tab (which is all about your games).
  App.noFilter = ["import", "data", "coach"].includes(name); if (App.Smode !== (App.noFilter ? "all" : gameFilter())) App.S = null;
  const gf = gameFilter(); const fb = $("#gfilt");
  if (fb) { fb.hidden = App.noFilter; fb.innerHTML = `<span class="small muted">Games:</span>${[["all", "All"], ["ex", "Not mine"], ["only", "Only mine"]].map(([v, l]) => `<button data-gf="${v}" aria-pressed="${gf === v}">${l}</button>`).join("")}${gf !== "all" ? `<span class="tag gold">${gf === "ex" ? "Your teams' games left out" : "Only your teams' games"}</span>` : ""}`;
    fb.querySelectorAll("[data-gf]").forEach(b => b.addEventListener("click", () => { try { localStorage.setItem("gameFilter", b.dataset.gf); } catch (e) {} App.S = null; render(true); })); }
  try { $("#main").innerHTML = page(q, arg); if (page.after) page.after(q, arg); }
  catch (e) { console.error(e); $("#main").innerHTML = `<div class="box"><h2>Something broke</h2><pre class="small" style="white-space:pre-wrap">${esc(e.stack || e)}</pre></div>`; }
  if (!keepScroll) window.scrollTo(0, 0);
}
window.addEventListener("hashchange", () => render());
(async function boot() {
  try { App.db = (await Store.get("db")) || Core.emptyDB(); } catch (e) { App.db = Core.emptyDB(); }
  try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist(); } catch (e) {}
  await loadTeams();
  if (App.db.rivals && !App.db.rivV2) { App.db.rivals.forEach(r => { r.tier = "minor"; }); App.db.rivV2 = 1; await save(); }
  try { const m = Core.fixPostseasonYears(App.db); if (m) { await save(); toast(`Moved ${m} late-postseason games back to their season.`); } } catch (e) { console.error(e); }
  try { const n = Core.dedupe(App.db); if (n) { await save(); toast(`Cleaned up ${n} out-of-date game${n > 1 ? "s" : ""} from a repeated week.`); } } catch (e) { console.error(e); }
  render();
  if ("serviceWorker" in navigator && location.protocol === "https:") navigator.serviceWorker.register("sw.js").catch(() => {});
})();
