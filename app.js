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
async function save() { await Store.set("db", App.db); App.S = null; }
function stats() { return App.S || (App.S = Core.stats(App.db, App.teams)); }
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
  await save();
}

// ---------- Small render helpers ----------
const T = id => stats().T(id);
const chip = t => `<span class="chip" style="background:#${t.c1};border-color:#${t.c2}"></span>`;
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
function gameCard(g, focus) {
  const aw = g.w === g.a, hw = g.w === g.h;
  const line = (id, sc, win, rk) => `<div class="ln ${win ? "win" : ""}"><span>${rk ? `<span class="rk">${rk}</span> ` : ""}${team(id)}</span><span class="num">${sc}</span></div>`;
  const up = isUpset(g);
  return `<div class="game" onclick="location.hash='#/h2h?a=${g.a}&b=${g.h}'">${line(g.a, g.as, aw, g.ar)}${line(g.h, g.hs, hw, g.hr)}<div class="meta">${esc(g.label)}${g.n ? " · neutral" : ""}${g.lo ? " · " + esc(g.lo) : ""}${up ? ' · <span class="tag gold">Upset</span>' : ""}${g.cross ? ' <span class="tag">FBS v FCS</span>' : ""}</div></div>`;
}
function isUpset(g) { if (!g.w) return false; const wr = g.w === g.a ? g.ar : g.hr, lr = g.w === g.a ? g.hr : g.ar; return lr != null && (wr == null || wr - lr >= 5); }
function upsetSize(g) { const wr = g.w === g.a ? g.ar : g.hr, lr = g.w === g.a ? g.hr : g.ar; return (wr == null ? 31 : wr) - lr; }
const sel = (name, opts, cur) => `<select data-p="${name}">${opts.map(o => `<option value="${esc(o[0])}" ${String(o[0]) === String(cur) ? "selected" : ""}>${esc(o[1])}</option>`).join("")}</select>`;
function bindParams(route) { document.querySelectorAll("[data-p]").forEach(el => el.addEventListener("change", () => { const p = new URLSearchParams(location.hash.split("?")[1] || ""); p.set(el.dataset.p, el.value); location.hash = route + "?" + p.toString(); })); }
function segBtns(name, opts, cur) { return `<span class="seg">${opts.map(o => `<button data-seg="${name}" data-v="${esc(o[0])}" aria-pressed="${String(o[0]) === String(cur)}">${esc(o[1])}</button>`).join("")}</span>`; }
function bindSeg(route) { document.querySelectorAll("[data-seg]").forEach(el => el.addEventListener("click", () => { const p = new URLSearchParams(location.hash.split("?")[1] || ""); p.set(el.dataset.seg, el.dataset.v); location.hash = route + "?" + p.toString(); })); }
function latestKey(S) { const g = S.games[S.games.length - 1]; return g ? { y: g.y, k: g.k } : null; }
function noData() { return `<div class="box"><h2>No games yet</h2><p>Import a week of screenshots to get started: all the <b>Schedule</b> pages for one week, plus the <b>Ranking</b> pages.</p><a class="btn gold" href="#/import">Import screenshots</a></div>`; }

// ---------- Pages ----------
const Pages = {};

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
  return `
  <div class="box"><h2>${y} · ${esc(Core.weekLabel(u.ph, u.wk))}</h2>
    <div class="tiles">
      <div class="tile"><b>${wk.length}</b><span>games this week</span></div>
      <div class="tile"><b>${ups.length}</b><span>upsets</span></div>
      ${blow ? `<div class="tile"><b>${blow.margin}</b><span>biggest margin</span></div>` : ""}
      ${hi ? `<div class="tile"><b>${hi.as + hi.hs}</b><span>most combined points</span></div>` : ""}
    </div>
    ${ups.length ? `<h3>Upsets</h3><div class="games">${ups.slice(0, 6).map(g => gameCard(g)).join("")}</div>` : ""}
    <h3>Top matchups</h3><div class="games">${featured.slice(0, 12).map(g => gameCard(g)).join("")}</div>
    <p><a class="btn small" href="#/week?y=${y}&k=${k}">All ${wk.length} games</a></p>
  </div>
  <div class="grid g2">
    ${poll.length ? `<div class="box"><h2>Top 10</h2>${pollTable(S, y, pk, poll, "home-poll")}<p><a class="btn small" href="#/polls?y=${y}&k=${pk}">Full poll</a></p></div>` : ""}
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
  const list = Object.values(App.teams).filter(t => (t.active || S.at[t.id]) && (lv === "All" || t.level === lv) && (!qs || (t.name + " " + t.code + " " + t.conf).toLowerCase().includes(qs)));
  return `<div class="box"><h2>Teams</h2><div class="row"><input type="text" id="tq" placeholder="Search name, code, conference" value="${esc(qs)}" style="flex:1;min-width:180px">${segBtns("lv", [["All", "All"], ["FBS", "FBS"], ["FCS", "FCS"]], lv)}</div>
  <div class="scroll"><table id="tt"><thead><tr><th data-k="name">Team</th><th data-k="conf" class="hide-sm">Conference</th><th data-k="lv">Lvl</th><th data-k="pct" class="n">All-time</th><th data-k="ct" class="n">Conf ★</th><th data-k="nt" class="n">Natl ★</th><th data-k="bw" class="n hide-sm">Bowls</th><th data-k="wr" class="n hide-sm">Wks ranked</th></tr></thead><tbody>
  ${list.map(t => { const a = S.at[t.id] || { w: 0, l: 0, pct: 0, confTitles: 0, champs: 0, bowlW: 0, bowlL: 0, weeksRanked: 0 };
    return `<tr class="link" onclick="location.hash='#/team/${t.id}'" data-name="${esc(t.name)}" data-conf="${esc(t.conf)}" data-lv="${t.level}" data-pct="${a.pct + a.w / 1e4}" data-ct="${a.confTitles}" data-nt="${a.champs}" data-bw="${a.bowlW}" data-wr="${a.weeksRanked}">
    <td>${team(t.id)} <span class="code">${esc(t.code)}</span></td><td class="hide-sm small">${esc(t.conf)}</td><td class="small">${t.level}</td><td class="n">${rec(a.w, a.l)}</td><td class="n">${a.confTitles || ""}</td><td class="n">${a.champs || ""}</td><td class="n hide-sm">${a.bowlW + a.bowlL ? rec(a.bowlW, a.bowlL) : ""}</td><td class="n hide-sm">${a.weeksRanked || ""}</td></tr>`; }).join("")}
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
    <div class="swatch" style="background:#${t.c1};border-color:#${t.c2}"></div>
    <div style="text-shadow:2px 2px 0 rgba(0,0,0,.55)"><div class="big">${esc(t.name)}</div><div>${esc(t.code)} · ${esc(t.conf)} · ${t.level}${t.active === false ? " · no longer in uniforms.xlsx" : ""}</div></div>
    <div style="margin-left:auto"><a class="btn small" href="#/h2h?a=${id}">Compare</a></div>
  </div>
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
  ${seasons.length ? `<div class="box"><h2>Seasons</h2><div class="scroll"><table><thead><tr><th>Year</th><th class="n">W-L</th><th class="n">Conf</th><th class="n hide-sm">PF-PA</th><th class="n">Final</th><th class="n">Rating</th><th class="n hide-sm">SOS</th><th>Postseason</th></tr></thead><tbody>
    ${seasons.map(r => `<tr class="link ${r.y === y ? "hl" : ""}" onclick="location.hash='#/team/${id}?y=${r.y}'"><td>${r.y}</td><td class="n">${rec(r.w, r.l, r.tie)}</td><td class="n">${rec(r.cw, r.cl)}</td><td class="n hide-sm">${r.pf}-${r.pa}</td><td class="n rk">${r.finalRank ? "#" + r.finalRank : ""}</td><td class="n">${f1(r.rt)}</td><td class="n hide-sm">${f1(r.sos)}</td><td class="small">${[r.confChamp ? "Conf champs" : "", postShort(r) === "Conf champs" ? "" : postShort(r)].filter(Boolean).join(" · ")}</td></tr>`).join("")}
  </tbody></table></div></div>` : ""}
  ${cur ? `<div class="box"><h2>${y} season</h2>${pollChart(S, id, y)}
    <div class="scroll"><table><thead><tr><th>Week</th><th></th><th>Opponent</th><th class="n">Result</th><th class="hide-sm"></th></tr></thead><tbody>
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
Pages.team.after = (q, id) => { bindParams("#/team/" + id); bindSeg("#/team/" + id); sortable("op"); };
function gameLine(g, id) { const o = g.a === id ? g.h : g.a; const us = g.a === id ? g.as : g.hs, th = g.a === id ? g.hs : g.as; return `${us}-${th} ${g.h === id || g.n ? "vs" : "@"} ${team(o)} <span class="muted small">${g.y} ${esc(g.label)}</span>`; }
function streakSpan(gs) { if (!gs.length) return ""; const a = gs[0], b = gs[gs.length - 1]; return `<span class="muted small">(${a.y} ${esc(a.label)} – ${b.y} ${esc(b.label)})</span>`; }
function pollChart(S, id, y) {
  const ks = S.rankKeys[y] || []; if (ks.length < 2) return "";
  const pts = ks.map((k, i) => { const r = S.poll(y, k).find(x => x.t === id); return { i, k, r: r ? r.r : null }; });
  if (!pts.some(p => p.r)) return `<p class="small muted">Not ranked in ${y}.</p>`;
  const W = 640, H = 170, px = i => 30 + i * (W - 44) / Math.max(1, ks.length - 1), py = r => 12 + (r - 1) * (H - 34) / 29;
  let path = "", on = false; pts.forEach(p => { if (p.r) { path += (on ? "L" : "M") + px(p.i).toFixed(1) + "," + py(p.r).toFixed(1); on = true; } else on = false; });
  const t = T(id);
  return `<svg viewBox="0 0 ${W} ${H}" style="width:100%;max-width:${W}px;display:block;margin:0 auto 8px" role="img" aria-label="Poll position by week">
    ${[1, 10, 20, 30].map(r => `<line x1="30" x2="${W - 14}" y1="${py(r)}" y2="${py(r)}" stroke="#124a94"/><text x="4" y="${py(r) + 3}">#${r}</text>`).join("")}
    <path d="${path}" fill="none" stroke="#${t.c1 === "FFFFFF" ? t.c2 : t.c1}" stroke-width="3"/><path d="${path}" fill="none" stroke="#fff" stroke-width="1" opacity=".5"/>
    ${pts.filter(p => p.r).map(p => `<circle cx="${px(p.i)}" cy="${py(p.r)}" r="4" fill="#fff"><title>${Core.weekLabel(Core.unkey(p.k).ph, Core.unkey(p.k).wk)}: #${p.r}</title></circle>`).join("")}
    ${pts.map(p => `<text x="${px(p.i) - 8}" y="${H - 4}">${Core.weekLabel(Core.unkey(p.k).ph, Core.unkey(p.k).wk, true)}</text>`).filter((_, i) => ks.length <= 12 || i % 2 === 0).join("")}
  </svg>`;
}

Pages.h2h = (q) => {
  const S = stats(); const ids = Object.values(App.teams).filter(t => t.active || S.at[t.id]).sort((x, y) => x.name.localeCompare(y.name));
  const a = q.get("a") || "", b = q.get("b") || "";
  const opts = [["", "Pick a team"], ...ids.map(t => [t.id, t.name + " (" + t.code + ")"])];
  let body = "";
  if (a && b) {
    const r = S.h2h(a, b); const A = S.at[a] || {}, B = S.at[b] || {};
    const common = (() => { const oa = Object.fromEntries(S.opponents(a).map(o => [o.id, o])), ob = Object.fromEntries(S.opponents(b).map(o => [o.id, o])); return Object.keys(oa).filter(k => ob[k] && k !== a && k !== b).map(k => ({ id: k, a: oa[k], b: ob[k] })); })();
    const row = (lab, x, y, better) => `<tr><td class="n">${x}</td><td class="muted small" style="text-align:center">${lab}</td><td>${y}</td></tr>`;
    body = `<div class="box"><h2>Series</h2><div class="row" style="justify-content:center;gap:24px"><div style="text-align:center">${team(a)}<div class="big" style="font:28px var(--px)">${r.w}</div></div><div class="muted">${r.t ? r.t + " ties" : "vs"}</div><div style="text-align:center">${team(b)}<div style="font:28px var(--px)">${r.l}</div></div></div>
      <p class="small muted" style="text-align:center">Points: ${r.pf}-${r.pa} over ${r.games.length} meeting${r.games.length === 1 ? "" : "s"}</p>
      ${r.games.length ? `<div class="games">${r.games.slice().reverse().map(g => gameCard(g)).join("")}</div>` : `<div class="empty">They haven't played yet.</div>`}</div>
      <div class="box"><h2>Side by side</h2><table><tbody>
      ${row("All-time", rec(A.w || 0, A.l || 0), rec(B.w || 0, B.l || 0))}${row("Win %", pct(A.pct), pct(B.pct))}${row("Points per game", A.w + A.l ? ((A.pf / (A.w + A.l + A.tie)).toFixed(1)) : "—", B.w + B.l ? ((B.pf / (B.w + B.l + B.tie)).toFixed(1)) : "—")}
      ${row("Allowed per game", A.w + A.l ? ((A.pa / (A.w + A.l + A.tie)).toFixed(1)) : "—", B.w + B.l ? ((B.pa / (B.w + B.l + B.tie)).toFixed(1)) : "—")}${row("National titles", A.champs || 0, B.champs || 0)}${row("Conference titles", A.confTitles || 0, B.confTitles || 0)}${row("Bowl record", rec(A.bowlW || 0, A.bowlL || 0), rec(B.bowlW || 0, B.bowlL || 0))}${row("Playoff record", rec(A.poW || 0, A.poL || 0), rec(B.poW || 0, B.poL || 0))}${row("Weeks ranked", A.weeksRanked || 0, B.weeksRanked || 0)}${row("Weeks at #1", A.weeksTop || 0, B.weeksTop || 0)}
      </tbody></table></div>
      ${common.length ? `<div class="box"><h2>Common opponents</h2><div class="scroll"><table><thead><tr><th class="n">${esc(T(a).code)}</th><th>Opponent</th><th class="n">${esc(T(b).code)}</th></tr></thead><tbody>${common.sort((x, y) => (y.a.n + y.b.n) - (x.a.n + x.b.n)).map(c => `<tr><td class="n">${rec(c.a.w, c.a.l, c.a.t)}</td><td>${team(c.id)}</td><td class="n">${rec(c.b.w, c.b.l, c.b.t)}</td></tr>`).join("")}</tbody></table></div></div>` : ""}`;
  } else if (a) {
    const S2 = S.opponents(a).sort((x, y) => y.n - x.n);
    body = `<div class="box"><h2>${esc(T(a).name)}'s rivals</h2><p class="small muted">Pick a second team, or tap an opponent.</p><table><tbody>${S2.slice(0, 20).map(o => `<tr class="link" onclick="location.hash='#/h2h?a=${a}&b=${o.id}'"><td>${team(o.id)}</td><td class="n">${o.n} games</td><td class="n">${rec(o.w, o.l, o.t)}</td></tr>`).join("")}</tbody></table></div>`;
  }
  return `<div class="box"><h2>Compare</h2><div class="row">${sel("a", opts, a)}<span class="muted">vs</span>${sel("b", opts, b)}</div></div>${body}`;
};
Pages.h2h.after = () => bindParams("#/h2h");

Pages.polls = (q) => {
  const S = stats(); const ys = Object.keys(S.rankKeys).map(Number).sort((a, b) => b - a); if (!ys.length) return `<div class="empty">No rankings yet. Include the Ranking pages when you import a week.</div>`;
  const y = +(q.get("y") || ys[0]); const ks = S.rankKeys[y] || []; const k = +(q.get("k") || ks[ks.length - 1]); const tab = q.get("tab") || "major";
  const rows = S.poll(y, k, tab);
  const tops = {}; ks.forEach(k2 => { const r = S.poll(y, k2)[0]; if (r && r.r === 1) tops[r.t] = (tops[r.t] || 0) + 1; });
  return `<div class="box"><h2>Poll</h2><div class="row">${sel("y", ys.map(x => [x, x]), y)}${sel("k", ks.map(x => { const u = Core.unkey(x); return [x, Core.weekLabel(u.ph, u.wk)]; }), k)}${segBtns("tab", [["major", "Major"], ["minor", "Minor"]], tab)}</div>
  ${rows.length ? pollTable(S, y, k, rows, "pt") : `<div class="empty">No ${tab} poll for that week.</div>`}</div>
  <div class="box"><h2>Weeks at #1 in ${y}</h2><table><tbody>${Object.entries(tops).sort((a, b) => b[1] - a[1]).map(([t, n]) => `<tr><td>${team(t)}</td><td class="n">${n}</td></tr>`).join("")}</tbody></table></div>`;
};
Pages.polls.after = () => { bindParams("#/polls"); bindSeg("#/polls"); };

Pages.post = (q) => {
  const S = stats(); if (!S.games.length) return noData();
  const yrs = [...new Set(S.games.filter(g => g.post).map(g => g.y))].sort((a, b) => b - a);
  if (!yrs.length) return `<div class="empty">No postseason games yet.</div>` + champsBox(S);
  const y = +(q.get("y") || yrs[0]); const gs = S.games.filter(g => g.y === y && g.post);
  const conf = gs.filter(g => g.t === "conf"); const bowls = gs.filter(g => g.t === "bowl");
  const po = lv => gs.filter(g => g.t === "po" && (g.lv || S.levelOf(y, g.a)) === lv);
  const rounds = lv => { const by = {}; po(lv).forEach(g => (by[g.round || "Playoff"] = by[g.round || "Playoff"] || []).push(g)); return Object.entries(by).sort((a, b) => (a[1][0].ri || 0) - (b[1][0].ri || 0)); };
  const champ = lv => S.champs[y] && S.champs[y][lv];
  return `<div class="box"><h2>Postseason</h2><div class="row">${sel("y", yrs.map(x => [x, x]), y)}</div>
    <div class="tiles" style="margin-top:10px">${["FBS", "FCS"].map(lv => `<div class="tile"><span>${lv} champion</span><b style="font-size:15px">${champ(lv) ? team(champ(lv).t) : "—"}</b></div>`).join("")}</div></div>
  ${["FBS", "FCS"].map(lv => po(lv).length ? `<div class="box"><h2>${lv} playoff</h2>${rounds(lv).map(([r, list]) => `<h3>${esc(r)}</h3><div class="games">${list.map(g => gameCard(g)).join("")}</div>`).join("")}</div>` : "").join("")}
  ${conf.length ? `<div class="box"><h2>Conference championships</h2><div class="games">${conf.map(g => gameCard(g)).join("")}</div></div>` : ""}
  ${bowls.length ? `<div class="box"><h2>Bowls</h2><div class="games">${bowls.map(g => gameCard(g)).join("")}</div></div>` : ""}
  ${champsBox(S)}`;
};
Pages.post.after = () => bindParams("#/post");

Pages.records = (q) => {
  const S = stats(); if (!S.games.length) return noData();
  const lv = q.get("lv") || "All"; const okG = g => lv === "All" || (S.levelOf(g.y, g.a) === lv && S.levelOf(g.y, g.h) === lv);
  const G = S.games.filter(okG); const seasons = Object.values(S.ts).filter(r => lv === "All" || r.level === lv);
  const progs = Object.values(S.at).filter(a => lv === "All" || T(a.id).level === lv);
  const top = (arr, f, n) => arr.slice().sort(f).slice(0, n || 10);
  const gl = g => `${team(g.w || g.a)} ${Math.max(g.as, g.hs)}-${Math.min(g.as, g.hs)} ${team(g.l || g.h)} <span class="muted small">${g.y} ${esc(g.label)}</span>`;
  const list = (title, rows) => `<div class="box"><h2>${title}</h2>${rows.length ? `<table><tbody>${rows.join("")}</tbody></table>` : `<div class="empty">—</div>`}</div>`;
  const allStreaks = Object.values(App.teams).map(t => ({ t, s: S.streaks(t.id) })).filter(x => S.at[x.t.id]);
  const ups = G.filter(g => g.w && (g.w === g.a ? g.hr : g.ar)).map(g => ({ g, d: upsetSize(g) })).filter(x => x.d > 0);
  return `<div class="box"><h2>Records</h2>${segBtns("lv", [["All", "All"], ["FBS", "FBS only"], ["FCS", "FCS only"]], lv)}</div>
  <div class="grid g2">
  ${list("Biggest wins", top(G, (a, b) => b.margin - a.margin).map(g => `<tr><td class="n">${g.margin}</td><td>${gl(g)}</td></tr>`))}
  ${list("Highest scoring", top(G, (a, b) => (b.as + b.hs) - (a.as + a.hs)).map(g => `<tr><td class="n">${g.as + g.hs}</td><td>${gl(g)}</td></tr>`))}
  ${list("Biggest upsets", top(ups, (a, b) => b.d - a.d).map(x => `<tr><td class="n">${x.d >= 26 ? "UR" : x.d}</td><td>${gl(x.g)} <span class="small">beat #${x.g.w === x.g.a ? x.g.hr : x.g.ar}</span></td></tr>`))}
  ${list("Best seasons", top(seasons.filter(r => r.w + r.l >= 8), (a, b) => b.pct - a.pct || b.w - a.w || (b.rt || 0) - (a.rt || 0)).map(r => `<tr><td>${r.y}</td><td>${team(r.id)}</td><td class="n">${rec(r.w, r.l)}</td><td class="small">${postShort(r)}</td></tr>`))}
  ${list("Highest season ratings", top(seasons.filter(r => r.rt != null), (a, b) => b.rt - a.rt).map(r => `<tr><td>${r.y}</td><td>${team(r.id)}</td><td class="n">${f1(r.rt)}</td><td class="n">${rec(r.w, r.l)}</td></tr>`))}
  ${list("Most points in a season", top(seasons, (a, b) => b.pf - a.pf).map(r => `<tr><td>${r.y}</td><td>${team(r.id)}</td><td class="n">${r.pf}</td><td class="n small muted">${(r.pf / Math.max(1, r.w + r.l + r.tie)).toFixed(1)} ppg</td></tr>`))}
  ${list("Best defenses (season)", top(seasons.filter(r => r.w + r.l >= 8), (a, b) => a.pa / (a.w + a.l + a.tie) - b.pa / (b.w + b.l + b.tie)).map(r => `<tr><td>${r.y}</td><td>${team(r.id)}</td><td class="n">${(r.pa / (r.w + r.l + r.tie)).toFixed(1)} ppg</td></tr>`))}
  ${list("Longest win streaks", top(allStreaks.filter(x => x.s.longestW.length), (a, b) => b.s.longestW.length - a.s.longestW.length).map(x => `<tr><td class="n">${x.s.longestW.length}</td><td>${team(x.t.id)}</td><td>${streakSpan(x.s.longestW)}</td></tr>`))}
  ${list("Longest losing streaks", top(allStreaks.filter(x => x.s.longestL.length), (a, b) => b.s.longestL.length - a.s.longestL.length).map(x => `<tr><td class="n">${x.s.longestL.length}</td><td>${team(x.t.id)}</td><td>${streakSpan(x.s.longestL)}</td></tr>`))}
  ${list("Best all-time win %", top(progs.filter(a => a.w + a.l >= 10), (a, b) => b.pct - a.pct).map(a => `<tr><td>${team(a.id)}</td><td class="n">${rec(a.w, a.l)}</td><td class="n">${pct(a.pct)}</td></tr>`))}
  ${list("Most national titles", top(progs.filter(a => a.champs), (a, b) => b.champs - a.champs).map(a => `<tr><td>${team(a.id)}</td><td class="n">${a.champs}</td></tr>`))}
  ${list("Most conference titles", top(progs.filter(a => a.confTitles), (a, b) => b.confTitles - a.confTitles).map(a => `<tr><td>${team(a.id)}</td><td class="n">${a.confTitles}</td></tr>`))}
  ${list("Most weeks at #1", top(progs.filter(a => a.weeksTop), (a, b) => b.weeksTop - a.weeksTop).map(a => `<tr><td>${team(a.id)}</td><td class="n">${a.weeksTop}</td></tr>`))}
  ${list("Shutouts", top(G.filter(g => Math.min(g.as, g.hs) === 0), (a, b) => b.margin - a.margin, 12).map(g => `<tr><td>${gl(g)}</td></tr>`))}
  </div>`;
};
Pages.records.after = () => bindSeg("#/records");

// ---------- Import ----------
Pages.import = () => {
  const P = App.pending;
  if (P && P.batch) return reviewPage(P.batch);
  return `<div class="box"><h2>Import a week</h2>
    <p>Select all the screenshots for <b>one week</b> at once:</p>
    <ul class="small"><li><b>Regular season:</b> every Schedule page for that week (the app ignores a repeated last page).</li><li><b>Conference championships / postseason:</b> every Postseason page, including the brackets.</li><li><b>Plus the 3 Ranking pages</b> (Major), which give the year and double-check the records.</li></ul>
    <label class="drop" id="drop"><input type="file" id="files" accept="image/*" multiple hidden><div style="font:14px var(--px)">Choose screenshots</div><div class="small muted">Nothing leaves your phone. The app reads the screenshots itself.</div></label>
    <div id="prog"></div></div>
    ${teamsStatus()}`;
};
Pages.import.after = () => {
  const inp = $("#files"); if (!inp) return bindReview();
  inp.addEventListener("change", () => runImport([...inp.files]));
};
async function fileToImageData(file) {
  let bmp; try { bmp = await createImageBitmap(file, { colorSpaceConversion: "none" }); } catch (e) { bmp = await new Promise((res, rej) => { const im = new Image(); im.onload = () => res(im); im.onerror = rej; im.src = URL.createObjectURL(file); }); }
  const c = document.createElement("canvas"); c.width = bmp.width; c.height = bmp.height; const x = c.getContext("2d", { willReadFrequently: true }); x.drawImage(bmp, 0, 0);
  return x.getImageData(0, 0, c.width, c.height);
}
async function runImport(files) {
  if (!files.length) return;
  const prog = $("#prog"); prog.innerHTML = `<div class="bar"><i></i></div><div class="small muted" id="pt"></div>`;
  const parsed = [];
  for (let i = 0; i < files.length; i++) {
    $("#pt").textContent = `Reading ${i + 1} of ${files.length}…`; prog.querySelector("i").style.width = (100 * i / files.length) + "%";
    await new Promise(r => setTimeout(r, 15));
    try { const img = await fileToImageData(files[i]); const r = RBScreen.parse(img, self.RBFONT); r.file = files[i].name; delete r.panel; parsed.push(r); }
    catch (e) { parsed.push({ kind: "unknown", file: files[i].name, error: "Couldn't open image (" + e.message + ")" }); }
  }
  const last = App.db.batches[App.db.batches.length - 1];
  const batch = Core.buildBatch(App.db, App.teams, parsed, {});
  if (!batch.year && last) batch.year = last.y;
  App.pending = { batch, parsed };
  render();
}
function issuesOf(b) {
  const out = b.issues.filter(i => !/Unknown team|Couldn't read a game|Low confidence|Same team/.test(i.msg));
  b.games.forEach(g => { if (g.bad || !g.a || !g.h) out.push({ level: "error", msg: `Game needs fixing: "${g.raw}"`, gi: g.i }); else if (g.a === g.h) out.push({ level: "error", msg: `Same team twice: "${g.raw}"`, gi: g.i }); else if (g.unsure) out.push({ level: "warn", msg: `Check this one: "${g.raw}"`, gi: g.i }); });
  if (b.ranks) for (const tab in b.ranks) b.ranks[tab].forEach(r => { if (!r.t) out.push({ level: "error", msg: `Unknown ranked team "${r.name}" (#${r.r})` }); });
  return out;
}
function reviewPage(b) {
  const iss = issuesOf(b); const errs = iss.filter(i => i.level === "error").length;
  const u = Core.unkey(b.k || 0); const flagged = new Set(iss.filter(i => i.gi != null).map(i => i.gi));
  const already = b.year ? App.db.games.filter(g => g.y === b.year && Core.key(g.ph, g.wk) === b.k).length : 0;
  const codes = Object.values(App.teams).filter(t => t.active).sort((a, c) => a.code.localeCompare(c.code));
  const gameRow = g => `<tr class="${flagged.has(g.i) ? "hl" : ""}"><td><input class="cd ${g.a ? "" : "bad"}" list="codes" data-g="${g.i}" data-f="a" value="${esc(g.a ? T(g.a).code : (g.at || ""))}"></td><td><input class="sc" type="number" inputmode="numeric" data-g="${g.i}" data-f="as" value="${g.as ?? ""}"></td><td><input class="sc" type="number" inputmode="numeric" data-g="${g.i}" data-f="hs" value="${g.hs ?? ""}"></td><td><input class="cd ${g.h ? "" : "bad"}" list="codes" data-g="${g.i}" data-f="h" value="${esc(g.h ? T(g.h).code : (g.ht || ""))}"></td><td class="small muted">${g.neutral ? "N" : "@ home"} · ${esc(g.title || g.type)}</td><td class="small muted hide-sm">${esc(g.raw)}</td></tr>`;
  const order = b.games.slice().sort((x, y) => (flagged.has(y.i) ? 1 : 0) - (flagged.has(x.i) ? 1 : 0));
  return `<div class="box"><h2>Review import</h2>
    <div class="row"><label>Year <input type="number" id="ry" value="${b.year || ""}" style="width:90px"></label><b style="font:14px var(--px)">${esc(Core.weekLabel(u.ph, u.wk))}</b></div>
    <div class="tiles" style="margin-top:10px"><div class="tile"><b>${b.games.length}</b><span>games read</span></div><div class="tile"><b>${b.ranks && b.ranks.major ? b.ranks.major.length : 0}</b><span>ranked teams</span></div><div class="tile"><b>${b.files}</b><span>screenshots</span></div>
    ${b.checks ? `<div class="tile"><b class="${b.checks.bad.length ? "l" : "w"}">${b.checks.ok}/${b.checks.ok + b.checks.bad.length}</b><span>poll records match games</span></div>` : ""}</div>
    ${already ? `<p class="small" style="color:var(--warn)">You already saved ${already} games for this week. Saving replaces matching games.</p>` : ""}
    ${iss.length ? `<h3>Needs a look (${iss.length})</h3><ul class="issues small">${iss.map(i => `<li class="${i.level}">${esc(i.msg)}</li>`).join("")}</ul>` : `<p class="w">Everything read cleanly.</p>`}
    ${b.checks && b.checks.bad.length ? `<details><summary>Poll records that don't match saved games (${b.checks.bad.length})</summary><p class="small muted">Usually means an earlier week hasn't been imported yet.</p><table class="small"><tbody>${b.checks.bad.map(x => `<tr><td>${esc(x.name)}</td><td>poll ${x.poll}</td><td>games ${x.games}</td></tr>`).join("")}</tbody></table></details>` : ""}
    <div class="row" style="margin-top:12px"><button class="btn gold" id="saveB" ${b.year && b.k != null ? "" : "disabled"}>Save week</button>${b.k == null ? `<span class="small" style="color:var(--err)">No Schedule or Postseason pages found: add them with the rankings.</span>` : ""}<button class="btn" id="cancelB">Cancel</button>${errs ? `<span class="small" style="color:var(--err)">${errs} problem${errs > 1 ? "s" : ""}: lines still unreadable are skipped.</span>` : ""}</div></div>
    <div class="box"><h2>Games</h2><p class="small muted">Away on the left, home on the right. Edit any code or score; flagged lines are listed first.</p>
    <datalist id="codes">${codes.map(t => `<option value="${esc(t.code)}">${esc(t.name)}</option>`).join("")}</datalist>
    <div class="scroll"><table><thead><tr><th>Away</th><th></th><th></th><th>Home</th><th></th><th class="hide-sm">Read as</th></tr></thead><tbody>${order.map(gameRow).join("")}</tbody></table></div></div>
    ${b.ranks ? Object.keys(b.ranks).map(tab => `<div class="box"><h2>${tab === "major" ? "Major" : "Minor"} rankings</h2><div class="scroll"><table><tbody>${b.ranks[tab].map((r, i) => `<tr class="${r.t ? "" : "hl"}"><td class="n rk">${r.r}</td><td><input class="cd ${r.t ? "" : "bad"}" list="codes" data-r="${tab}|${i}" value="${esc(r.t ? T(r.t).code : "")}" placeholder="code"></td><td class="small">${esc(r.name)}</td><td class="n">${rec(r.w, r.l)}</td></tr>`).join("")}</tbody></table></div></div>`).join("") : ""}`;
}
function bindReview() {
  const b = App.pending && App.pending.batch; if (!b) return;
  const R = Core.resolver(App.db, App.teams);
  document.querySelectorAll("[data-g]").forEach(el => el.addEventListener("change", () => {
    const g = b.games[+el.dataset.g]; const f = el.dataset.f;
    if (f === "a" || f === "h") { g[f] = R.code(el.value); el.classList.toggle("bad", !g[f]); }
    else g[f] = el.value === "" ? null : +el.value;
    if (g.a && g.h && Number.isFinite(g.as) && Number.isFinite(g.hs)) { g.bad = false; g.unsure = 0; }
  }));
  document.querySelectorAll("[data-r]").forEach(el => el.addEventListener("change", () => { const [tab, i] = el.dataset.r.split("|"); const r = b.ranks[tab][+i]; r.t = R.code(el.value); el.classList.toggle("bad", !r.t); }));
  $("#ry").addEventListener("input", e => { b.year = +e.target.value || null; $("#saveB").disabled = !b.year || b.k == null; });
  $("#cancelB").addEventListener("click", () => { App.pending = null; render(); });
  $("#saveB").addEventListener("click", async () => {
    const res = Core.commit(App.db, App.teams, b); await save(); App.pending = null;
    toast(`Saved: ${res.added} new, ${res.replaced} replaced${res.dupes ? ", " + res.dupes + " already had" : ""}.`); location.hash = "#/";
  });
}

// ---------- Data ----------
Pages.data = () => {
  const r = App.teamReport || {}; const orph = App.db.reg.filter(x => !App.teams[x.id] || !App.teams[x.id].active);
  const actives = Object.values(App.teams).filter(t => t.active).sort((a, b) => a.name.localeCompare(b.name));
  return `<div class="box"><h2>Teams file</h2><p class="small">${esc(App.sheetStatus)} ${actives.length} active teams, ${actives.filter(t => t.colorsSet).length} with uniform colors.</p>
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
  $("#wipe").addEventListener("click", async () => { if (!confirm("Delete every game and poll?")) return; const reg = App.db.reg, nextId = App.db.nextId, sheet = App.db.sheet; App.db = Core.emptyDB(); Object.assign(App.db, { reg, nextId, sheet }); await save(); render(); });
};

// ---------- Router ----------
const NAV = [["#/", "Home"], ["#/standings", "Standings"], ["#/teams", "Teams"], ["#/polls", "Polls"], ["#/post", "Postseason"], ["#/records", "Records"], ["#/h2h", "Compare"], ["#/week", "Results"], ["#/import", "Import"], ["#/data", "Data"]];
function render(keepScroll) {
  const h = location.hash || "#/"; const [path, qs] = h.split("?"); const q = new URLSearchParams(qs || "");
  const parts = path.replace(/^#\/?/, "").split("/"); const name = parts[0] || "home"; const arg = parts[1];
  const page = Pages[name] || Pages.home;
  $("#nav").innerHTML = NAV.map(([href, lab]) => `<a class="tab" href="${href}" ${(href === "#/" ? name === "home" : href.slice(2) === name) ? 'aria-current="page"' : ""}>${lab}</a>`).join("");
  try { $("#main").innerHTML = page(q, arg); if (page.after) page.after(q, arg); }
  catch (e) { console.error(e); $("#main").innerHTML = `<div class="box"><h2>Something broke</h2><pre class="small" style="white-space:pre-wrap">${esc(e.stack || e)}</pre></div>`; }
  if (!keepScroll) window.scrollTo(0, 0);
}
window.addEventListener("hashchange", () => render());
(async function boot() {
  try { App.db = (await Store.get("db")) || Core.emptyDB(); } catch (e) { App.db = Core.emptyDB(); }
  try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist(); } catch (e) {}
  await loadTeams();
  render();
  if ("serviceWorker" in navigator && location.protocol === "https:") navigator.serviceWorker.register("sw.js").catch(() => {});
})();
