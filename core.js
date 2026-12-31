/* League Ledger core: teams, import batches, and every stat. No DOM in here. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.Core = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";
  const PH = { R: 0, S: 100, P: 200 };
  const key = (ph, wk) => PH[ph] + wk;
  const unkey = k => k >= 200 ? { ph: "P", wk: k - 200 } : k >= 100 ? { ph: "S", wk: k - 100 } : { ph: "R", wk: k };
  function weekLabel(ph, wk, short) {
    if (ph === "R") return short ? "Wk " + wk : "Week " + wk;
    if (ph === "S") return short ? (wk === 1 ? "CCG" : "SE" + wk) : (wk === 1 ? "Conference championships" : "Season end " + wk);
    return short ? "PS" + wk : "Postseason " + wk;
  }
  const norm = s => String(s || "").toUpperCase().replace(/[’'`]/g, "'").replace(/\s+/g, " ").trim();
  const squash = s => norm(s).replace(/[^A-Z0-9]/g, "");
  const hex = v => { const s = (typeof v === "number" ? String(Math.round(v)).padStart(6, "0") : String(v || "")).replace(/[^0-9a-f]/gi, "").toUpperCase(); return s.length === 6 ? s : null; };
  const NEUTRAL = ["5B6B82", "C7CFDB"];
  const SCREEN_CODES = { JK: "JYN", COR: "CORBAN" }; // Jadyn, Corban

  // ---------- Teams from uniforms.xlsx rows (array of objects keyed by header) ----------
  function teamsFromRows(rows) {
    const out = [];
    for (const r of rows) {
      const name = String(r["Team Name"] || "").trim(), code = String(r["Team Code"] || "").trim();
      if (!name || !code) continue;
      const jer = hex(r["Home Jersey"]), sle = hex(r["Home Sleeve"]), pan = hex(r["Home Pants"]);
      const unset = !jer || (jer === "FFFFFF" && (sle || "FFFFFF") === "FFFFFF" && (pan || "FFFFFF") === "FFFFFF");
      // Primary = home jersey. Color A = sleeve (else pants, else stripe). Color B = stripe (else logo, sock high,
      // sock low, else white). With no uniform: Palette 1 / 2 / 3. With neither: neutral.
      const H = f => hex(r["Home " + f]); const p1 = hex(r["Palette 1"]), p2 = hex(r["Palette 2"]), p3 = hex(r["Palette 3"]);
      let c1, c2, c3, src;
      if (!unset) {
        src = "uniform"; c1 = jer;
        c2 = ["Sleeve", "Pants", "Stripe"].map(H).find(c => c && c !== c1) || null;
        c3 = ["Stripe", "Logo", "Sock High", "Sock Low"].map(H).find(c => c && c !== c1 && c !== c2) || "FFFFFF";
      } else if (p1) { src = "palette"; c1 = p1; c2 = p2 || null; c3 = p3 || null; }
      else { src = "neutral"; c1 = NEUTRAL[0]; c2 = NEUTRAL[1]; c3 = null; }
      if (!c2 || c2 === c1) c2 = c1 === "FFFFFF" ? "1F2937" : "FFFFFF";
      const uniq = a => [...new Set(a.filter(Boolean))];
      const pal = uniq([1, 2, 3, 4, 5, 6, 7, 8, 9].map(i => hex(r["Palette " + i])));
      const uni = unset ? [] : uniq(["Jersey", "Sleeve", "Pants", "Stripe", "Logo", "Helmet", "Mask", "Sock High", "Sock Low"].map(H));
      out.push({ name, code, conf: String(r["Conference"] || "").trim() || "Independent", level: /FCS/i.test(r["Level"]) ? "FCS" : "FBS", c1, c2, c3, pal, uni, colorsSet: src !== "neutral", colorSrc: src });
    }
    return out;
  }

  // ---------- Database shape ----------
  function emptyDB() { return { v: 1, reg: [], nextId: 1, games: [], ranks: {}, ts: {}, brackets: {}, batches: [], sheet: [] }; }

  // Match the current sheet onto permanent IDs: code first, then name.
  function syncTeams(db, sheet) {
    const report = { added: [], renamed: [], recoded: [], orphans: [] };
    const used = new Set(); const byId = {};
    for (const t of sheet) {
      let r = db.reg.find(r => !used.has(r.id) && norm(r.code) === norm(t.code));
      if (r) { if (norm(r.name) !== norm(t.name)) { report.renamed.push(r.name + " → " + t.name); r.names = [...new Set([...(r.names || [r.name]), t.name])]; r.name = t.name; } }
      else {
        r = db.reg.find(r => !used.has(r.id) && norm(r.name) === norm(t.name));
        if (r) { report.recoded.push(r.code + " → " + t.code + " (" + t.name + ")"); r.codes = [...new Set([...(r.codes || [r.code]), t.code])]; r.code = t.code; }
        else { r = { id: "t" + db.nextId++, code: t.code, name: t.name, codes: [t.code], names: [t.name] }; db.reg.push(r); report.added.push(t.name); }
      }
      used.add(r.id); byId[r.id] = { ...t, id: r.id, active: true };
    }
    for (const r of db.reg) if (!used.has(r.id)) { report.orphans.push(r.name); byId[r.id] = { id: r.id, name: r.name, code: r.code, conf: "—", level: "FBS", c1: NEUTRAL[0], c2: NEUTRAL[1], colorsSet: false, active: false }; }
    db.sheet = sheet;
    return { teams: byId, report };
  }

  // ---------- Resolving screen text to teams ----------
  function resolver(db, teams) {
    const list = Object.values(teams);
    const byCode = {}, byName = {}, bySq = {};
    for (const t of list) if (t.active) { byCode[norm(t.code)] = t.id; byName[norm(t.name)] = t.id; bySq[squash(t.name)] = t.id; }
    // Codes the game shows that differ from uniforms.xlsx (screen code -> file code).
    for (const [scr, file] of Object.entries(SCREEN_CODES)) { const t = list.find(t => t.active && norm(t.code) === file); if (t && !byCode[scr]) byCode[scr] = t.id; }
    for (const r of db.reg) { for (const c of r.codes || [r.code]) if (!byCode[norm(c)]) byCode[norm(c)] = r.id; for (const n of r.names || [r.name]) if (!byName[norm(n)]) byName[norm(n)] = r.id; }
    const lev = (a, b) => { const m = a.length, n = b.length; if (Math.abs(m - n) > 2) return 9; const d = Array.from({ length: m + 1 }, (_, i) => [i]); for (let j = 1; j <= n; j++) d[0][j] = j; for (let i = 1; i <= m; i++) for (let j = 1; j <= n; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); return d[m][n]; };
    return {
      code(s) { const k = norm(s); if (byCode[k]) return byCode[k]; const sq = k.replace(/[^A-Z0-9]/g, ""); const hit = Object.keys(byCode).filter(c => c.replace(/[^A-Z0-9]/g, "") === sq); return hit.length === 1 ? byCode[hit[0]] : null; },
      name(s) {
        const k = norm(s); if (byName[k]) return byName[k]; const sq = squash(s); if (bySq[sq]) return bySq[sq];
        if (sq.length >= 6) { const pre = Object.keys(bySq).filter(n => n.startsWith(sq)); if (pre.length === 1) return bySq[pre[0]]; }
        const near = Object.keys(bySq).filter(n => lev(n, sq) <= 1); return near.length === 1 ? bySq[near[0]] : null;
      },
      any(s) { return this.code(s) || this.name(s); },
      // Best guesses for screen text that matches no code: prefix, initials, letters-in-order, one-letter-off.
      guess(s, exclude) {
        const k = norm(s).replace(/[^A-Z0-9]/g, ""); if (k.length < 2) return [];
        const sub = (a, b) => { let i = 0; for (const ch of b) if (ch === a[i]) i++; return i === a.length; };
        const out = [];
        for (const t of list) {
          if (!t.active || (exclude && exclude.has(t.id))) continue;
          const c = norm(t.code).replace(/[^A-Z0-9]/g, ""), n = squash(t.name), ini = norm(t.name).split(/[\s.]+/).filter(Boolean).map(w => w[0]).join("");
          let sc = 0;
          if (c.startsWith(k) || (k.startsWith(c) && c.length >= 2)) sc = Math.max(sc, 5);
          if (ini === k) sc = Math.max(sc, 5);
          if (n.startsWith(k)) sc = Math.max(sc, 4);
          if (c[0] === k[0] && sub(k, c)) sc = Math.max(sc, 3);
          if (n[0] === k[0] && sub(k, n)) sc = Math.max(sc, 3);
          if (c.length === k.length && lev(c, k) <= 1) sc = Math.max(sc, 2);
          if (sc) out.push({ id: t.id, sc });
        }
        return out.sort((a, b) => b.sc - a.sc);
      }
    };
  }

  // ---------- Build an import batch from parsed screens ----------
  function buildBatch(db, teams, parsed, opts) {
    opts = opts || {};
    const R = resolver(db, teams); const issues = []; const warn = m => issues.push({ level: "warn", msg: m }); const err = m => issues.push({ level: "error", msg: m });
    const unknown = parsed.filter(p => p.kind === "unknown");
    unknown.forEach(p => warn((p.file ? p.file + ": " : "") + (p.error || "Unrecognized screenshot") + " (skipped)"));
    const rankScreens = parsed.filter(p => p.kind === "rankings");
    const weekScreens = parsed.filter(p => ["schedule", "titled", "bracket"].includes(p.kind));
    const groups = {}; weekScreens.forEach(p => { const k = key(p.phase, p.week); (groups[k] = groups[k] || []).push(p); });
    const gk = Object.keys(groups).map(Number);
    if (gk.length > 1) err("These screenshots are from more than one week (" + gk.map(k => { const u = unkey(k); return weekLabel(u.ph, u.wk); }).join(", ") + "). Upload one week at a time.");
    let k = gk.length ? gk[0] : null;
    if (k === null && opts.key != null) k = opts.key;
    // Year
    const years = new Set(rankScreens.map(p => p.year)); weekScreens.forEach(p => (p.games || []).forEach(g => g.year && years.add(g.year)));
    let year = opts.year || (years.size === 1 ? [...years][0] : null);
    if (years.size > 1) err("Screenshots show different years: " + [...years].join(", "));
    if (!year) warn("No year on these screenshots (rankings pages show it). Pick the year below.");
    // Pages
    const pages = {};
    for (const p of weekScreens) { const t = p.kind === "schedule" ? "schedule" : "post"; pages[t] = pages[t] || { total: p.pages, seen: {} }; if (pages[t].seen[p.page]) pages[t].seen[p.page].dup = true; pages[t].seen[p.page] = p; pages[t].total = Math.max(pages[t].total, p.pages); }
    const missing = [];
    for (const t in pages) for (let i = 1; i <= pages[t].total; i++) if (!pages[t].seen[i]) missing.push(i);
    if (missing.length) warn("Missing page" + (missing.length > 1 ? "s " : " ") + missing.join(", ") + " of " + Object.values(pages)[0].total + ".");
    const dups = weekScreens.filter(p => p.dup).length; if (dups) warn(dups + " duplicate page" + (dups > 1 ? "s" : "") + " ignored.");
    const uk = k === null ? { ph: "R", wk: 0 } : unkey(k);
    // Rankings
    let ranks = null, rankTab = null;
    if (rankScreens.length) {
      const tabs = new Set(rankScreens.map(p => p.tab)); rankTab = tabs.size === 1 ? [...tabs][0] : "major";
      if (tabs.size > 1) warn("Got both Major and Minor ranking pages; using each separately.");
      ranks = {};
      for (const p of rankScreens) for (const r of p.ranks) {
        const id = R.name(r.name);
        const row = { r: r.rank, prev: r.prev, name: r.name, t: id, w: r.w, l: r.l, unsure: r.unsure };
        (ranks[p.tab] = ranks[p.tab] || {})[r.rank] = row;
      }
      for (const tab in ranks) {
        const rs = Object.values(ranks[tab]).sort((a, b) => a.r - b.r); ranks[tab] = rs;
        const max = rs.length ? rs[rs.length - 1].r : 0; const gaps = []; for (let i = 1; i <= max; i++) if (!ranks[tab].find(x => x.r === i)) gaps.push(i);
        if (gaps.length) warn("Rankings (" + tab + ") are missing rank" + (gaps.length > 1 ? "s " : " ") + gaps.join(", ") + ".");
      }
    }
    // Games
    const games = [];
    const push = (g, raw) => { g.raw = raw; games.push(g); };
    const brackets = {};
    for (const p of weekScreens) {
      if (p.dup) continue;
      if (p.kind === "schedule") for (const [gi, g] of p.games.entries()) {
        if (g.bad) { push({ ph: uk.ph, wk: uk.wk, a: null, h: null, as: null, hs: null, type: "reg", neutral: false, bad: true }, g.raw); continue; }
        push({ ph: uk.ph, wk: uk.wk, a: R.code(g.away), h: R.code(g.home), at: g.away, ht: g.home, as: g.as, hs: g.hs, type: uk.ph === "R" ? "reg" : "post", neutral: false, unsure: g.unsure, me: p.page === 1 && gi === 0 ? 1 : 0 }, g.raw);
      }
      if (p.kind === "titled") for (const g of p.games) {
        if (g.bad) { push({ ph: uk.ph, wk: uk.wk, a: null, h: null, type: "post", bad: true, title: g.title }, g.raw); continue; }
        const a = R.any(g.away), h = R.any(g.home); const atHome = g.atHome ? R.any(g.atHome) : null;
        let neutral = !g.atHome; let A = a, H = h, as = g.as, hs = g.hs;
        if (atHome && atHome === a) { A = h; H = a; as = g.hs; hs = g.as; }
        push({ ph: uk.ph, wk: uk.wk, a: A, h: H, at: atHome === a ? g.home : g.away, ht: atHome === a ? g.away : g.home, as, hs, neutral, title: titleCase(g.title), loc: g.loc, type: uk.ph === "S" ? "conf" : "bowl", unsure: g.unsure }, g.raw);
      }
      if (p.kind === "bracket") {
        for (const g of p.games) {
          const t = R.code(g.away), b = R.code(g.home);
          push({ ph: uk.ph, wk: uk.wk, a: t, h: b, at: g.away, ht: g.home, as: g.as, hs: g.hs, neutral: true, type: "po", r1: true, slotTop: true, unsure: g.unsure }, `${g.away} ${g.as} ${g.hs} ${g.home}`);
        }
        for (const pr of p.pairs || []) { const t = R.code(pr.top), b = R.code(pr.bottom); const lvl = (teams[t] || teams[b] || {}).level || "FBS"; const br = brackets[lvl] = brackets[lvl] || { r1: [], teams: [], labels: {} }; [t, b].forEach(x => x && br.teams.push(x)); if (pr.label && t && b) br.labels[[t, b].sort().join("|")] = titleCase(pr.label); }
        for (const g of p.games) { const t = R.code(g.away), b = R.code(g.home); const lvl = (teams[t] || teams[b] || {}).level || "FBS"; const br = brackets[lvl] = brackets[lvl] || { r1: [], teams: [], labels: {} }; [t, b].forEach(x => { if (x) { br.teams.push(x); br.r1.push(x); } }); }
      }
    }
    for (const l in brackets) { brackets[l].teams = [...new Set(brackets[l].teams)]; brackets[l].r1 = [...new Set(brackets[l].r1)]; }
    // Bracket shape: each bracket page's boxes with positions, codes resolved to team ids ("-" = empty slot).
    for (const p of weekScreens.filter(p => p.kind === "bracket" && p.boxes)) {
      const items = p.boxes.map(b => ({ t: b.t, id: b.t === "-" ? null : R.code(b.t), cx: b.cx, cy: b.cy }));
      const lv = {}; items.forEach(i => { if (i.id && teams[i.id]) lv[teams[i.id].level] = (lv[teams[i.id].level] || 0) + 1; });
      const l = Object.entries(lv).sort((a, b) => b[1] - a[1])[0]; if (!l) continue;
      const br = brackets[l[0]] = brackets[l[0]] || { r1: [], teams: [], labels: {} };
      const lay = br.layout = br.layout || { wk: p.week, pages: [] };
      lay.pages.push({ page: p.page, mid: p.mid, pw: p.pw, items }); lay.pages.sort((a, b) => a.page - b.page);
    }
    // Postseason classification needs the year's bracket (this upload plus anything saved).
    const yb = mergeBrackets((db.brackets || {})[year] || {}, brackets);
    const inBracket = id => Object.keys(yb).find(l => yb[l].teams.includes(id));
    for (const g of games) {
      if (g.bad || !g.a || !g.h) continue;
      if (g.type === "bowl" && inBracket(g.a) && inBracket(g.a) === inBracket(g.h)) g.type = "po";
      if (g.type === "po") {
        g.level = inBracket(g.a) || inBracket(g.h) || (teams[g.a] || {}).level;
        const lab = yb[g.level] && yb[g.level].labels[[g.a, g.h].sort().join("|")]; if (lab && !g.title) g.title = lab;
        if (g.r1 && g.level === "FBS" && year) {
          // Higher seed hosts the first round: use the latest major rankings before this week.
          const seedR = seedRanks(db, year, k, ranks);
          const ra = seedR[g.a] || 99, rh = seedR[g.h] || 99;
          if (ra === 99 && rh === 99) g.neutral = true; else { g.neutral = false; if (ra < rh) { [g.a, g.h] = [g.h, g.a]; [g.as, g.hs] = [g.hs, g.as]; [g.at, g.ht] = [g.ht, g.at]; } }
        }
        delete g.r1; delete g.slotTop;
      }
    }
    // Unknown codes: use a guess when exactly one team fits best and isn't already playing this week.
    const placed = new Set(); games.forEach(g => { if (g.a) placed.add(g.a); if (g.h) placed.add(g.h); });
    for (const g of games) for (const side of ["a", "h"]) {
      const txt = side === "a" ? g.at : g.ht; if (g.bad || g[side] || !txt) continue;
      const gs = R.guess(txt, placed); g["opts_" + side] = gs.slice(0, 6).map(x => x.id);
      if (gs.length && (gs.length === 1 || gs[0].sc > gs[1].sc)) { g[side] = gs[0].id; g.guessed = (g.guessed || []).concat(side); placed.add(gs[0].id); }
    }
    // Issues per game
    games.forEach((g, i) => {
      g.i = i;
      if (g.bad) err(`Couldn't read a game line: "${g.raw}"`);
      else if (!g.a || !g.h) err(`Unknown team in "${g.raw}"`);
      else if (g.guessed) warn(`Guessed ${g.guessed.map(sd => (sd === "a" ? g.at : g.ht) + " = " + (teams[g[sd]] || {}).name).join(", ")} in "${g.raw}"`);
      else if (g.unsure) warn(`Low confidence reading "${g.raw}" — check it.`);
      if (g.a && g.h && g.a === g.h) err(`Same team on both sides: "${g.raw}"`);
    });
    if (ranks) for (const tab in ranks) ranks[tab].forEach(r => { if (!r.t) err(`Unknown team in rankings: "${r.name}"`); });
    const batch = { year, k, ph: uk.ph, wk: uk.wk, games, ranks, rankTab, brackets, issues, files: parsed.length };
    if (year && ranks && ranks.major) batch.checks = checkRecords(db, batch);
    return batch;
  }
  // Many weeks at once. Week pages say which week they are; ranking pages don't, so each one goes to the
  // week whose records (through that week) match its W-L column best. Weeks are built in order on a scratch copy.
  function buildMany(db, teams, parsed, opts) {
    opts = opts || {};
    const order = parsed.map((p, i) => ({ p, i }));
    const weekOf = p => ["schedule", "titled", "bracket"].includes(p.kind) ? key(p.phase, p.week) : null;
    const ks = [...new Set(parsed.map(weekOf).filter(k => k != null))].sort((a, b) => a - b);
    const rk = order.filter(o => o.p.kind === "rankings"); const other = order.filter(o => o.p.kind === "unknown");
    const years = [...new Set(rk.map(o => o.p.year).filter(Boolean))];
    const issues = [];
    if (years.length > 1) issues.push({ level: "error", msg: "These ranking pages are from more than one season (" + years.join(", ") + "). Import one season at a time." });
    const year = opts.year || (years.length ? Math.max(...years) : null);
    const scratch = JSON.parse(JSON.stringify(db));
    const batches = []; const assigned = new Map();
    const recThrough = (k) => { const m = {}; for (const g of scratch.games) if (g.y === year && key(g.ph, g.wk) <= k && g.as !== g.hs) { const w = g.as > g.hs ? g.a : g.h, l = w === g.a ? g.h : g.a; (m[w] = m[w] || [0, 0])[0]++; (m[l] = m[l] || [0, 0])[1]++; } return m; };
    const R = resolver(db, teams);
    const score = (p, rec) => p.ranks.reduce((s, r) => { const id = R.name(r.name); const c = (id && rec[id]) || [0, 0]; return s + (c[0] === r.w && c[1] === r.l ? 1 : 0); }, 0);
    // Rankings not matched to any week in this upload (e.g. only rankings sent) are kept for the last week.
    for (const k of ks) {
      const screens = order.filter(o => weekOf(o.p) === k);
      const b = buildBatch(scratch, teams, screens.map(o => o.p), { year });
      if (!b.year) b.year = year;
      batches.push({ b, screens });
      if (b.year) commit(scratch, teams, b);
      const rec = recThrough(k);
      for (const o of rk) { if (o.p.forceK != null && ks.includes(o.p.forceK)) { if (o.p.forceK === k) assigned.set(o, { k, sc: score(o.p, rec), dist: 0 }); continue; } const sc = score(o.p, rec); const cur = assigned.get(o); const dist = Math.min(...screens.map(s => Math.abs(s.i - o.i)));
        if (!cur || sc > cur.sc || (sc === cur.sc && dist < cur.dist)) assigned.set(o, { k, sc, dist }); }
    }
    // Rebuild each week with its ranking pages (on a fresh scratch copy, in order, so postseason seeding sees earlier polls).
    const scratch2 = JSON.parse(JSON.stringify(db)); const out = [];
    for (const { screens } of batches) {
      const k = weekOf(screens[0].p); const mine = rk.filter(o => assigned.get(o) && assigned.get(o).k === k);
      const b = buildBatch(scratch2, teams, [...screens, ...mine].map(o => o.p), { year });
      if (!b.year) b.year = year;
      b.rankFit = mine.map(o => ({ file: o.p.file, sc: assigned.get(o).sc, n: o.p.ranks.length }));
      if (b.year) commit(scratch2, teams, b);
      out.push(b);
    }
    if (!ks.length && rk.length) issues.push({ level: "error", msg: "Only ranking pages here. Add the Schedule (or Postseason) pages for the same week." });
    other.forEach(o => issues.push({ level: "warn", msg: (o.p.file ? o.p.file + ": " : "") + (o.p.error || "Not a schedule, postseason or ranking screen") + " (skipped)" }));
    return { year, batches: out, issues, files: parsed.length };
  }
  // A pile from many sessions, maybe several seasons. Screens are put in capture order (file times when
  // they're usable, else file names), split into sessions at gaps of 3+ minutes (or at week changes),
  // and each session gets a season from its ranking pages; sessions without one borrow from neighbours,
  // counting a new season when the week number drops (postseason -> week 1).
  // Second opinion from file names (2027-W5-3.png etc.): what each screenshot should be, checked against what was read.
  function fileChecks(parsed) {
    const out = []; const wl = (ph, wk) => weekLabel(ph, wk); const say = (lvl, f, msg) => out.push({ level: lvl, msg: f + ": " + msg, file: f });
    const groups = {};
    for (const p of parsed) {
      const n = p.fn; if (!n) continue; const f = p.file;
      const what = n.rank ? `${n.y} ${wl(n.ph, n.wk)} ranking page ${n.page}` : `${n.y} ${wl(n.ph, n.wk)} page ${n.page}`;
      const g = groups[n.y + "|" + n.ph + "|" + n.wk] = groups[n.y + "|" + n.ph + "|" + n.wk] || { n, pages: new Set(), total: null, ranks: new Set(), files: [] };
      g.files.push(f);
      if (n.rank) g.ranks.add(n.page); else g.pages.add(n.page);
      if (p.kind === "unknown") { say("error", f, `${what}: ${p.error || "couldn't read it"}. Its games are missing until it's re-taken or fixed by hand.`); continue; }
      if (p.fromName) say("warn", f, `the header was covered or blurry, so the file name was used (${what}). Check its games.`);
      if (n.rank !== (p.kind === "rankings")) { say("error", f, `named as ${n.rank ? "a ranking page" : "a game page"} but it looks like ${p.kind === "rankings" ? "a ranking page" : "a game page"}. Check the shortcut.`); continue; }
      if (p.kind === "rankings") {
        if (p.year && p.year !== n.y) say("warn", f, `named ${n.y} but the ranking page says ${p.year}.`);
        if (p.ranks && p.ranks.length !== 10) say("warn", f, `read ${p.ranks.length} of 10 ranked teams.`);
        const want = [1, 11, 21][n.page - 1]; if (want && p.ranks && p.ranks[0] && p.ranks[0].rank !== want) say("warn", f, `ranking page ${n.page} should start at #${want} but starts at #${p.ranks[0].rank}.`);
      } else {
        if (!p.fromName && (p.phase !== n.ph || p.week !== n.wk)) say("warn", f, `named ${wl(n.ph, n.wk)} but the screen says ${wl(p.phase, p.week)}. Using the screen.`);
        else if (!p.fromName && p.page !== n.page) say("warn", f, `named page ${n.page} but the screen says page ${p.page}.`);
        if (p.pages) g.total = Math.max(g.total || 0, p.pages);
        const bad = (p.games || []).filter(x => x.bad).length; if (bad) say("warn", f, `${bad} line${bad > 1 ? "s" : ""} couldn't be read.`);
      }
    }
    for (const g of Object.values(groups)) {
      const { n } = g; const pre = `${n.y}-${{ R: "W", S: "SE", P: "PS" }[n.ph]}${n.wk}-`;
      if (g.total) { const miss = []; for (let i = 1; i <= g.total; i++) if (!g.pages.has(i)) miss.push(pre + i); if (miss.length) out.push({ level: "warn", msg: `${n.y} ${wl(n.ph, n.wk)}: missing ${miss.join(", ")} (the screen says ${g.total} pages).` }); }
      if (n.ph !== "P" && g.ranks.size && g.ranks.size < 3) { const miss = [1, 2, 3].filter(i => !g.ranks.has(i)).map(i => pre + "R" + i); out.push({ level: "warn", msg: `${n.y} ${wl(n.ph, n.wk)}: missing ${miss.join(", ")}.` }); }
      if (n.ph === "R" && !g.ranks.size && g.pages.size) out.push({ level: "warn", msg: `${n.y} ${wl(n.ph, n.wk)}: no ranking pages (${pre}R1 to R3).` });
    }
    return out;
  }
  function buildAll(db, teams, parsed) {
    // Named files say their season and, for ranking pages, their week outright.
    parsed.forEach(p => { if (p.fn && p.fn.rank) p.forceK = key(p.fn.ph, p.fn.wk); });
    const allNamed = parsed.length > 0 && parsed.every(p => p.fn);
    const items = parsed.map((p, i) => ({ p, i, t: p.time || 0 }));
    const times = items.map(x => x.t).filter(Boolean); const span = times.length ? Math.max(...times) - Math.min(...times) : 0;
    const useTime = times.length === items.length && new Set(times).size > items.length / 2 && span > 5 * 60e3;
    if (useTime) items.sort((a, b) => a.t - b.t || a.i - b.i);
    const weekOf = p => ["schedule", "titled", "bracket"].includes(p.kind) ? key(p.phase, p.week) : null;
    const sessions = []; let cur = null, last = null;
    for (const it of items) {
      const k = weekOf(it.p);
      const brk = !cur || (useTime ? it.t - last.t > 3 * 60e3 : (k != null && cur.k != null && k !== cur.k));
      if (brk) { cur = { items: [], k: null, ks: new Set(), year: null }; sessions.push(cur); }
      cur.items.push(it); if (k != null) { cur.ks.add(k); if (cur.k == null) cur.k = k; }
      if (it.p.kind === "rankings" && it.p.year) cur.year = cur.year || it.p.year;
      if (it.p.kind === "titled") (it.p.games || []).forEach(g => { if (g.year) (cur.ty = cur.ty || {})[g.year] = ((cur.ty || {})[g.year] || 0) + 1; });
      last = it;
    }
    // Without times, a run of ranking pages belongs with the week next to it: join it to the session before it (or after, if first).
    if (!useTime) for (let i = sessions.length - 1; i >= 0; i--) { const s = sessions[i]; if (s.k == null && sessions.length > 1) { const t = sessions[i - 1] || sessions[i + 1]; t.items.push(...s.items); if (!t.year) t.year = s.year; sessions.splice(i, 1); } }
    for (const s of sessions) { const fy = {}; s.items.forEach(it => { if (it.p.fn) fy[it.p.fn.y] = (fy[it.p.fn.y] || 0) + 1; }); const top = Object.entries(fy).sort((a, b) => b[1] - a[1])[0]; if (top) { s.year = +top[0]; s.named = true; } }
    // Fill in seasons.
    // Bowl and playoff pages carry a year too, but late-postseason pages are dated the next year (the 2026
    // season's final says "2027 MAJOR CHAMPS"). So a postseason page dated Y+1 that follows season Y's earlier
    // postseason weeks, or that comes before any of Y+1's regular season, belongs to season Y.
    let prevY = null, prevK = null;
    for (const s of sessions) {
      if (!s.year && s.ty) { // (named sessions already have their year)
        let t = +Object.entries(s.ty).sort((a, b) => b[1] - a[1])[0][0];
        if (s.k != null && s.k >= 200) {
          const contPile = prevY === t - 1 && prevK != null && prevK >= 200 && prevK < s.k;
          const contDb = db.games.some(g => g.y === t - 1 && g.ph === "P" && key(g.ph, g.wk) < s.k) && !db.games.some(g => g.y === t && g.ph === "R");
          if (contPile || contDb) t = t - 1;
        }
        s.year = t;
      }
      if (s.year) prevY = s.year; if (s.k != null) prevK = Math.max(...s.ks);
    }
    // Week numbers only mark a new season when the order is trustworthy (screenshot times).
    const ry = [...new Set(sessions.filter(s => s.items.some(it => it.p.kind === "rankings" && it.p.year)).map(s => s.year).filter(Boolean))];
    if (!useTime && ry.length === 1) sessions.forEach(s => { if (!s.ty || s.year === ry[0] || s.year === ry[0] + 1) s.year = ry[0]; });
    let y = null, lk = null;
    for (const s of sessions) { if (s.year) y = s.year; else if (useTime && y != null && s.k != null && lk != null && s.k < lk) y = y + 1; s.yr = s.year || y; if (s.k != null) lk = Math.max(...s.ks); }
    y = null; let nk = null;
    for (let i = sessions.length - 1; i >= 0; i--) { const s = sessions[i]; if (s.yr) { y = s.yr; nk = s.k; continue; } if (y != null) { s.yr = (useTime && nk != null && s.k != null && Math.max(...s.ks) > nk) ? y - 1 : y; } if (s.k != null) nk = s.k; }
    // A session with one week sends its ranking pages to that week.
    if (useTime) for (const s of sessions) if (s.ks.size === 1) s.items.forEach(it => { if (it.p.kind === "rankings" && !(it.p.fn && it.p.fn.rank)) it.p.forceK = s.k; });
    const byYear = {}; for (const s of sessions) (byYear[s.yr || 0] = byYear[s.yr || 0] || []).push(...s.items);
    const out = { batches: [], issues: [], files: parsed.length, useTime, sessions: sessions.length, years: [] };
    for (const yk of Object.keys(byYear).map(Number).sort((a, b) => (a || 1e9) - (b || 1e9))) {
      const list = byYear[yk].map(it => it.p);
      const M = buildMany(db, teams, list, { year: yk || null });
      M.batches.forEach(b => { b.year = yk || b.year || null; out.batches.push(b); });
      out.issues.push(...M.issues.filter(i => !/more than one season/.test(i.msg)));
      out.years.push(yk || null);
    }
    out.block = !useTime && !allNamed && ry.length > 1;
    out.fileChecks = fileChecks(parsed); out.named = parsed.filter(p => p.fn).length;
    if (out.block) out.issues.unshift({ level: "error", msg: "These screenshots span seasons " + ry.join(" and ") + ", but your phone didn't pass along when each was taken, so the app can't split them safely. Import one season at a time." });
    if (out.years.includes(null)) out.issues.push({ level: "error", msg: "Couldn't tell the season for some weeks (no ranking pages near them). Type the year for those below." });
    return out;
  }
  // The coached team is always the first game on schedule page 1. A team first in 4+ games of a season is
  // the one being coached. Weeks saved before this was tracked use the first stored game of that week.
  function coaching(db) {
    const byY = {};
    const weeks = {}; db.games.forEach(g => { if (g.ph !== "R" && g.ph !== "S") return; const wk = g.y + "|" + g.ph + g.wk; (weeks[wk] = weeks[wk] || []).push(g); });
    for (const list of Object.values(weeks)) {
      const g = list.find(x => x.me) || (list.some(x => "me" in x) ? null : list[0]); if (!g) continue;
      const y = byY[g.y] = byY[g.y] || {};
      // Which side is "me" is unknown from one game; count both and let the season decide.
      y[g.a] = (y[g.a] || 0) + 1; y[g.h] = (y[g.h] || 0) + 1;
    }
    const out = {};
    for (const y in byY) { const best = Object.entries(byY[y]).sort((a, b) => b[1] - a[1]); if (best.length && best[0][1] >= 4 && (!best[1] || best[1][1] < best[0][1])) out[y] = { id: best[0][0], n: best[0][1] }; else if (best.length) out[y] = { id: null, cand: best[0][0], n: best[0][1] }; }
    return out;
  }
  function titleCase(s) { return String(s || "").toLowerCase().replace(/\b([a-z])/g, c => c.toUpperCase()).replace(/\b(Sec|Acc|Aac|Mac|Fbs|Fcs|Asun|Ccg)\b/g, m => m.toUpperCase()); }
  function mergeBrackets(a, b) { const out = JSON.parse(JSON.stringify(a || {})); for (const l in b) { const o = out[l] = out[l] || { r1: [], teams: [], labels: {} }; o.teams = [...new Set([...o.teams, ...b[l].teams])]; o.r1 = [...new Set([...o.r1, ...b[l].r1])]; Object.assign(o.labels, b[l].labels); if (b[l].layout && (!o.layout || b[l].layout.wk >= o.layout.wk)) o.layout = b[l].layout; } return out; }
  function seedRanks(db, year, k, batchRanks) {
    const ks = Object.keys(db.ranks).filter(x => x.startsWith(year + "|")).map(x => +x.split("|")[1]).filter(x => x < k).sort((a, b) => b - a);
    const src = ks.length && db.ranks[year + "|" + ks[0]].major ? db.ranks[year + "|" + ks[0]].major : (batchRanks && batchRanks.major) || [];
    const m = {}; src.forEach(r => { if (r.t) m[r.t] = r.r; }); return m;
  }
  // Compare poll W-L with the record from games through this week.
  function checkRecords(db, batch) {
    const out = { ok: 0, bad: [] };
    const all = db.games.filter(g => g.y === batch.year && key(g.ph, g.wk) <= batch.k && !(key(g.ph, g.wk) === batch.k));
    const mine = batch.games.filter(g => g.a && g.h && !g.bad);
    const rec = {}; const add = (t, w) => { rec[t] = rec[t] || [0, 0]; rec[t][w ? 0 : 1]++; };
    for (const g of [...all, ...mine]) { if (g.as === g.hs) continue; add(g.a, g.as > g.hs); add(g.h, g.hs > g.as); }
    for (const r of batch.ranks.major) { if (!r.t) continue; const c = rec[r.t] || [0, 0]; if (c[0] === r.w && c[1] === r.l) out.ok++; else out.bad.push({ name: r.name, poll: r.w + "-" + r.l, games: c[0] + "-" + c[1] }); }
    return out;
  }

  // Save a reviewed batch. Replaces games already saved for that week (R/S) or the same matchup (postseason).
  function commit(db, teams, batch) {
    const id = "b" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); const y = batch.year; const k = batch.k;
    const good = batch.games.filter(g => !g.bad && g.a && g.h && g.a !== g.h && Number.isFinite(g.as) && Number.isFinite(g.hs));
    let replaced = 0, added = 0, dupes = 0;
    for (const g of good) {
      const rec = { y, ph: g.ph, wk: g.wk, a: g.a, h: g.h, as: g.as, hs: g.hs, n: g.neutral ? 1 : 0, t: g.type, b: id };
      if (g.title) rec.ti = g.title; if (g.loc) rec.lo = g.loc; if (g.level) rec.lv = g.level; if (g.me) rec.me = 1;
      const pair = [g.a, g.h].sort().join("|");
      let idx = -1;
      if (g.ph === "P") idx = db.games.findIndex(x => x.y === y && x.ph === "P" && [x.a, x.h].sort().join("|") === pair);
      else idx = db.games.findIndex(x => x.y === y && x.ph === g.ph && x.wk === g.wk && [x.a, x.h].sort().join("|") === pair);
      if (idx >= 0) {
        const old = db.games[idx];
        if (g.ph === "P" && old.wk < g.wk) { // keep the original week; fill in venue/title if this copy has them
          if (!old.ti && rec.ti) old.ti = rec.ti; if (!old.lo && rec.lo) { old.lo = rec.lo; old.n = rec.n; if (rec.n === 0) { old.a = rec.a; old.h = rec.h; old.as = rec.as; old.hs = rec.hs; } } dupes++; continue;
        }
        db.games[idx] = rec; replaced++;
      } else { db.games.push(rec); added++; }
    }
    // A team plays once a week: an older game this week involving any team in this import is out of date (a replayed week).
    if (good.length && k != null && k < 200) { const inNew = new Set(good.flatMap(g => [g.a, g.h])); const ph = good[0].ph, wk = good[0].wk;
      const before = db.games.length; db.games = db.games.filter(g => !(g.y === y && g.ph === ph && g.wk === wk && g.b !== id && (inNew.has(g.a) || inNew.has(g.h)))); dupes += before - db.games.length; }
    if (batch.ranks) { const rk = y + "|" + k; db.ranks[rk] = db.ranks[rk] || {}; for (const tab in batch.ranks) db.ranks[rk][tab] = batch.ranks[tab].map(r => ({ r: r.r, p: r.prev, t: r.t, w: r.w, l: r.l })).filter(r => r.t); db.ranks[rk].b = id; }
    if (Object.keys(batch.brackets || {}).length) db.brackets[y] = mergeBrackets(db.brackets[y], batch.brackets);
    // Snapshot each team's conference and level for this season.
    db.ts[y] = db.ts[y] || {}; for (const t of Object.values(teams)) if (t.active) db.ts[y][t.id] = { c: t.conf, l: t.level };
    db.games.sort((a, b) => a.y - b.y || key(a.ph, a.wk) - key(b.ph, b.wk));
    db.batches.push({ id, y, k, at: new Date().toISOString(), added, replaced, dupes, ranks: !!batch.ranks });
    prune(db);
    return { id, added, replaced, dupes };
  }
  // Forget imports that no longer own any games or polls (fully replaced by a newer copy of the week).
  function prune(db) { const own = new Set(db.games.map(g => g.b)); for (const rk in db.ranks) own.add(db.ranks[rk].b); db.batches = db.batches.filter(b => own.has(b.id)); }
  // Clean up data saved before replays were handled: within a regular-season or conference week, a team that
  // shows up in games from two imports keeps only the newest import's game.
  function dedupe(db) {
    const order = {}; db.batches.forEach((b, i) => order[b.id] = i);
    const wk = {}; db.games.forEach(g => { if (g.ph === "P") return; (wk[g.y + "|" + g.ph + g.wk] = wk[g.y + "|" + g.ph + g.wk] || []).push(g); });
    const drop = new Set();
    for (const list of Object.values(wk)) { const bs = [...new Set(list.map(g => g.b))]; if (bs.length < 2) continue;
      const newest = {}; list.forEach(g => [g.a, g.h].forEach(t => { if (newest[t] == null || (order[g.b] ?? -1) > newest[t]) newest[t] = order[g.b] ?? -1; }));
      list.forEach(g => { if ((order[g.b] ?? -1) < Math.max(newest[g.a], newest[g.h])) drop.add(g); }); }
    if (drop.size) db.games = db.games.filter(g => !drop.has(g));
    prune(db); return drop.size;
  }
  // Fix postseason weeks saved under the following year (the late-postseason pages are dated a year ahead).
  function fixPostseasonYears(db) {
    let moved = 0; const ys = [...new Set(db.games.map(g => g.y))];
    // A season's playoffs can't start at week 4+: late postseason games in a year with no early postseason weeks
    // belong to the year before, when that year's postseason has started (dated a year ahead on screen).
    for (const y of ys) {
      const early = db.games.some(g => g.y === y && g.ph === "P" && g.wk <= 2), prevEarly = db.games.some(g => g.y === y - 1 && g.ph === "P" && g.wk <= 2);
      if (early || !prevEarly) continue;
      const brT = new Set(Object.values(((db.brackets || {})[y - 1]) || {}).flatMap(b => b.teams || []));
      for (const g of db.games) if (g.y === y && g.ph === "P" && g.wk >= 3 && (brT.size ? brT.has(g.a) && brT.has(g.h) : !db.games.some(x => x.y === y - 1 && x.ph === "P" && x.wk === g.wk))) { g.y = y - 1; moved++; }
      db.batches.forEach(b => { if (b.y === y && b.k >= 203 && !db.games.some(g => g.b === b.id && g.y === y)) b.y = y - 1; });
    }
    for (const y of ys) {
      if (db.games.some(g => g.y === y && g.ph !== "P")) continue; // year has its own regular season: leave it
      if (!db.games.some(g => g.y === y - 1 && g.ph === "R")) continue;
      for (const g of db.games) if (g.y === y && g.ph === "P") { g.y = y - 1; moved++; }
      db.batches.forEach(b => { if (b.y === y && b.k >= 200) b.y = y - 1; });
      for (const rk of Object.keys(db.ranks)) { const [ry, k] = rk.split("|"); if (+ry === y && +k >= 200) { const to = (y - 1) + "|" + k; if (!db.ranks[to]) db.ranks[to] = db.ranks[rk]; delete db.ranks[rk]; } }
      if (db.brackets && db.brackets[y]) { db.brackets[y - 1] = Object.assign({}, db.brackets[y], db.brackets[y - 1] || {}); delete db.brackets[y]; }
    }
    if (moved) { // the same postseason game saved twice: keep the newest import
      const order = {}; db.batches.forEach((b, i) => order[b.id] = i); const best = {};
      for (const g of db.games) if (g.ph === "P") { const k = g.y + "|" + [g.a, g.h].sort().join("|"); if (!best[k] || (order[g.b] ?? -1) > (order[best[k].b] ?? -1)) best[k] = g; }
      db.games = db.games.filter(g => g.ph !== "P" || best[g.y + "|" + [g.a, g.h].sort().join("|")] === g);
      db.games.sort((a, b) => a.y - b.y || key(a.ph, a.wk) - key(b.ph, b.wk)); prune(db);
    }
    return moved;
  }
  function removeBatch(db, id) {
    db.games = db.games.filter(g => g.b !== id);
    for (const rk in db.ranks) if (db.ranks[rk].b === id) delete db.ranks[rk];
    db.batches = db.batches.filter(b => b.id !== id);
  }

  // ---------- Stats ----------
  function stats(db, teams) {
    const S = { teams, years: [...new Set(db.games.map(g => g.y))].sort((a, b) => a - b) };
    const T = id => teams[id] || { id, name: id, code: id, conf: "—", level: "FBS", c1: NEUTRAL[0], c2: NEUTRAL[1] };
    S.T = T;
    const confOf = (y, id) => ((db.ts[y] || {})[id] || {}).c || T(id).conf;
    const levelOf = (y, id) => ((db.ts[y] || {})[id] || {}).l || T(id).level;
    S.confOf = confOf; S.levelOf = levelOf;
    // Rankings lookup
    const rankKeys = {}; for (const rk in db.ranks) { const [y, k] = rk.split("|").map(Number); (rankKeys[y] = rankKeys[y] || []).push(k); }
    for (const y in rankKeys) rankKeys[y].sort((a, b) => a - b);
    S.rankKeys = rankKeys;
    S.poll = (y, k, tab) => ((db.ranks[y + "|" + k] || {})[tab || "major"]) || [];
    // Rank going into a game (latest poll before that week).
    const rankBefore = (y, k, id) => { const ks = (rankKeys[y] || []).filter(x => x < k); if (!ks.length) return null; const r = S.poll(y, ks[ks.length - 1]).find(r => r.t === id); return r ? r.r : null; };
    S.rankBefore = rankBefore;
    const finalPoll = y => { const ks = rankKeys[y] || []; return ks.length ? S.poll(y, ks[ks.length - 1]) : []; };
    S.finalPoll = finalPoll;
    // Normalized game list with derived fields.
    const G = db.games.map((g, i) => {
      const k = key(g.ph, g.wk);
      const o = { ...g, i, k, conf: g.ph === "R" && confOf(g.y, g.a) === confOf(g.y, g.h) && confOf(g.y, g.a) !== "Independent", ar: rankBefore(g.y, k, g.a), hr: rankBefore(g.y, k, g.h), margin: Math.abs(g.as - g.hs) };
      o.w = g.as > g.hs ? g.a : g.hs > g.as ? g.h : null; o.l = o.w === g.a ? g.h : o.w === g.h ? g.a : null;
      o.cross = levelOf(g.y, g.a) !== levelOf(g.y, g.h);
      // Season End week 1 is conference championship week: a game there between two teams of the same conference
      // is that conference's title game. Later Season End games (Army-Navy, SWAC-MEAC) and cross-conference ones
      // are special games, not titles.
      if (g.ph === "S") { const same = confOf(g.y, g.a) === confOf(g.y, g.h) && confOf(g.y, g.a) !== "Independent"; o.t = g.wk === 1 && same ? "conf" : "special"; }
      // "MAJOR CHAMPS" / "MINOR CHAMPS" is the national final even if that season's bracket page is missing.
      if (g.ph === "P" && /CHAMP/i.test(g.ti || "")) { o.t = "po"; o.lv = /MINOR/i.test(g.ti) ? "FCS" : /MAJOR/i.test(g.ti) ? "FBS" : (g.lv || levelOf(g.y, g.a)); }
      return o;
    });
    S.games = G;
    // Playoff rounds per year/level.
    const RN = { FBS: ["First round", "Quarterfinal", "Semifinal", "Final"], FCS: ["First round", "Second round", "Quarterfinal", "Semifinal", "Final"] };
    S.champs = {};
    for (const y of S.years) {
      const br = (db.brackets || {})[y] || {};
      for (const lv of ["FBS", "FCS"]) {
        const ps = G.filter(g => g.y === y && g.t === "po" && (g.lv || levelOf(y, g.a)) === lv).sort((a, b) => a.k - b.k);
        if (!ps.length) continue;
        const r1 = new Set((br[lv] || {}).r1 || []); const wins = {};
        const names = RN[lv]; const entry = id => r1.size ? (r1.has(id) ? 0 : 1) : 0;
        for (const g of ps) {
          // Round from the bracket path, never earlier than the postseason week implies (FBS: wk1 first round,
          // wk3 quarters, wk4 semis, wk5 final; FCS: one round a week), and "...CHAMPS" pages are always the final.
          const floor = g.ph === "P" ? (lv === "FCS" ? g.wk - 1 : g.wk >= 3 ? g.wk - 2 : 0) : 0;
          const champsPage = /CHAMP/.test(String(g.ti || "").toUpperCase());
          const ri = champsPage ? names.length - 1 : Math.min(names.length - 1, Math.max(floor, entry(g.a) + (wins[g.a] || 0), entry(g.h) + (wins[g.h] || 0)));
          g.round = names[Math.min(ri, names.length - 1)]; g.ri = ri; g.lastRound = ri >= names.length - 1;
          if (g.w) wins[g.w] = (wins[g.w] || 0) + 1;
        }
        const fin = ps.filter(g => g.lastRound).pop();
        if (fin && fin.w) S.champs[y] = { ...(S.champs[y] || {}), [lv]: { t: fin.w, g: fin } };
      }
    }
    G.forEach(g => { g.label = g.t === "reg" ? weekLabel(g.ph, g.wk, true) : g.t === "conf" ? "Conf. title" : g.t === "special" ? (g.ti || "Special game") : g.t === "po" ? (g.round || "Playoff") : g.t === "bowl" ? (g.ti || "Bowl") : weekLabel(g.ph, g.wk, true); g.post = g.t !== "reg"; });
    // ---- Brackets: the real one rebuilt from the bracket pages' layout, or a projection from the poll ----
    const RNb = { FBS: ["First round", "Quarterfinal", "Semifinal", "Final"], FCS: ["First round", "Second round", "Quarterfinal", "Semifinal", "Final"] };
    function nodeWinner(n) { return n.winner || null; }
    function finishTree(roots, lv, y, mode) {
      const pg = {}; G.filter(g => g.y === y && g.ph === "P").forEach(g => { pg[[g.a, g.h].sort().join("|")] = g; });
      const depth = n => n.children.length ? 1 + Math.max(...n.children.map(depth)) : 0;
      const fill = n => {
        n.children.forEach(fill);
        // Empty slots take the winners of the games that feed them, in order.
        const fromKids = n.children.map(nodeWinner);
        if (n.children.length === 1) { const w = fromKids[0]; if (w && !n.slots.some(x => x.id === w)) { const i = n.slots.findIndex(x => !x.id); if (i >= 0) n.slots[i].id = w; } }
        else if (n.children.length === 2) n.children.forEach((c, i) => { if (!n.slots[i].id && fromKids[i] && !n.slots.some(x => x.id === fromKids[i])) n.slots[i].id = fromKids[i]; });
        const [a, b] = n.slots; if (a.id && b.id && mode === "actual") { const g = pg[[a.id, b.id].sort().join("|")]; if (g) { n.game = g; a.score = g.a === a.id ? g.as : g.hs; b.score = g.a === b.id ? g.as : g.hs; n.winner = a.score > b.score ? a.id : b.score > a.score ? b.id : null; if (g.ti) n.label = g.ti; } }
      };
      roots.forEach(fill);
      const D = Math.max(...roots.map(depth)); const names = RNb[lv]; const rounds = [];
      const walk = (n, d) => { const ri = D - d; (rounds[ri] = rounds[ri] || []).push(n); n.round = names[Math.max(0, names.length - 1 - d)]; n.children.forEach(c => walk(c, d + 1)); };
      roots.forEach(r => walk(r, 0));
      // Column order follows the tree (children before parents read top to bottom).
      const order = []; const leafOrder = n => { if (!n.children.length) order.push(n); n.children.forEach(leafOrder); }; roots.forEach(leafOrder);
      const out = rounds.map((list, i) => ({ name: names[Math.max(0, names.length - 1 - (D - i))], nodes: list }));
      const root = roots.length === 1 ? roots[0] : null;
      const all = rounds.flat(); const upNext = all.filter(n => n.slots.every(x => x.id) && !n.game);
      return { mode, rounds: out, champion: root && root.winner, root, upNext };
    }
    const slot = id => ({ id: id || null, score: null });
    const mk = (a, b, children) => ({ slots: [slot(a), slot(b)], children: children || [], label: null });
    function fromLayout(lay, lv, y) {
      const pageRoots = [];
      for (const pgx of lay.pages) {
        const W = pgx.pw || 2000, mid = pgx.mid;
        const boxes = pgx.items.filter(i => i.t === "-" || i.id); const words = pgx.items.filter(i => i.t !== "-" && !i.id);
        // Columns: boxes grouped by x.
        const cols = []; boxes.slice().sort((a, b) => a.cx - b.cx).forEach(b => { const c = cols[cols.length - 1]; if (c && b.cx - c.cx < W * 0.05) { c.items.push(b); c.cx = (c.cx * (c.items.length - 1) + b.cx) / c.items.length; } else cols.push({ cx: b.cx, items: [b] }); });
        const toNodes = c => { const its = c.items.slice().sort((a, b) => a.cy - b.cy); const ns = []; for (let i = 0; i + 1 < its.length; i += 2) { const n = mk(its[i].id, its[i + 1].id); n.cy = (its[i].cy + its[i + 1].cy) / 2; n.cx = c.cx;
          const lab = words.filter(w => Math.abs(w.cx - c.cx) < W * 0.06 && w.cy < its[i].cy && its[i].cy - w.cy < W * 0.05 && !/^(QUARTER|SEMI|SEMIS|FINAL)$/.test(w.t)).sort((a, b) => b.cy - a.cy)[0]; if (lab) { const line = words.filter(w => Math.abs(w.cy - lab.cy) < W * 0.01 && Math.abs(w.cx - lab.cx) < W * 0.1).sort((a, b) => a.cx - b.cx).map(w => w.t.charAt(0) + w.t.slice(1).toLowerCase()).join(" "); n.label = line + " Bowl"; } ns.push(n); } return ns; };
        const center = cols.filter(c => Math.abs(c.cx - mid) < W * 0.07);
        const left = cols.filter(c => c.cx < mid - W * 0.07).sort((a, b) => a.cx - b.cx), right = cols.filter(c => c.cx > mid + W * 0.07).sort((a, b) => b.cx - a.cx);
        const chain = side => { let prev = null; for (const c of side) { const ns = toNodes(c); if (prev) ns.forEach((n, j) => { const kids = prev.length === ns.length ? [prev[j]] : prev.slice(j * 2, j * 2 + 2); n.children = kids.filter(Boolean); }); prev = ns; } return prev || []; };
        const L = chain(left), Rr = chain(right); const C = center.length ? toNodes(center[0]) : [];
        const sideRoot = ns => ns.length === 2 ? mk(null, null, ns) : ns[0];
        if (C.length === 1) { C[0].children = [L.length === 1 ? L[0] : sideRoot(L), Rr.length === 1 ? Rr[0] : sideRoot(Rr)].filter(Boolean); pageRoots.push(C[0]); }
        else { [sideRoot(L), sideRoot(Rr)].filter(Boolean).forEach(r => pageRoots.push(r)); }
      }
      let roots = pageRoots; while (roots.length > 1) { const nx = []; for (let i = 0; i < roots.length; i += 2) nx.push(roots[i + 1] ? mk(null, null, [roots[i], roots[i + 1]]) : roots[i]); roots = nx; }
      return finishTree(roots, lv, y, "actual");
    }
    function projected(y, lv) {
      const tab = lv === "FCS" ? "minor" : "major"; const ks = (S.rankKeys[y] || []).filter(k => k < 200); if (!ks.length) return null;
      const k = ks[ks.length - 1]; const poll = S.poll(y, k, tab); const N = lv === "FCS" ? 24 : 12; if (poll.length < N) return null;
      const seed = i => poll[i - 1].t; const byes = lv === "FCS" ? 8 : 4;
      // Standard seeding: top seeds get byes; the rest play 5v12, 6v11... (FBS) or 9v24, 10v23... (FCS).
      const order = lv === "FCS" ? [1, 8, 4, 5, 2, 7, 3, 6] : [1, 4, 2, 3];
      const r2 = order.map(sd => { const opp = byes * 2 + 1 - sd; const lo = N + byes + 1 - opp; const r1 = mk(seed(opp), seed(lo)); return mk(seed(sd), null, [r1]); });
      let level = r2; while (level.length > 1) { const nx = []; for (let i = 0; i < level.length; i += 2) nx.push(mk(null, null, [level[i], level[i + 1]])); level = nx; }
      const t = finishTree(level, lv, y, "projected"); t.after = k; t.seeds = Object.fromEntries(poll.slice(0, N).map(r => [r.t, r.r])); return t;
    }
    S.bracket = (y, lv) => { const br = ((db.brackets || {})[y] || {})[lv]; if (br && br.layout && br.layout.pages.length) { try { return fromLayout(br.layout, lv, y); } catch (e) { console.error(e); } } return projected(y, lv); };
    // Where the bracket's shape is known, it decides each playoff game's round and the champion.
    for (const y of S.years) for (const lv of ["FBS", "FCS"]) {
      const br = ((db.brackets || {})[y] || {})[lv]; if (!br || !br.layout) continue;
      let t; try { t = S.bracket(y, lv); } catch (e) { continue; } if (!t || t.mode !== "actual") continue;
      t.rounds.forEach(r => r.nodes.forEach(n => { const g = n.game; if (!g) return; g.t = "po"; g.round = n.round; g.lastRound = n === t.root; g.label = g.round; g.post = true; }));
      if (t.champion && t.root && t.root.game) S.champs[y] = { ...(S.champs[y] || {}), [lv]: { t: t.champion, g: t.root.game } };
    }
    // Per team per season
    const ts = {};
    const row = (id, y) => { const k = id + "|" + y; return ts[k] = ts[k] || { id, y, w: 0, l: 0, tie: 0, pf: 0, pa: 0, cw: 0, cl: 0, hw: 0, hl: 0, aw: 0, al: 0, nw: 0, nl: 0, pw: 0, pl: 0, games: [], confChamp: false, bowl: null, playoff: null, champ: false }; };
    for (const g of G) {
      for (const side of ["a", "h"]) {
        const id = g[side], opp = side === "a" ? g.h : g.a, us = side === "a" ? g.as : g.hs, them = side === "a" ? g.hs : g.as;
        const r = row(id, g.y); r.pf += us; r.pa += them; r.games.push(g);
        const res = us > them ? "w" : us < them ? "l" : "t"; if (res === "w") r.w++; else if (res === "l") r.l++; else r.tie++;
        if (g.conf) { if (res === "w") r.cw++; else if (res === "l") r.cl++; }
        const loc = g.n ? "n" : side === "h" ? "h" : "a"; if (res !== "t") r[loc + res]++;
        if (g.post) { if (res === "w") r.pw++; else if (res === "l") r.pl++; }
        if (g.t === "conf" && res === "w") r.confChamp = true;
        if (g.t === "bowl") r.bowl = { res, g, opp };
        if (g.t === "po") r.playoff = { round: g.round, res, g, opp };
      }
    }
    for (const y in S.champs) for (const lv in S.champs[y]) { const r = ts[S.champs[y][lv].t + "|" + y]; if (r) r.champ = true; }
    for (const k in ts) { const r = ts[k]; const fp = finalPoll(r.y).find(x => x.t === r.id); r.finalRank = fp ? fp.r : null; r.conf = confOf(r.y, r.id); r.level = levelOf(r.y, r.id); r.pct = (r.w + r.l) ? r.w / (r.w + r.l) : 0;
      r.weeksRanked = 0; r.weeksTop = 0; r.best = null; for (const k2 of rankKeys[r.y] || []) { const p = S.poll(r.y, k2).find(x => x.t === r.id); if (p) { r.weeksRanked++; if (p.r === 1) r.weeksTop++; if (!r.best || p.r < r.best) r.best = p.r; } } }
    S.ts = ts; S.season = (id, y) => ts[id + "|" + y] || null;
    // Ratings (simple rating system per season): margin capped at 24, iterated with opponents' ratings.
    S.rating = {};
    for (const y of S.years) {
      const gy = G.filter(g => g.y === y); const ids = [...new Set(gy.flatMap(g => [g.a, g.h]))];
      const rt = {}; ids.forEach(id => rt[id] = 0); const opps = {}; const marg = {};
      ids.forEach(id => { opps[id] = []; marg[id] = []; });
      for (const g of gy) { const m = Math.max(-24, Math.min(24, g.hs - g.as)) - (g.n ? 0 : 2); marg[g.h].push(m); marg[g.a].push(-m); opps[g.h].push(g.a); opps[g.a].push(g.h); }
      for (let it = 0; it < 60; it++) { const nx = {}; for (const id of ids) { const n = opps[id].length; nx[id] = marg[id].reduce((s, v) => s + v, 0) / n + opps[id].reduce((s, o) => s + rt[o], 0) / n; } const mean = ids.reduce((s, id) => s + nx[id], 0) / ids.length; ids.forEach(id => rt[id] = nx[id] - mean); }
      const sos = {}; ids.forEach(id => sos[id] = opps[id].reduce((s, o) => s + rt[o], 0) / opps[id].length);
      S.rating[y] = { rt, sos };
      ids.forEach(id => { const r = ts[id + "|" + y]; if (r) { r.rt = rt[id]; r.sos = sos[id]; } });
    }
    // Our own poll. Starts in week 4 (before that there's too little to go on). Each team's score blends
    // strength of record (65%: how its results compare with what a #25 team would expect against the same
    // opponents and venues) with its rating (35%: schedule-adjusted margin, capped at 24). Major = FBS, Minor = FCS.
    const MY_START = 4; const mpCache = {};
    const solve = gs => { const ids = [...new Set(gs.flatMap(g => [g.a, g.h]))]; const rt = {}, opps = {}, marg = {}; ids.forEach(id => { rt[id] = 0; opps[id] = []; marg[id] = []; });
      for (const g of gs) { const m = Math.max(-24, Math.min(24, g.hs - g.as)) - (g.n ? 0 : 2); marg[g.h].push(m); marg[g.a].push(-m); opps[g.h].push(g.a); opps[g.a].push(g.h); }
      for (let it = 0; it < 60; it++) { const nx = {}; for (const id of ids) { const n = opps[id].length; nx[id] = marg[id].reduce((a, v) => a + v, 0) / n + opps[id].reduce((a, o) => a + rt[o], 0) / n; } const mean = ids.reduce((a, id) => a + nx[id], 0) / ids.length; ids.forEach(id => rt[id] = nx[id] - mean); }
      return rt; };
    S.myKeys = y => [...new Set(G.filter(g => g.y === y).map(g => g.k))].sort((a, b) => a - b).filter(k => k >= MY_START);
    S.myPollAll = (y, k) => {
      const ck = y + "|" + k; if (mpCache[ck]) return mpCache[ck];
      const gs = G.filter(g => g.y === y && g.k <= k && g.as !== g.hs); const rt = solve(gs);
      const rec = {}; gs.forEach(g => [g.a, g.h].forEach(t => (rec[t] = rec[t] || { w: 0, l: 0, gs: [] }).gs.push(g))); gs.forEach(g => { rec[g.w].w++; rec[g.l].l++; });
      const out = {};
      for (const lv of ["FBS", "FCS"]) {
        const ids = Object.keys(rec).filter(t => levelOf(y, t) === lv && rec[t].gs.length >= 2); if (!ids.length) { out[lv] = []; continue; }
        const byRt = ids.slice().sort((a, b) => rt[b] - rt[a]); const bench = rt[byRt[Math.min(24, byRt.length - 1)]];
        const sor = {}; ids.forEach(t => { sor[t] = rec[t].gs.reduce((a, g) => { const opp = g.a === t ? g.h : g.a; const ven = g.n ? 0 : g.h === t ? 2 : -2; const p = 1 / (1 + Math.exp(-(bench - rt[opp] + ven) / 7)); return a + ((g.w === t ? 1 : 0) - p); }, 0); });
        const sd = (f) => { const m = ids.reduce((a, t) => a + f(t), 0) / ids.length; return Math.sqrt(ids.reduce((a, t) => a + (f(t) - m) ** 2, 0) / ids.length) || 1; };
        const s1 = sd(t => sor[t]), s2 = sd(t => rt[t]);
        const list = ids.map(t => ({ t, w: rec[t].w, l: rec[t].l, sor: sor[t], rt: rt[t], sc: 0.65 * sor[t] / s1 + 0.35 * rt[t] / s2 })).sort((a, b) => b.sc - a.sc || b.rt - a.rt);
        list.forEach((x, i) => x.r = i + 1); out[lv] = list;
      }
      return mpCache[ck] = out;
    };
    S.myPoll = (y, k, tab) => { const ks = S.myKeys(y).filter(x => x <= k); if (!ks.length) return []; return S.myPollAll(y, ks[ks.length - 1])[tab === "minor" ? "FCS" : "FBS"] || []; };
    S.myRank = (y, k, id) => { const r = S.myPoll(y, k, levelOf(y, id) === "FCS" ? "minor" : "major").find(x => x.t === id); return r ? r.r : null; };
    // All-time per team
    const at = {};
    for (const k in ts) { const r = ts[k]; const a = at[r.id] = at[r.id] || { id: r.id, seasons: 0, w: 0, l: 0, tie: 0, pf: 0, pa: 0, cw: 0, cl: 0, pw: 0, pl: 0, confTitles: 0, champs: 0, bowlW: 0, bowlL: 0, poW: 0, poL: 0, po: 0, weeksRanked: 0, weeksTop: 0, finals: 0 };
      a.seasons++; ["w", "l", "tie", "pf", "pa", "cw", "cl", "pw", "pl", "weeksRanked", "weeksTop"].forEach(f => a[f] += r[f]); if (r.confChamp) a.confTitles++; if (r.champ) a.champs++;
      if (r.bowl) r.bowl.res === "w" ? a.bowlW++ : a.bowlL++; if (r.playoff) a.po++; }
    for (const g of G) if (g.t === "po" && g.w) { at[g.w].poW++; at[g.l].poL++; if (g.lastRound) { at[g.w].finals++; at[g.l].finals++; } }
    Object.values(at).forEach(a => { a.pct = (a.w + a.l) ? a.w / (a.w + a.l) : 0; });
    S.at = at;
    // Streaks over every game a team has played, in order.
    S.seq = id => G.filter(g => g.a === id || g.h === id);
    S.streaks = id => {
      const seq = S.seq(id); let cur = null, best = { w: [], l: [] }, run = [];
      for (const g of seq) { const r = g.w === id ? "w" : g.l === id ? "l" : "t"; if (cur === r) run.push(g); else { cur = r; run = [g]; } if ((r === "w" || r === "l") && run.length > best[r].length) best[r] = run.slice(); }
      return { current: cur ? { r: cur, n: run.length } : null, longestW: best.w, longestL: best.l };
    };
    S.h2h = (a, b) => { const gs = G.filter(g => (g.a === a && g.h === b) || (g.a === b && g.h === a)); const r = { w: 0, l: 0, t: 0, pf: 0, pa: 0, games: gs }; for (const g of gs) { const us = g.a === a ? g.as : g.hs, th = g.a === a ? g.hs : g.as; r.pf += us; r.pa += th; if (us > th) r.w++; else if (us < th) r.l++; else r.t++; } return r; };
    S.opponents = id => { const m = {}; for (const g of S.seq(id)) { const o = g.a === id ? g.h : g.a; const r = m[o] = m[o] || { id: o, w: 0, l: 0, t: 0, pf: 0, pa: 0, n: 0, last: null }; const us = g.a === id ? g.as : g.hs, th = g.a === id ? g.hs : g.as; r.n++; r.pf += us; r.pa += th; if (us > th) r.w++; else if (us < th) r.l++; else r.t++; r.last = g; } return Object.values(m); };
    return S;
  }

  return { key, unkey, weekLabel, norm, squash, teamsFromRows, emptyDB, syncTeams, resolver, buildBatch, buildMany, buildAll, coaching, commit, dedupe, fixPostseasonYears, removeBatch, stats, titleCase, NEUTRAL };
});
