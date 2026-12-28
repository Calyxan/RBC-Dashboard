/* Screen-level parsing for Retro Bowl College league screens. Depends on RBOCR (ocr.js). */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory(require("./ocr"));
  else root.RBScreen = factory(root.RBOCR);
})(typeof self !== "undefined" ? self : this, function (O) {
  "use strict";
  const white = O.isWhite;
  function panel(img) {
    const W = img.width, H = img.height;
    for (let y = Math.floor(H * 0.15); y < H * 0.95; y++) {
      let run = 0, mx = 0, end = 0;
      for (let x = 0; x < W; x++) { if (white(img, x, y)) { run++; if (run > mx) { mx = run; end = x; } } else run = 0; }
      if (mx > W * 0.35) {
        const x0 = end - mx + 1, x1 = end; let t = 0; while (white(img, (x0 + x1) >> 1, y + t)) t++;
        let top = y, xl = x0 + 1; while (top > 0 && white(img, xl, top - 1)) top--;
        return { x0, x1, top, bot: y, border: t };
      }
    }
    return null;
  }
  const isNum = s => /^\d+$/.test(s);
  function headerText(img, p, u, font) {
    const r = { x0: p.x0 + Math.round(2 * u), x1: p.x1 - Math.round(2 * u), y0: Math.max(0, p.top - Math.round(6 * u)), y1: p.top + Math.round(6 * u) };
    const words = O.readWords(img, r, O.inkOnBlue(img), u, font, { space: 3.5 });
    const rows = O.rows(words, u, 2);
    const row = rows.sort((a, b) => b.words.length - a.words.length)[0];
    return row ? row.words.map(w => w.text).join(" ") : "";
  }
  // Which of MAJOR / MINOR is selected (gold fill) above a rankings panel.
  function rankTab(img, p) {
    const gold = (x, y) => { const i = (y * img.width + x) * 4, d = img.data; return Math.abs(d[i] - 181) < 25 && Math.abs(d[i + 1] - 158) < 25 && Math.abs(d[i + 2] - 101) < 30; };
    let l = 0, r = 0; const mid = (p.x0 + p.x1) >> 1;
    for (let y = Math.max(0, p.top - Math.round((p.bot - p.top) * 0.45)); y < p.top; y += 2) for (let x = p.x0; x < p.x1; x += 3) if (gold(x, y)) { if (x < mid) l++; else r++; }
    return l >= r ? "major" : "minor";
  }

  // File names from the screenshot shortcut, e.g. 2027-W5-3.png (week 5, page 3), 2027-W5-R2.png (rankings page 2),
  // 2026-SE1-4.png (season end 1), 2026-PS3-9.png (postseason 3). Used as a second opinion and as a fallback.
  function nameInfo(name) {
    const m = String(name || "").match(/(\d{4})\s*-\s*(W|SE|PS)\s*(\d+)\s*-\s*(R?)\s*(\d+)/i); if (!m) return null;
    return { y: +m[1], ph: { W: "R", SE: "S", PS: "P" }[m[2].toUpperCase()], wk: +m[3], rank: !!m[4], page: +m[5] };
  }
  function parse(img, font, hint) {
    const p = panel(img);
    if (!p) return { kind: "unknown", error: "Couldn't find the league panel on this screenshot." };
    let u = p.border / 2;
    const ink = O.inkOnBlue(img);
    const inner = { x0: p.x0 + Math.round(p.border * 1.5), x1: p.x1 - Math.round(p.border * 1.5), y0: p.top + Math.round(p.border * 2.5), y1: p.bot - Math.round(p.border * 0.5) };
    // Refine the unit from body text heights (caps are 7 units tall).
    let words = O.readWords(img, inner, ink, u, null);
    const hs = words.map(w => w.y1 - w.y0 + 1).filter(h => h > 5 * u && h < 8.6 * u).map(h => h / Math.round(h / u));
    if (hs.length >= 3) { hs.sort((a, b) => a - b); u = hs[hs.length >> 1]; }
    const header = headerText(img, p, u, font);
    words = O.readWords(img, inner, ink, u, font, { space: 3.5 });
    const rows = O.rows(words, u, 2.5);
    const base = { header, u, panel: p };
    let m;
    if ((m = header.match(/WEEK\s*(\d+)\s*\((\d+)\/(\d+)\)/))) return { ...base, kind: "schedule", phase: "R", week: +m[1], page: +m[2], pages: +m[3], games: scheduleGames(rows, p, u) };
    if ((m = header.match(/SEASON\s*END\s*(\d+)\s*\((\d+)\/(\d+)\)/))) return { ...base, kind: "titled", phase: "S", week: +m[1], page: +m[2], pages: +m[3], games: titledGames(rows, u) };
    if ((m = header.match(/POSTSEASON\s*(\d+)\s*\((\d+)\/(\d+)\)/))) {
      const tg = titledGames(rows, u);
      if (tg.length) return { ...base, kind: "titled", phase: "P", week: +m[1], page: +m[2], pages: +m[3], games: tg };
      const br = bracket(words, u);
      // A page with no games and no bracket matchups wasn't understood: say so instead of skipping it quietly.
      if (!br.pairs.length && !br.games.length) return { ...base, kind: "unknown", phase: "P", week: +m[1], page: +m[2], pages: +m[3], error: `Couldn't read ${header}. Send this screenshot to Claude to fix the reader` };
      return { ...base, kind: "bracket", phase: "P", week: +m[1], page: +m[2], pages: +m[3], ...br, mid: Math.round((p.x0 + p.x1) / 2), pw: p.x1 - p.x0 };
    }
    if ((m = header.match(/(\d{4}).*OVR/))) return { ...base, kind: "rankings", year: +m[1], tab: rankTab(img, p), ranks: rankRows(rows, p, u) };
    // Header unreadable (a notification banner over it, say): fall back on the file name to know what the page is.
    if (hint) {
      const fb = { ...base, fromName: true, phase: hint.ph, week: hint.wk, page: hint.page, pages: null };
      if (hint.rank) return { ...fb, kind: "rankings", year: hint.y, tab: rankTab(img, p), ranks: rankRows(rows, p, u) };
      if (hint.ph === "R") { const gs = scheduleGames(rows, p, u); if (gs.some(g => !g.bad)) return { ...fb, kind: "schedule", games: gs }; }
      else { const tg = titledGames(rows, u); if (tg.length) return { ...fb, kind: "titled", games: tg };
        if (hint.ph === "P") { const br = bracket(words, u); if (br.pairs.length || br.games.length) return { ...fb, kind: "bracket", ...br, mid: Math.round((p.x0 + p.x1) / 2), pw: p.x1 - p.x0 }; } }
      return { ...base, kind: "unknown", phase: hint.ph, week: hint.wk, page: hint.page, error: "Couldn't read this screen (the header is covered or blurry)" };
    }
    return { ...base, kind: "unknown", error: "Unrecognized screen header: " + header };
  }

  function wordsText(ws) { return ws.map(w => w.text).join(" "); }
  function scheduleGames(rows, p, u) {
    const mid = (p.x0 + p.x1) / 2, games = [];
    for (const r of rows) for (const half of [r.words.filter(w => w.cx < mid), r.words.filter(w => w.cx >= mid)]) {
      if (!half.length) continue;
      const ni = half.findIndex((w, i) => isNum(w.text) && half[i + 1] && isNum(half[i + 1].text));
      if (ni < 1 || ni + 2 >= half.length) { games.push({ raw: wordsText(half), bad: true, unsure: 1 }); continue; }
      games.push({ away: wordsText(half.slice(0, ni)), as: +half[ni].text, hs: +half[ni + 1].text, home: wordsText(half.slice(ni + 2)), unsure: half.reduce((a, w) => a + w.unsure, 0), raw: wordsText(half) });
    }
    return games;
  }
  function titledGames(rows, u) {
    const games = [];
    for (let i = 0; i < rows.length; i++) {
      const t = wordsText(rows[i].words); const m = t.match(/^(\d{4})\s+(.+)$/);
      if (!m) continue;
      // A titled game: "YEAR TITLE" / location / "Away 18 33 Home". Known title words, or the layout itself.
      const nx = rows[i + 2] ? rows[i + 2].words : []; const hasPair = nx.some((w, k) => isNum(w.text) && nx[k + 1] && isNum(nx[k + 1].text));
      if (!/(CHAMP|BOWL|GAME|CLASSIC|FINAL|TITLE)/.test(m[2]) && !hasPair) continue;
      const loc = rows[i + 1] ? wordsText(rows[i + 1].words) : ""; const mr = rows[i + 2] ? rows[i + 2].words : [];
      const ni = mr.findIndex((w, k) => isNum(w.text) && mr[k + 1] && isNum(mr[k + 1].text));
      if (ni < 1) { games.push({ year: +m[1], title: m[2], loc, bad: true, raw: wordsText(mr) }); continue; }
      const lm = loc.match(/^at\s+(.+)$/);
      games.push({ year: +m[1], title: m[2], loc, atHome: lm ? lm[1] : null, away: wordsText(mr.slice(0, ni)), as: +mr[ni].text, hs: +mr[ni + 1].text, home: wordsText(mr.slice(ni + 2)), unsure: mr.reduce((a, w) => a + w.unsure, 0) + rows[i].words.reduce((a, w) => a + w.unsure, 0), raw: wordsText(mr) });
      i += 2;
    }
    return games;
  }
  function rankRows(rows, p, u) {
    const out = [];
    for (const r of rows) {
      let ws = r.words.filter(w => !/^[?▲▼]+$/.test(w.text));
      let li = -1; for (let i = ws.length - 1; i > 0; i--) if (isNum(ws[i].text) && isNum(ws[i - 1].text)) { li = i; break; }
      if (li < 3) continue; ws = ws.slice(0, li + 1);
      const m = ws[0].text.match(/^(\d+)(?:\((\d+)\))?$/); if (!m) continue; // week 1 has no (previous rank)
      const n = ws.length;
      out.push({ rank: +m[1], prev: m[2] ? +m[2] : null, name: wordsText(ws.slice(1, n - 2)), w: +ws[n - 2].text, l: +ws[n - 1].text, unsure: ws.reduce((a, w) => a + w.unsure, 0) });
    }
    return out;
  }
  // Bracket: codes sit in boxes; a score pair sits just under each finished pairing (top team's score first).
  function bracket(words, u) {
    const codes = words.filter(w => !isNum(w.text) && w.text !== "-" && !/^[?▲▼]+$/.test(w.text));
    const scoreRows = O.rows(words.filter(w => isNum(w.text)), u, 1.5);
    const games = [], labels = [];
    const used = new Set();
    for (const r of scoreRows) {
      const ns = r.words;
      for (let i = 0; i + 1 < ns.length; i++) {
        const a = ns[i], b = ns[i + 1]; if ((b.x0 - a.x1) / u > 8) continue;
        const cx = (a.x0 + b.x1) / 2;
        // The two boxes straight above the score. Later rounds (QUARTER) space their two boxes far apart, so look further up.
        const above = codes.filter(c => !used.has(c) && !/^(QUARTER|SEMI|SEMIS|FINAL|FINALS)$/.test(c.text) && c.base < a.base && a.base - c.base < 75 * u && Math.abs(c.cx - cx) < 6 * u).sort((x, y) => y.base - x.base).slice(0, 2);
        if (above.length === 2 && a.base - above[0].base > 30 * u) continue;
        if (above.length < 2) continue;
        const [bot, top] = above; games.push({ away: top.text, home: bot.text, as: +a.text, hs: +b.text, topSlot: top.text, unsure: a.unsure + b.unsure + top.unsure + bot.unsure, cx, base: a.base });
        used.add(top); used.add(bot); i++;
      }
    }
    // Box slots (codes that are not labels): labels are long words above slot pairs.
    const slots = codes.filter(c => !used.has(c) && c.text.length <= 4).map(c => ({ code: c.text, cx: c.cx, base: c.base }));
    codes.filter(c => c.text.length > 4).forEach(c => labels.push({ text: c.text, cx: c.cx, base: c.base }));
    // Pair remaining slots vertically (same column, consecutive).
    const pairs = []; const rest = slots.slice().sort((a, b) => a.cx - b.cx || a.base - b.base);
    const taken = new Set();
    for (const s of rest) { if (taken.has(s)) continue; const t = rest.find(o => o !== s && !taken.has(o) && Math.abs(o.cx - s.cx) < 4 * u && o.base > s.base && o.base - s.base < 24 * u); if (t) { taken.add(s); taken.add(t); const lab = labels.filter(l => Math.abs(l.cx - s.cx) < 10 * u && l.base < s.base && s.base - l.base < 18 * u).sort((a, b) => b.base - a.base)[0]; pairs.push({ top: s.code, bottom: t.code, label: lab ? lab.text : null }); } }
    // Every word that isn't a score, with its position, so the app can rebuild the bracket's shape later.
    const boxes = words.filter(w => !isNum(w.text) && !/^[?▲▼]+$/.test(w.text)).map(w => ({ t: w.text, cx: Math.round(w.cx), cy: Math.round(w.base) }));
    return { games, pairs, labels: labels.map(l => l.text), boxes };
  }
  return { panel, parse, nameInfo };
});
