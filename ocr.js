/* Retro Bowl College pixel-font reader. Works in the browser and in Node.
   An image is {width, height, data} with RGBA bytes (like canvas ImageData). */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.RBOCR = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";
  const ROWS_ABOVE = 8, ROWS_BELOW = 3, NROWS = ROWS_ABOVE + ROWS_BELOW;

  const px = (img, x, y) => { const i = (y * img.width + x) * 4; return [img.data[i], img.data[i + 1], img.data[i + 2]]; };
  // Ink on the game's blue screens: white, grey-blue, gold all have red > 80; the blue background has red 5.
  const inkOnBlue = (img) => (x, y) => img.data[(y * img.width + x) * 4] > 80;
  // Ink inside the white name box (used only for learning the font).
  const inkOnWhite = (img) => (x, y) => { const i = (y * img.width + x) * 4; return img.data[i] + img.data[i + 1] + img.data[i + 2] < 300; };
  const isWhite = (img, x, y) => { const i = (y * img.width + x) * 4; return img.data[i] > 230 && img.data[i + 1] > 230 && img.data[i + 2] > 230; };

  // Rows of ink inside a rectangle, grouped into text lines.
  function findLines(img, r, ink, minGap) {
    const rows = [];
    for (let y = r.y0; y < r.y1; y++) { let c = 0; for (let x = r.x0; x < r.x1; x++) if (ink(x, y)) c++; rows.push(c); }
    const lines = []; let s = -1, gap = 0;
    for (let i = 0; i <= rows.length; i++) {
      const on = i < rows.length && rows[i] > 0;
      if (on) { if (s < 0) s = i; gap = 0; }
      else if (s >= 0) { gap++; if (gap > (minGap || 2) || i === rows.length) { lines.push({ y0: r.y0 + s, y1: r.y0 + i - gap + 1, x0: r.x0, x1: r.x1 }); s = -1; gap = 0; } }
    }
    return lines.filter(l => l.y1 - l.y0 >= 3);
  }

  // Estimate the font's pixel unit from vertical ink runs in a band.
  function unitOf(img, b, ink) {
    const runs = [];
    for (let x = b.x0; x < b.x1; x++) { let run = 0; for (let y = b.y0; y <= b.y1; y++) { if (y < b.y1 && ink(x, y)) run++; else if (run) { runs.push(run); run = 0; } } }
    if (!runs.length) return 0;
    runs.sort((a, c) => a - c);
    const cnt = {}; runs.forEach(r => cnt[r] = (cnt[r] || 0) + 1);
    const n = runs.length; let r0 = runs[0];
    for (const r of Object.keys(cnt).map(Number).sort((a, c) => a - c)) if (cnt[r] >= n * 0.04 && r >= 2) { r0 = r; break; }
    const small = runs.filter(r => r >= r0 && r <= r0 * 1.45);
    return small.reduce((a, c) => a + c, 0) / small.length;
  }

  // Split a line into glyph blobs and sample each onto the font grid.
  function readLine(img, b, ink, unitHint) {
    const u = unitHint || unitOf(img, b, ink);
    if (!u) return { u: 0, glyphs: [] };
    const cols = [];
    for (let x = b.x0; x < b.x1; x++) { let on = 0, top = 1e9, bot = -1; for (let y = b.y0; y < b.y1; y++) if (ink(x, y)) { on = 1; if (y < top) top = y; bot = y; } cols.push(on ? [top, bot] : null); }
    const blobs = []; let s = -1;
    for (let i = 0; i <= cols.length; i++) {
      if (i < cols.length && cols[i]) { if (s < 0) s = i; }
      else if (s >= 0) { let top = 1e9, bot = -1; for (let k = s; k < i; k++) { top = Math.min(top, cols[k][0]); bot = Math.max(bot, cols[k][1]); } blobs.push({ x0: b.x0 + s, x1: b.x0 + i - 1, top, bot }); s = -1; }
    }
    if (!blobs.length) return { u, glyphs: [] };
    // Baseline: most common glyph bottom (allowing a pixel of slop).
    const bots = blobs.map(g => g.bot); const score = v => bots.filter(w => Math.abs(w - v) <= u * 0.4).length;
    let base = bots[0]; for (const v of bots) if (score(v) > score(base) || (score(v) === score(base) && v > base)) base = v;
    const baseEdge = base + 1;
    const glyphs = blobs.map((g, i) => {
      const w = g.x1 - g.x0 + 1, n = Math.max(1, Math.round(w / u));
      const grid = [];
      for (let j = 0; j < NROWS; j++) {
        const cy = Math.round(baseEdge - ROWS_ABOVE * u + (j + 0.5) * u);
        let row = "";
        for (let k = 0; k < n; k++) { const cx = Math.round(g.x0 + (k + 0.5) * w / n); row += (cy >= b.y0 - 1 && cy < img.height && cy >= 0 && ink(Math.min(cx, img.width - 1), cy)) ? "#" : "."; }
        grid.push(row);
      }
      const gapBefore = i ? (g.x0 - blobs[i - 1].x1 - 1) / u : 0;
      return { x0: g.x0, x1: g.x1, cx: (g.x0 + g.x1) / 2, top: g.top, bot: g.bot, n, grid, gapBefore };
    });
    return { u, base: baseEdge, glyphs };
  }

  function dist(a, b) {
    if (a.length !== b.length) return 1e9;
    let d = 0; for (let j = 0; j < a.length; j++) for (let k = 0; k < a[j].length; k++) if (a[j][k] !== b[j][k]) d++;
    return d;
  }
  // Template set: {char: [grid,...]}; grids are arrays of row strings.
  function classify(glyph, font) {
    let best = null, bd = 1e9, second = 1e9;
    for (const ch in font) for (const t of font[ch]) {
      if (t[0].length !== glyph.n) continue;
      const d = dist(glyph.grid, t);
      if (d < bd) { second = bd; bd = d; best = ch; } else if (d < second && ch !== best) second = d;
    }
    const cells = NROWS * glyph.n;
    const ok = best !== null && bd <= Math.max(2, cells * 0.12);
    return { ch: ok ? best : "?", d: bd, margin: second - bd };
  }

  // Turn a read line into words: [{text, x0, x1, cx, conf}] split on gaps of 2.2+ units.
  function toWords(line, font, spaceUnits) {
    const sp = spaceUnits || 2.2; const words = []; let cur = null;
    for (const g of line.glyphs) {
      const c = classify(g, font);
      if (!cur || g.gapBefore >= sp) { cur = { text: "", x0: g.x0, x1: g.x1, glyphs: [], unsure: 0, bigGap: g.gapBefore }; words.push(cur); }
      cur.text += c.ch; cur.x1 = g.x1; cur.glyphs.push({ g, c }); if (c.ch === "?" || c.margin < 3) cur.unsure++;
    }
    words.forEach(w => w.cx = (w.x0 + w.x1) / 2);
    return words;
  }


  // ---------- Layout-free reading: connected components -> glyphs -> words ----------
  // Build a cleaned ink mask for a rectangle, removing long straight runs (box borders, panel lines).
  function cleanMask(img, r, ink, u) {
    const W = r.x1 - r.x0, H = r.y1 - r.y0, m = new Uint8Array(W * H);
    for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) if (ink(r.x0 + x, r.y0 + y)) m[y * W + x] = 1;
    const out = m.slice(), LH = Math.round(u * 10.5), LV = Math.round(u * 9.5);
    for (let y = 0; y < H; y++) { let s = -1; for (let x = 0; x <= W; x++) { const on = x < W && m[y * W + x]; if (on && s < 0) s = x; if (!on && s >= 0) { if (x - s >= LH) for (let k = s; k < x; k++) out[y * W + k] = 0; s = -1; } } }
    for (let x = 0; x < W; x++) { let s = -1; for (let y = 0; y <= H; y++) { const on = y < H && m[y * W + x]; if (on && s < 0) s = y; if (!on && s >= 0) { if (y - s >= LV) for (let k = s; k < y; k++) out[k * W + x] = 0; s = -1; } } }
    return { m: out, W, H, x0: r.x0, y0: r.y0 };
  }
  function components(M) {
    const { m, W, H } = M, lab = new Int32Array(W * H), comps = [], st = new Int32Array(W * H);
    let n = 0;
    for (let i = 0; i < W * H; i++) {
      if (!m[i] || lab[i]) continue;
      n++; let sp = 0; st[sp++] = i; lab[i] = n; let x0 = 1e9, x1 = -1, y0 = 1e9, y1 = -1, cnt = 0;
      while (sp) {
        const p = st[--sp], x = p % W, y = (p - x) / W; cnt++;
        if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y;
        for (let dy = -1; dy <= 1; dy++) for (let dx = -1; dx <= 1; dx++) {
          const xx = x + dx, yy = y + dy; if (xx < 0 || yy < 0 || xx >= W || yy >= H) continue;
          const q = yy * W + xx; if (m[q] && !lab[q]) { lab[q] = n; st[sp++] = q; }
        }
      }
      comps.push({ x0, x1, y0, y1, cnt });
    }
    return comps;
  }
  // Returns words: [{text, x0,x1,y0,y1,cx,cy, glyphs, unsure}], in page coordinates.
  function readWords(img, r, ink, u, font, opts) {
    opts = opts || {};
    const M = cleanMask(img, r, ink, u);
    let cs = components(M).filter(c => c.cnt >= u * u * 0.6);
    // Merge parts stacked in the same column (i, j, :, ;, ?, !, =) into one glyph.
    cs.sort((a, b) => a.x0 - b.x0 || a.y0 - b.y0);
    const gl = [];
    for (const c of cs) {
      const g = gl.find(g => Math.min(g.x1, c.x1) - Math.max(g.x0, c.x0) >= -0.5 * u && Math.min(g.x1, c.x1) - Math.max(g.x0, c.x0) >= 0.4 * Math.min(g.x1 - g.x0, c.x1 - c.x0)
        && (c.y0 - g.y1 <= 2.6 * u && g.y0 - c.y1 <= 2.6 * u) && Math.max(g.y1, c.y1) - Math.min(g.y0, c.y0) <= 9.5 * u);
      if (g) { g.x0 = Math.min(g.x0, c.x0); g.x1 = Math.max(g.x1, c.x1); g.y0 = Math.min(g.y0, c.y0); g.y1 = Math.max(g.y1, c.y1); }
      else gl.push({ ...c });
    }
    // Drop things too big to be text.
    const glyphs = gl.filter(g => g.y1 - g.y0 <= 9.5 * u && g.x1 - g.x0 <= 10 * u);
    // Words: horizontally adjacent glyphs that overlap vertically.
    glyphs.sort((a, b) => a.x0 - b.x0);
    const words = [];
    for (const g of glyphs) {
      const h = g.y1 - g.y0;
      let w = null;
      for (const cand of words) {
        const last = cand.gs[cand.gs.length - 1];
        const gap = (g.x0 - last.x1 - 1) / u;
        const ov = Math.min(cand.y1, g.y1) - Math.max(cand.y0, g.y0);
        if (gap > -0.5 && gap < (opts.space || 3.5) && ov >= 0.45 * Math.min(h, cand.y1 - cand.y0) - 1) { w = cand; break; }
      }
      if (!w) { w = { gs: [], y0: g.y0, y1: g.y1 }; words.push(w); }
      w.gs.push(g); w.y0 = Math.min(w.y0, g.y0); w.y1 = Math.max(w.y1, g.y1);
    }
    // Baseline per word: most common glyph bottom.
    for (const w of words) {
      const bots = w.gs.map(g => g.y1); const sc = v => bots.filter(b => Math.abs(b - v) <= u * 0.4).length;
      let base = bots[0]; for (const v of bots) if (sc(v) > sc(base) || (sc(v) === sc(base) && v > base)) base = v;
      w.base = base + 1; w.baseVotes = sc(base);
    }
    // Short words borrow the baseline of a confident word on the same row.
    for (const w of words) if (w.baseVotes < 2) {
      const ref = words.filter(o => o !== w && o.baseVotes >= 2 && Math.abs(o.base - w.base) <= 3 * u).sort((a, b) => Math.abs(a.gs[0].x0 - w.gs[0].x0) - Math.abs(b.gs[0].x0 - w.gs[0].x0))[0];
      if (ref) w.base = ref.base;
    }
    const res = [];
    for (const w of words) {
      let text = "", unsure = 0; const gg = [];
      w.gs.forEach((g, i) => {
        const wid = g.x1 - g.x0 + 1, n = Math.max(1, Math.round(wid / u)); const grid = [];
        for (let j = 0; j < NROWS; j++) {
          const cy = Math.round(w.base - ROWS_ABOVE * u + (j + 0.5) * u); let row = "";
          for (let k = 0; k < n; k++) { const cx = Math.round(g.x0 + (k + 0.5) * wid / n); row += (cy >= 0 && cy < M.H && M.m[cy * M.W + cx]) ? "#" : "."; }
          grid.push(row);
        }
        const gi = { n, grid, gapBefore: i ? (g.x0 - w.gs[i - 1].x1 - 1) / u : 0 };
        const c = font ? classify(gi, font) : { ch: "?", d: 0, margin: 99 };
        text += c.ch; if (c.ch === "?" || c.d > 1) unsure++; gg.push({ ...gi, c, x0: g.x0 + M.x0, x1: g.x1 + M.x0 });
      });
      const x0 = w.gs[0].x0 + M.x0, x1 = w.gs[w.gs.length - 1].x1 + M.x0;
      res.push({ text, x0, x1, cx: (x0 + x1) / 2, y0: w.y0 + M.y0, y1: w.y1 + M.y0, base: w.base + M.y0, cy: w.base + M.y0 - 3.5 * u, glyphs: gg, unsure });
    }
    res.sort((a, b) => a.base - b.base || a.x0 - b.x0);
    return res;
  }
  // Group words into rows (same baseline within tolerance), left to right.
  function rows(words, u, tol) {
    const out = [];
    for (const w of [...words].sort((a, b) => a.base - b.base)) {
      const r = out.find(r => Math.abs(r.base - w.base) <= (tol || 2.5) * u);
      if (r) { r.words.push(w); r.base = (r.base * (r.words.length - 1) + w.base) / r.words.length; } else out.push({ base: w.base, words: [w] });
    }
    out.forEach(r => r.words.sort((a, b) => a.x0 - b.x0));
    return out.sort((a, b) => a.base - b.base);
  }

  return { cleanMask, components, readWords, rows, inkOnBlue, inkOnWhite, isWhite, px, findLines, unitOf, readLine, classify, toWords, dist, NROWS, ROWS_ABOVE };
});
