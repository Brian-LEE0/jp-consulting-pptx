// jp_deck_lib.js — Japanese consulting-style deck helpers on top of pptxgenjs.
//
//   const { createDeck } = require("<skill dir>/scripts/jp_deck_lib.js");
//   const d = createDeck({ font: "biz-ud", title: "…", company: "…" });
//   const s = d.content({ title: "…", lead: "…", section: "…" });
//   d.bullets(s, [...], d.L.body);
//   d.note(s, ["出所：…", "注：…"]);
//   await d.finish("out.pptx");           // writes + post-processes (theme, ea font, lang, kinsoku)
//
// Design rules baked in (see references/beautify.md): left-aligned titles, no accent stripes,
// no underline under titles, one accent colour, tinted surfaces instead of borders-on-one-side,
// Arial for Latin/numerals + a Japanese gothic for East Asian text.

const path = require("path");
const { spawnSync } = require("child_process");
const pptxgen = require("pptxgenjs");

// ---------- fonts -------------------------------------------------------------------------
// ea = East Asian font written into the theme; latin = Latin/numerals font.
// Names must match what is installed on the *reader's* PC, not on this sandbox.
const FONTS = {
  "biz-ud": { ea: "BIZ UDPゴシック", latin: "Arial" }, // Win10+/Mac(Office) friendly, clean numerals
  "yu-gothic": { ea: "游ゴシック", latin: "Arial" }, // PowerPoint default; wide, light
  meiryo: { ea: "メイリオ", latin: "Arial" }, // very common in Japanese corporate decks
  "noto-sans-jp": { ea: "Noto Sans JP", latin: "Arial" }, // only if the client PCs have it
};

// ---------- palettes ----------------------------------------------------------------------
// One dominant ink colour, one sharp accent, a gray ramp. Hex without "#".
const PALETTES = {
  ink: {
    dk1: "262626", lt1: "FFFFFF", dk2: "17294D", lt2: "F2F3F5",
    accent1: "17294D", accent2: "C8452F", accent3: "5B6068", accent4: "8A8F98", accent5: "D5D8DD", accent6: "7A9CC6",
    hlink: "17294D", folHlink: "5B6068",
  },
  moss: {
    dk1: "262626", lt1: "FFFFFF", dk2: "24442F", lt2: "F1F3F0",
    accent1: "24442F", accent2: "B8832A", accent3: "5B6068", accent4: "8A8F98", accent5: "D5D8DD", accent6: "7FA58B",
    hlink: "24442F", folHlink: "5B6068",
  },
  mono: {
    dk1: "1F1F1F", lt1: "FFFFFF", dk2: "333333", lt2: "F2F2F2",
    accent1: "333333", accent2: "C8452F", accent3: "666666", accent4: "999999", accent5: "D9D9D9", accent6: "B3B3B3",
    hlink: "333333", folHlink: "666666",
  },
};

// ---------- geometry (inches, LAYOUT_WIDE 13.333 x 7.5) ------------------------------------
const W = 13.333, H = 7.5, MX = 0.6;
const L = {
  W, H, MX,
  GAP: 0.3,
  title: { x: MX, y: 0.4, w: W - 2 * MX, h: 0.95 },
  lead: { x: MX, y: 1.4, w: W - 2 * MX, h: 0.4 },
  body: { x: MX, y: 1.95, w: W - 2 * MX, h: 4.3 },
  note: { x: MX, y: 6.4, w: W - 2 * MX - 0.8, h: 0.5 },
  pageNo: { x: W - MX - 0.6, y: 7.0, w: 0.6, h: 0.3 },
  footer: { x: MX, y: 7.0, w: 8, h: 0.3 },
};

const SIZE = { cover: 36, sectionTitle: 32, title: 24, lead: 14, body: 14, sub: 12, note: 10, kpi: 40 };


// ---------- title line-breaking -------------------------------------------------------------
// Width in em: full-width/CJK = 1, ASCII digit/letter ≈ 0.55, space ≈ 0.3, other ASCII ≈ 0.5.
function emWidth(str) {
  let w = 0;
  for (const ch of str) {
    const c = ch.codePointAt(0);
    if (c === 0x20) w += 0.3;
    else if (c < 0x80) w += /[0-9A-Za-z]/.test(ch) ? 0.55 : 0.5;
    else if (c >= 0xff61 && c <= 0xff9f) w += 0.5; // half-width kana
    else w += 1;
  }
  return w;
}
// Split an action title into ≤2 balanced lines at a phrase boundary (after 、 or a case particle),
// so PowerPoint never leaves a 3-5 character orphan on line 2. Returns [line] or [line1, line2].
function balanceTitle(text, capEm) {
  const total = emWidth(text);
  if (total <= capEm * 0.97) return [text];
  const chars = Array.from(text);
  const P = "はがをにでともへ", NOSPLIT_NEXT = "はがをにでともへのっゃゅょ、。）」』】";
  let best = null;
  for (let i = 1; i < chars.length - 2; i++) {
    const cur = chars[i - 1], nxt = chars[i];
    const okCut = cur === "、" || (P.includes(cur) && !NOSPLIT_NEXT.includes(nxt));
    if (!okCut) continue;
    if (/[0-9A-Za-z%]/.test(cur) && /[0-9A-Za-z%]/.test(nxt)) continue;
    const left = emWidth(chars.slice(0, i).join("")), right = total - left;
    if (left > capEm * 0.97 || right > capEm * 0.97) continue;
    const score = Math.abs(left - right) - (cur === "、" ? 3 : 0);
    if (!best || score < best.score) best = { i, score };
  }
  if (!best) return [text];
  return [chars.slice(0, best.i).join("").replace(/\s+$/, ""), chars.slice(best.i).join("")];
}

function createDeck(opts = {}) {
  const fontKey = opts.font || "biz-ud";
  const FONT = FONTS[fontKey] || { ea: fontKey, latin: "Arial" }; // allow a literal font name
  const THEME = { name: opts.themeName || "JPConsulting", colors: PALETTES[opts.palette || "ink"] };

  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.title = opts.title || "";
  pres.author = opts.author || "";
  pres.company = (opts.company || "").replace(/&/g, "&amp;");
  pres.theme = { headFontFace: FONT.latin, bodyFontFace: FONT.latin };
  const C = pres.SchemeColor;
  const hex = THEME.colors; // for hex-only options (lines, tables, charts)

  // ---------- layouts (frames only; content is composed per slide) ----------
  pres.defineSlideMaster({
    title: "JP_COVER",
    background: { color: hex.dk2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: MX, y: 2.3, w: 10.5, h: 1.8, fontSize: SIZE.cover, bold: true, color: C.background1, margin: 0, valign: "bottom", align: "left" }, text: "" } },
      { placeholder: { options: { name: "subtitle", type: "body", x: MX, y: 4.3, w: 10.5, h: 0.8, fontSize: 16, color: C.background2, margin: 0, valign: "top", align: "left" }, text: "" } },
      { placeholder: { options: { name: "meta", type: "body", x: MX, y: 6.5, w: 8, h: 0.5, fontSize: 12, color: C.background2, margin: 0, valign: "bottom", align: "left" }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "JP_SECTION",
    background: { color: hex.lt2 },
    objects: [
      { placeholder: { options: { name: "secno", type: "body", x: MX, y: 2.2, w: 3, h: 1.0, fontSize: 54, bold: true, color: C.accent2, margin: 0, valign: "bottom", align: "left" }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: MX, y: 3.3, w: 11, h: 1.4, fontSize: SIZE.sectionTitle, bold: true, color: C.text2, margin: 0, valign: "top", align: "left" }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "JP_CONTENT",
    background: { color: hex.lt1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", ...L.title, fontSize: SIZE.title, bold: true, color: C.text2, margin: 0, valign: "top", align: "left" }, text: "" } },
      { placeholder: { options: { name: "lead", type: "body", ...L.lead, fontSize: SIZE.lead, color: C.accent3, margin: 0, valign: "top", align: "left" }, text: "" } },
      ...(opts.footerText
        ? [{ text: { text: opts.footerText, options: { ...L.footer, fontSize: SIZE.note, color: C.accent4, margin: 0, valign: "middle", align: "left" } } }]
        : []),
    ],
    slideNumber: { x: L.pageNo.x, y: L.pageNo.y, w: L.pageNo.w, h: L.pageNo.h, fontSize: SIZE.note, color: C.accent4, align: "right" },
  });

  // ---------- slide factories ----------
  let secCount = 0;
  const sections = new Set();
  const ensureSection = (title) => { if (title && !sections.has(title)) { pres.addSection({ title }); sections.add(title); } };
  const api = { pres, C, THEME, L, SIZE, FONT };

  api.section = (title) => {
    secCount += 1;
    ensureSection(title);
    const s = pres.addSlide({ masterName: "JP_SECTION", sectionTitle: title });
    s.addText(String(secCount).padStart(2, "0"), { placeholder: "secno" });
    s.addText(title, { placeholder: "title" });
    return s;
  };

  api.cover = ({ title, subtitle = "", meta = "", section = "表紙" }) => {
    ensureSection(section);
    const s = pres.addSlide({ masterName: "JP_COVER", sectionTitle: section });
    s.addText(title, { placeholder: "title" });
    if (subtitle) s.addText(subtitle, { placeholder: "subtitle" });
    if (meta) s.addText(meta, { placeholder: "meta" });
    return s;
  };

  // A content slide: action title (+ optional lead line). Returns the slide.
  api.content = ({ title, lead = "", section }) => {
    ensureSection(section);
    const s = pres.addSlide({ masterName: "JP_CONTENT", sectionTitle: section });
    const parts = balanceTitle(title, (L.title.w * 72) / SIZE.title);
    if (emWidth(title) > 2 * (L.title.w * 72) / SIZE.title) console.warn(`[jp_deck_lib] title exceeds 2 lines — shorten it: ${title}`);
    s.addText(parts.length === 1 ? title : [{ text: parts[0] }, { text: parts[1], options: { softBreakBefore: true } }], { placeholder: "title" });
    if (lead) s.addText(lead, { placeholder: "lead" });
    return s;
  };

  // ---------- primitives ----------
  const box = (r) => ({ x: r.x, y: r.y, w: r.w, h: r.h });

  api.text = (s, text, r, o = {}) =>
    s.addText(text, {
      ...box(r), isTextBox: true, margin: 0, fontSize: o.size || SIZE.body, bold: !!o.bold,
      color: o.color || C.text1, align: o.align || "left", valign: o.valign || "top",
      lineSpacingMultiple: o.line || 1.15, objectName: o.name || "text", fit: "none",
    });

  // bullets: strings or { t, lv: 0|1, b }. Level-0 uses •, level-1 uses –. Left-aligned, 1.15 leading.
  api.bullets = (s, items, r, o = {}) => {
    const size = o.size || SIZE.body;
    const runs = items.map((it, i) => {
      const n = typeof it === "string" ? { t: it } : it;
      const lv = n.lv || 0;
      return {
        text: n.t,
        options: {
          bullet: lv === 0 ? { characterCode: "2022", indent: 16 } : { characterCode: "2013", indent: 16 },
          indentLevel: lv, bold: !!n.b, fontSize: lv === 0 ? size : size - 2,
          color: lv === 0 ? C.text1 : C.accent3,
          breakLine: i < items.length - 1, paraSpaceAfter: lv === 0 ? 8 : 4,
        },
      };
    });
    s.addText(runs, {
      ...box(r), isTextBox: true, margin: 0, valign: "top", align: "left",
      lineSpacingMultiple: 1.15, objectName: o.name || "bullets", fit: "none",
    });
  };

  // Small bold block heading (no underline, no stripe).
  api.label = (s, text, r, o = {}) =>
    api.text(s, text, r, { size: o.size || 16, bold: true, color: C.text2, name: o.name || "label" });

  // Unit / caption line above a chart or table: "(単位：億円)"
  api.unit = (s, text, r) => api.text(s, text, r, { size: SIZE.sub, color: C.accent3, name: "unit" });

  // 出所・注記 block in the note zone. lines: ["出所：…", "注：…"]
  api.note = (s, lines) =>
    s.addText(
      lines.map((t, i) => ({ text: t, options: { breakLine: i < lines.length - 1 } })),
      { ...box(L.note), isTextBox: true, margin: 0, fontSize: SIZE.note, color: C.accent3, valign: "bottom", align: "left", objectName: "source", fit: "none" }
    );

  // 示唆 (so-what) box: tinted surface, bold navy text, small label chip on the left.
  api.takeaway = (s, text, r, o = {}) => {
    const rr = r || { x: L.body.x, y: L.body.y + L.body.h - 0.85, w: L.body.w, h: 0.85 };
    const lab = o.label || "示唆";
    s.addShape(pres.ShapeType.rect, { ...box(rr), fill: { color: C.background2 }, line: { type: "none" }, objectName: "takeaway-surface" });
    s.addText(lab, { x: rr.x + 0.25, y: rr.y, w: 0.9, h: rr.h, isTextBox: true, margin: 0, fontSize: SIZE.sub, bold: true, color: C.accent2, valign: "middle", align: "left", objectName: "takeaway-label" });
    s.addText(text, { x: rr.x + 1.25, y: rr.y, w: rr.w - 1.5, h: rr.h, isTextBox: true, margin: 0, fontSize: 16, bold: true, color: C.text2, valign: "middle", align: "left", lineSpacingMultiple: 1.15, objectName: "takeaway-text", fit: "none" });
  };

  // A negative or near-zero box height makes PowerPoint refuse to open the file ("could not open"),
  // so fail at build time with the minimum rect height instead of writing it.
  const MIN_ITEMS_H = 0.3;
  const minH = (h, where, hint) => {
    if (h < MIN_ITEMS_H) throw new Error(`${where}: items area is ${h.toFixed(2)}in (< ${MIN_ITEMS_H}in). Use ${hint}.`);
    return h;
  };

  // N-column block: tinted head + hairline-bordered body (+ optional verdict strip `foot`).
  // cols: [{ head, items:[…], foot?, hl? }]
  api.columns = (s, cols, r, o = {}) => {
    const gap = L.GAP, n = cols.length, cw = (r.w - gap * (n - 1)) / n, headH = o.headH || 0.55, footH = 0.65;
    cols.forEach((c, i) => {
      const x = r.x + i * (cw + gap);
      s.addText(c.head, { x, y: r.y, w: cw, h: headH, isTextBox: true, margin: [11, 11, 0, 0], shape: pres.ShapeType.rect, fill: { color: c.hl ? C.accent1 : C.background2 }, color: c.hl ? C.background1 : C.text2, bold: true, fontSize: 16, valign: "middle", align: "left", objectName: `col-head-${i + 1}`, fit: "none" });
      s.addShape(pres.ShapeType.rect, { x, y: r.y + headH, w: cw, h: r.h - headH, fill: { color: C.background1 }, line: { color: hex.accent5, width: 0.75 }, objectName: `col-body-${i + 1}` });
      const itemsH = minH(r.h - headH - 0.4 - (c.foot ? footH + 0.1 : 0), `columns[${i}]`, `h ≥ ${(headH + 0.4 + (c.foot ? footH + 0.1 : 0) + MIN_ITEMS_H).toFixed(2)}`);
      if (c.items && c.items.length) api.bullets(s, c.items, { x: x + 0.2, y: r.y + headH + 0.2, w: cw - 0.4, h: itemsH }, { size: o.size || SIZE.body, name: `col-items-${i + 1}` });
      if (c.foot) s.addText(c.foot, { x: x + 0.2, y: r.y + r.h - footH - 0.2, w: cw - 0.4, h: footH, isTextBox: true, margin: [11, 11, 0, 0], shape: pres.ShapeType.rect, fill: { color: C.background2 }, color: c.hl ? C.accent2 : C.text2, bold: true, fontSize: 14, valign: "middle", align: "left", objectName: `col-foot-${i + 1}`, fit: "none" });
    });
  };

  // Process flow: first step homePlate, rest chevron. steps: [{ head, items?:[…], out?: "成果物", hl? }]
  api.chevrons = (s, steps, r, o = {}) => {
    const n = steps.length, overlap = 0.12, cw = (r.w + overlap * (n - 1)) / n, hh = o.headH || 0.8, outH = 0.85;
    const hasOut = steps.some((st) => st.out);
    steps.forEach((st, i) => {
      const x = r.x + i * (cw - overlap);
      s.addText(st.head, {
        x, y: r.y, w: cw, h: hh, isTextBox: true, shape: i === 0 ? pres.ShapeType.homePlate : pres.ShapeType.chevron,
        fill: { color: st.hl ? C.accent1 : C.accent5 }, color: st.hl ? C.background1 : C.text2, bold: true, fontSize: 14,
        align: "center", valign: "middle", margin: [4, 4, 0, 0], objectName: `step-${i + 1}`, fit: "none",
      });
      const bw = cw - overlap - 0.1;
      if (st.items && st.items.length) api.bullets(s, st.items, { x, y: r.y + hh + 0.25, w: bw, h: minH(r.h - hh - 0.25 - (hasOut ? outH + 0.2 : 0), `chevrons[${i}]`, `h ≥ ${(hh + 0.25 + (hasOut ? outH + 0.2 : 0) + MIN_ITEMS_H).toFixed(2)} or a smaller headH`) }, { size: o.size || 14, name: `step-items-${i + 1}` });
      if (st.out) s.addText([{ text: "成果物", options: { fontSize: 10, color: C.accent3, breakLine: true } }, { text: st.out, options: { fontSize: 13, bold: true, color: C.text2 } }],
        { x, y: r.y + r.h - outH, w: bw, h: outH, isTextBox: true, margin: [10, 10, 4, 4], shape: pres.ShapeType.rect, fill: { color: C.background2 }, valign: "middle", align: "left", objectName: `step-out-${i + 1}`, fit: "none" });
    });
  };

  // Table: header row = tinted surface + bold; hairline row rules; numbers right-aligned.
  // rows[0] is the header. opts.numCols = indexes of numeric columns. opts.hlRow = highlight row index.
  api.table = (s, rows, r, o = {}) => {
    const numCols = new Set(o.numCols || []);
    const none = { type: "none" };
    const rule = { type: "solid", pt: 0.75, color: hex.accent5 };
    const cells = rows.map((row, ri) =>
      row.map((v, ci) => ({
        text: String(v),
        options: {
          bold: ri === 0 || (o.hlRow === ri), color: ri === 0 ? C.text2 : C.text1,
          fill: ri === 0 ? { color: hex.lt2 } : (o.hlRow === ri ? { color: hex.lt2 } : { color: hex.lt1 }),
          align: numCols.has(ci) ? "right" : "left", valign: "middle", fontSize: o.size || 13,
          border: [none, none, rule, none], margin: [0.06, 0.12, 0.06, 0.12],
        },
      }))
    );
    s.addTable(cells, { x: r.x, y: r.y, w: r.w, colW: o.colW, rowH: o.rowH || 0.5, objectName: o.name || "table" });
  };

  // Bar chart. data: { labels:[…], series:[{ name, values:[…] }] }.  One series + hi → highlight one bar.
  api.barChart = (s, data, r, o = {}) => {
    const single = data.series.length === 1;
    const colors = single
      ? data.labels.map((_, i) => (o.hi === i ? hex.accent2 : hex.accent4))
      : data.series.map((_, i) => [hex.accent1, hex.accent6, hex.accent4, hex.accent5][i % 4]);
    s.addChart(
      pres.charts.BAR,
      data.series.map((se) => ({ name: se.name, labels: data.labels, values: se.values })),
      {
        ...box(r), barDir: o.horizontal ? "bar" : "col", chartColors: colors, barGapWidthPct: 60,
        showTitle: false, showLegend: !single, legendPos: "t", legendFontSize: 12, legendFontFace: "+mn-lt", legendColor: hex.accent3,
        showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 12, dataLabelFontFace: "+mn-lt", dataLabelColor: hex.dk1,
        dataLabelFormatCode: o.fmt || "#,##0",
        catAxisLabelFontSize: 12, catAxisLabelFontFace: "+mn-lt", catAxisLabelColor: hex.accent3,
        valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" },
        catAxisLineShow: true, valAxisLineShow: false,
      }
    );
  };

  // Big-number callout (use sparingly; max 3 per slide).
  api.kpi = (s, { value, unit = "", label = "" }, r) => {
    s.addText([{ text: value, options: { fontSize: SIZE.kpi, bold: true, color: C.text2 } }, { text: unit, options: { fontSize: 16, bold: true, color: C.text2 } }],
      { x: r.x, y: r.y, w: r.w, h: 0.8, isTextBox: true, margin: 0, valign: "bottom", align: "left", objectName: "kpi-value", fit: "none" });
    s.addText(label, { x: r.x, y: r.y + 0.85, w: r.w, h: r.h - 0.85, isTextBox: true, margin: 0, fontSize: SIZE.sub, color: C.accent3, valign: "top", align: "left", objectName: "kpi-label", fit: "none" });
  };

  // ---------- output ----------
  api.finish = async (file) => {
    await pres.writeFile({ fileName: file });
    const cfg = { ea: FONT.ea, latin: FONT.latin, theme: THEME };
    const py = process.env.PYTHON || "python3";
    const res = spawnSync(py, [path.join(__dirname, "postprocess_jp.py"), file, "--config", JSON.stringify(cfg)], { encoding: "utf8" });
    process.stdout.write(res.stdout || "");
    if (res.status !== 0) throw new Error("postprocess_jp.py failed:\n" + (res.stderr || res.stdout));
    return file;
  };

  return api;
}

module.exports = { createDeck, balanceTitle, emWidth, FONTS, PALETTES, L, SIZE };
