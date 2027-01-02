// O‘zbekiston tarixi – DTM qo‘llanmasi: DSL (.md) → DOCX
// node build.js out.docx [index.json]
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType,
  ShadingType, BorderStyle, AlignmentType, HeadingLevel, TableOfContents,
  Header, Footer, PageNumber, TabStopType, LevelFormat, VerticalAlign,
  PageBreak, TableLayoutType, SectionType, PositionalTab, PositionalTabAlignment,
  PositionalTabRelativeTo, PositionalTabLeader, LineRuleType,
} = require("docx");

const OUT = process.argv[2] || "out.docx";
const IDX = process.argv[3] && fs.existsSync(process.argv[3]) ? JSON.parse(fs.readFileSync(process.argv[3], "utf8")) : null;
const SRC = path.join(__dirname, "..", "manba");
const DATA = path.join(SRC, "data");

// ---------- Dizayn tokenlari ----------
const C = {
  navy: "1F3864", blue: "2E75B6", sky: "EAF2FA", skyHead: "D6E4F2",
  grey: "595959", greyMid: "8C8C8C", greyLine: "BFBFBF", greyBg: "F2F2F2",
  red: "B03A2E", redBg: "FBEDEB", navyBg: "E9EDF5", white: "FFFFFF", text: "1A1A1A",
  slate: "4A5D7E", slateBg: "EEF1F6", teal: "2F6F7E", tealBg: "EAF3F5",
  tzText: "8E2A20", tzBg: "FBE1DE", zebra: "F7F9FC",
};
const SERIF = "Times New Roman";
const SANS = "Arial";
const PAGE_W = 11906, PAGE_H = 16838, MARGIN = 1000;
const W = PAGE_W - 2 * MARGIN;
const SZ = { body: 23, box: 21, table: 19, tableHead: 18, label: 16 };

const ERA = {
  ilk: "Ilk o‘rta asrlar", arab: "Arab xalifaligi davri", mustaqil: "Mustaqil davlatlar davri",
  mogul: "Mo‘g‘ullar davri", temur: "Amir Temur va temuriylar davri", xonlik: "Uch xonlik davri",
  mustamlaka: "Mustamlaka davri", sovet: "Sovet davri",
};

// ---------- Yordamchilar ----------
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: none, bottom: none, left: none, right: none };
const thin = (color = C.greyLine) => ({ style: BorderStyle.SINGLE, size: 4, color });
const grid = (color = C.greyLine) => ({ top: thin(color), bottom: thin(color), left: thin(color), right: thin(color) });

// Inline: **qalin**, ==tuzoq==, {!izoh!}
function inl(text, base = {}) {
  const font = base.font || SERIF, size = base.size || SZ.body, color = base.color || C.text;
  const out = [];
  const re = /\*\*(.+?)\*\*|==(.+?)==|\{!(.+?)!\}/g;
  let last = 0, m;
  const plain = (t, extra = {}) => {
    if (!t) return;
    // ichki ** larni tuzoq/izoh ichida ham qo‘llab-quvvatlash
    const parts = t.split(/\*\*/);
    parts.forEach((pt, i) => pt && out.push(new TextRun({ text: pt, font, size, color, bold: base.bold || i % 2 === 1, ...extra })));
  };
  while ((m = re.exec(text))) {
    plain(text.slice(last, m.index));
    if (m[1] !== undefined) {
      if (/==|\{!/.test(m[1])) out.push(...inl(m[1], { ...base, bold: true }));
      else out.push(new TextRun({ text: m[1], font, size, color: base.boldColor || color, bold: true }));
    }
    else if (m[2] !== undefined) plain(m[2], { bold: true, color: C.tzText, shading: { type: ShadingType.CLEAR, fill: C.tzBg, color: "auto" } });
    else if (m[3] !== undefined) plain(" " + m[3], { font: SANS, italics: true, size: size - 3, color: C.red });
    last = re.lastIndex;
  }
  plain(text.slice(last));
  return out;
}
const stripMd = (t) => t.replace(/\*\*|==|\{!|!\}/g, "");

function P(text, o = {}) {
  return new Paragraph({
    children: Array.isArray(text) ? text : inl(text, o),
    alignment: o.align || AlignmentType.JUSTIFIED,
    spacing: { before: o.before || 0, after: o.after ?? 80, line: o.line || 260 },
    keepNext: o.keepNext, keepLines: true, indent: o.indent, numbering: o.numbering,
    heading: o.heading, pageBreakBefore: o.pageBreakBefore, border: o.border,
  });
}
const li = (text, level = 0, o = {}) => P(text, { ...o, numbering: { reference: "bul", level }, after: o.after ?? 40, align: AlignmentType.LEFT });
const gap = (after = 80) => new Paragraph({ children: [], spacing: { before: 0, after, line: 120 } });

function cell(content, o = {}) {
  const paras = (Array.isArray(content) ? content : [content]).map((t, i, arr) => new Paragraph({
    children: typeof t === "string" ? inl(t, { font: o.font || SANS, size: o.size || SZ.table, bold: o.bold, color: o.color }) : t,
    alignment: o.align || AlignmentType.LEFT,
    spacing: { before: 0, after: i === arr.length - 1 ? 0 : 30, line: 240 },
    keepLines: true,
  }));
  return new TableCell({
    children: paras, width: { size: o.w, type: WidthType.DXA },
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    borders: o.borders || grid(), columnSpan: o.span,
    margins: { top: o.mt ?? 45, bottom: o.mb ?? 45, left: o.ml ?? 90, right: o.mr ?? 90 },
    verticalAlign: o.valign || VerticalAlign.TOP,
  });
}
function widthsFrom(ratios, total = W) {
  const s = ratios.reduce((a, b) => a + b, 0);
  const ws = ratios.map((r) => Math.floor((r / s) * total));
  ws[ws.length - 1] = total - ws.slice(0, -1).reduce((a, b) => a + b, 0);
  return ws;
}
function dataTable(head, rows, o = {}) {
  const n = head.length, total = o.width || W;
  const all = [head, ...rows];
  const longest = head.map((_, i) => Math.max(...all.map((r) => Math.max(0, ...stripMd(r[i] || "").split(/\s+/).map((w) => w.length)))));
  const avg = head.map((h, i) => Math.max(6, Math.min(60, all.map((r) => stripMd(r[i] || "").length).reduce((a, b) => a + b, 0) / all.length)));
  const ratios = o.ratios && o.ratios.length === n ? o.ratios : avg;
  const minW = longest.map((l) => Math.min(l * 105 + 200, Math.floor(total / n * 1.5)));
  let ws = widthsFrom(ratios, total);
  for (let it = 0; it < 5; it++) {
    const deficit = ws.reduce((a, w, i) => a + Math.max(0, minW[i] - w), 0);
    if (!deficit) break;
    const spare = ws.reduce((a, w, i) => a + Math.max(0, w - minW[i]), 0);
    ws = ws.map((w, i) => (w < minW[i] ? minW[i] : Math.floor(w - (w - minW[i]) * Math.min(1, deficit / spare))));
  }
  ws[n - 1] = total - ws.slice(0, -1).reduce((a, b) => a + b, 0);
  const hf = o.headFill || C.navy;
  const hr = new TableRow({ tableHeader: true, cantSplit: true, children: head.map((h, i) => cell(h, {
    w: ws[i], fill: hf, color: C.white, bold: true, size: SZ.tableHead, borders: grid(hf), keepNext: true })) });
  const body = rows.map((r, ri) => new TableRow({ cantSplit: true, children: head.map((_, ci) => cell(r[ci] || "", {
    w: ws[ci], fill: ri % 2 ? C.zebra : undefined, bold: ci === 0 && o.firstBold !== false,
    color: ci === 0 && o.firstBold !== false ? C.navy : undefined, keepNext: ri < 1 })) }));
  return new Table({ width: { size: o.width || W, type: WidthType.DXA }, columnWidths: ws, rows: [hr, ...body], layout: TableLayoutType.FIXED });
}

const BOX = {
  warn: { line: C.red, fill: C.redBg, lab: C.red, label: "⚠ DIQQAT" },
  term: { line: C.greyMid, fill: C.greyBg, lab: C.grey, label: "ATAMA" },
  key: { line: C.navy, fill: C.navyBg, lab: C.navy, label: "XULOSA" },
  tip: { line: C.teal, fill: C.tealBg, lab: C.teal, label: "ESLAB QOLISH · darslikdan emas" },
  diff: { line: C.slate, fill: C.slateBg, lab: C.slate, label: "DARSLIKLARDA FARQ" },
  info: { line: C.blue, fill: C.sky, lab: C.blue, label: "MA’LUMOT" },
};
function box(kind, title, lines) {
  const K = BOX[kind] || BOX.info;
  const head = [new TextRun({ text: K.label, font: SANS, size: SZ.label, bold: true, color: K.lab, characterSpacing: 15 })];
  if (title) head.push(new TextRun({ text: "   " }), ...inl(title, { font: SANS, size: 20, bold: true, color: K.lab }));
  const children = [new Paragraph({ children: head, spacing: { before: 0, after: 40 }, keepLines: true })];
  lines.forEach((l, i) => children.push(new Paragraph({
    children: inl(l.text, { size: SZ.box }),
    numbering: l.bullet ? { reference: "bul", level: l.level || 0 } : undefined,
    alignment: AlignmentType.LEFT,
    spacing: { before: 0, after: i === lines.length - 1 ? 0 : 30, line: 250 },
    keepLines: true,
  })));
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W], layout: TableLayoutType.FIXED,
    rows: [new TableRow({ cantSplit: true, children: [new TableCell({
      children, width: { size: W, type: WidthType.DXA },
      shading: { fill: K.fill, type: ShadingType.CLEAR, color: "auto" },
      borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 24, color: K.line } },
      margins: { top: 70, bottom: 70, left: 160, right: 140 },
    })] })],
  });
}
function smallTitle(t, color = C.blue) {
  return new Paragraph({ keepNext: true, spacing: { before: 60, after: 40 }, children: inl(t, { font: SANS, size: 19, bold: true, color }) });
}
function timeline(title, rows) {
  const w1 = 1900, w3 = W - w1;
  const out = [];
  if (title) out.push(smallTitle("VAQT CHIZIG‘I · " + title));
  out.push(new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [w1, w3], layout: TableLayoutType.FIXED,
    rows: rows.map((r, i) => new TableRow({ cantSplit: true, children: [
      cell(r[0] || "", { w: w1, align: AlignmentType.RIGHT, bold: true, color: C.navy, size: 19, borders: noBorders, mt: 30, mb: 50, mr: 140, keepNext: i < rows.length - 1 }),
      cell([r[1] || "", ...(r[2] ? [[new TextRun({ text: "→ ", font: SANS, size: 18, color: C.blue, bold: true }), ...inl(r[2], { font: SANS, size: 18, color: C.grey })]] : [])], {
        w: w3, size: 19, mt: 30, mb: 50, ml: 160, keepNext: i < rows.length - 1,
        borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 18, color: C.blue } } }),
    ] })),
  }));
  return out;
}
function personCard(name, meta, fields) {
  const lw = 1700, vw = W - lw;
  const head = new TableRow({ cantSplit: true, children: [new TableCell({
    columnSpan: 2, width: { size: W, type: WidthType.DXA },
    shading: { fill: C.navy, type: ShadingType.CLEAR, color: "auto" }, borders: grid(C.navy),
    margins: { top: 60, bottom: 60, left: 120, right: 120 },
    children: [new Paragraph({ spacing: { after: 0 }, children: [
      ...inl(name, { font: SANS, size: 22, bold: true, color: C.white }),
      ...(meta ? [new TextRun({ text: "   ", font: SANS }), ...inl(meta, { font: SANS, size: 18, color: "D9E2F3" })] : []),
    ] })],
  })] });
  const rows = [head, ...fields.map((f, i) => new TableRow({ cantSplit: true, children: [
    cell(f[0], { w: lw, fill: C.skyHead, size: 18, bold: true, color: C.navy, keepNext: i < fields.length - 1 }),
    cell(f[1] || "", { w: vw, keepNext: i < fields.length - 1 }),
  ] }))];
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [lw, vw], rows, layout: TableLayoutType.FIXED });
}
function causeScheme(title, S, V, N) {
  const a = 360, col = Math.floor((W - 2 * a) / 3);
  const ws = [col, a, col, a, W - 2 * col - 2 * a];
  const c2 = Math.floor((W - a) / 2), ws2 = [c2, a, W - a - c2];
  const arrow = (w) => new TableCell({ width: { size: w, type: WidthType.DXA }, borders: noBorders, verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "►", font: SANS, size: 24, color: C.blue })] })] });
  const stage = (w, t, lines, fill, line) => new TableCell({
    width: { size: w, type: WidthType.DXA }, shading: { fill, type: ShadingType.CLEAR, color: "auto" },
    borders: { top: { style: BorderStyle.SINGLE, size: 18, color: line }, bottom: thin(fill), left: thin(fill), right: thin(fill) },
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [
      new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: t, font: SANS, size: SZ.label, bold: true, color: line })] }),
      ...(lines.length ? lines : ["—"]).map((l) => new Paragraph({ spacing: { after: 30, line: 235 }, numbering: { reference: "bul", level: 0 }, children: inl(l, { font: SANS, size: 18 }) })),
    ],
  });
  return [
    smallTitle((V.length ? "SABAB → VOQEA → NATIJA · " : "SABAB → NATIJA · ") + title),
    new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: V.length ? ws : ws2, layout: TableLayoutType.FIXED, rows: [new TableRow({ cantSplit: true, children: [
      ...(V.length ? [
        stage(ws[0], "SABABLAR", S, C.greyBg, C.greyMid), arrow(a),
        stage(ws[2], "VOQEA", V, C.sky, C.blue), arrow(a),
        stage(ws[4], "NATIJA VA OQIBAT", N, C.navyBg, C.navy),
      ] : [
        stage(ws2[0], "SABABLAR", S, C.greyBg, C.greyMid), arrow(a),
        stage(ws2[2], "NATIJA VA OQIBAT", N, C.navyBg, C.navy),
      ]),
    ] })] }),
  ];
}
function dateGrid(items, perRow = 4) {
  const ws = widthsFrom(Array(perRow).fill(1));
  const rows = [];
  for (let i = 0; i < items.length; i += perRow) {
    const sl = items.slice(i, i + perRow);
    while (sl.length < perRow) sl.push(null);
    rows.push(new TableRow({ cantSplit: true, children: sl.map((it, k) => new TableCell({
      width: { size: ws[k], type: WidthType.DXA },
      shading: it ? { fill: C.sky, type: ShadingType.CLEAR, color: "auto" } : undefined,
      borders: { top: { style: BorderStyle.SINGLE, size: 18, color: it ? C.blue : "FFFFFF" }, bottom: thin("FFFFFF"), left: thin("FFFFFF"), right: thin("FFFFFF") },
      margins: { top: 50, bottom: 60, left: 100, right: 80 },
      children: it ? [
        new Paragraph({ children: inl(it[0], { font: SANS, size: 24, bold: true, color: C.navy }), spacing: { after: 20 } }),
        new Paragraph({ children: inl(it[1] || "", { font: SANS, size: 17 }), spacing: { after: 0, line: 230 } }),
      ] : [new Paragraph({ children: [] })],
    })) }));
  }
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: ws, rows, layout: TableLayoutType.FIXED });
}
function tree(title, lines) {
  const out = [smallTitle("SHAJARA · " + (title || ""))];
  lines.forEach((l, i) => out.push(new Paragraph({
    children: [new TextRun({ text: l.depth ? "└ " : "■ ", font: SANS, size: 18, color: C.blue }), ...inl(l.text, { font: SANS, size: 20, bold: l.depth === 0 })],
    indent: { left: 200 + l.depth * 420 }, spacing: { after: 30 }, keepNext: i < lines.length - 1, keepLines: true,
  })));
  return out;
}

// ---------- DSL parser ----------
function parse(text) {
  const L = text.split(/\r?\n/);
  const nodes = [];
  let i = 0, tblSpec = null;
  const splitRow = (s) => s.replace(/^\|/, "").replace(/\|\s*$/, "").split("|").map((x) => x.trim());
  while (i < L.length) {
    let s = L[i];
    if (!s.trim()) { i++; continue; }
    if (/^<!--/.test(s)) {
      const m = s.match(/^<!--tbl\s*(\w*)\s*(?:w=([\d,]+))?\s*-->/);
      if (m) tblSpec = { fill: m[1], ratios: m[2] ? m[2].split(",").map(Number) : null };
      while (i < L.length && !/-->/.test(L[i])) i++;
      i++; continue;
    }
    let m;
    if ((m = s.match(/^#!\s+(.*)/))) { nodes.push({ t: "part", title: m[1].trim() }); i++; continue; }
    if ((m = s.match(/^#\s+(.*?)\s*(?:\{era=(\w+)\})?\s*$/))) { nodes.push({ t: "chapter", title: m[1], era: m[2] }); i++; continue; }
    if ((m = s.match(/^(#{2,4})\s+(.*)/))) { nodes.push({ t: "h", level: m[1].length, text: m[2].trim() }); i++; continue; }
    if ((m = s.match(/^:::\s+(\w+)\s*(.*)$/))) {
      const kind = m[1], arg = m[2].trim();
      const body = [];
      i++;
      while (i < L.length && L[i].trim() !== ":::") { if (L[i].trim()) body.push(L[i]); i++; }
      i++;
      if (kind === "timeline") nodes.push({ t: "timeline", title: arg, rows: body.map(splitRow) });
      else if (kind === "dates") nodes.push({ t: "dates", rows: body.map(splitRow) });
      else if (kind === "person") {
        const [name, ...meta] = arg.split("|");
        nodes.push({ t: "person", name: name.trim(), meta: meta.join("|").trim(), rows: body.map((b) => { const k = b.indexOf("|"); return [b.slice(0, k).trim(), b.slice(k + 1).trim()]; }) });
      } else if (kind === "cause") {
        const S = [], V = [], N = [];
        body.forEach((b) => { const k = b.indexOf("|"); const tag = b.slice(0, k).trim(); const v = b.slice(k + 1).trim(); ({ S, V, N }[tag] || V).push(v); });
        nodes.push({ t: "cause", title: arg, S, V, N });
      } else if (kind === "tree") {
        nodes.push({ t: "tree", title: arg, lines: body.map((b) => ({ depth: Math.floor((b.match(/^ */)[0].length) / 2), text: b.trim() })) });
      } else nodes.push({ t: "p", text: body.join(" ") });
      continue;
    }
    if (/^:::\s*$/.test(s)) { i++; continue; }
    if ((m = s.match(/^>\s*\[!(\w+)\]\s*(.*)$/))) {
      const kind = m[1], title = m[2].trim();
      const lines = [];
      i++;
      while (i < L.length && /^>/.test(L[i]) && !/^>\s*\[!/.test(L[i])) {
        const c = L[i].replace(/^>\s?/, "");
        if (c.trim()) {
          const bm = c.match(/^(\s*)-\s+(.*)/);
          if (bm) lines.push({ bullet: true, level: bm[1].length >= 2 ? 1 : 0, text: bm[2] });
          else lines.push({ text: c.trim() });
        }
        i++;
      }
      nodes.push({ t: "box", kind, title, lines });
      continue;
    }
    if (/^\|/.test(s)) {
      const rows = [];
      while (i < L.length && /^\|/.test(L[i])) { if (!/^\|[\s:|-]+\|?\s*$/.test(L[i])) rows.push(splitRow(L[i])); i++; }
      nodes.push({ t: "table", head: rows[0], rows: rows.slice(1), spec: tblSpec });
      tblSpec = null;
      continue;
    }
    if ((m = s.match(/^(\s*)[-*]\s+(.*)/))) { nodes.push({ t: "li", level: m[1].length >= 2 ? 1 : 0, text: m[2] }); i++; continue; }
    nodes.push({ t: "p", text: s.trim() }); i++;
  }
  return nodes;
}

// ---------- Render ----------
const collected = { warns: [], keys: [], tips: [], persons: [], terms: [], chapters: [] };
let chapNo = 0, partNo = 0, curChapter = null;
function render(nodes, ctx = {}) {
  const out = [];
  nodes.forEach((n, k) => {
    const next = nodes[k + 1];
    switch (n.t) {
      case "part": break;
      case "chapter": {
        chapNo++;
        curChapter = { no: chapNo, title: n.title, era: n.era, part: partNo };
        collected.chapters.push(curChapter);
        const label = `${chapNo}-MAVZU` + (n.era && ERA[n.era] ? "  ·  " + ERA[n.era].toUpperCase() : "");
        out.push(new Paragraph({ keepNext: true, spacing: { before: out.length || k ? 280 : 0, after: 0 },
          children: [new TextRun({ text: label, font: SANS, size: 16, bold: true, color: C.blue, characterSpacing: 20 })] }));
        out.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: `${chapNo}. ${n.title}` })] }));
        break;
      }
      case "h": {
        const h = ctx.shift ? Math.min(4, n.level + ctx.shift) : n.level + 1;
        const hl = { 2: HeadingLevel.HEADING_2, 3: HeadingLevel.HEADING_3, 4: HeadingLevel.HEADING_4, 5: HeadingLevel.HEADING_4 }[h];
        out.push(new Paragraph({ heading: hl, children: [new TextRun({ text: stripMd(n.text) })] }));
        break;
      }
      case "p": out.push(P(n.text, { after: 80 })); break;
      case "li": out.push(li(n.text, n.level, { after: next && next.t === "li" ? 30 : 90 })); break;
      case "box":
        if (curChapter && !ctx.noCollect) {
          if (n.kind === "warn") collected.warns.push({ ch: curChapter, title: n.title, lines: n.lines });
          if (n.kind === "key") collected.keys.push({ ch: curChapter, title: n.title, lines: n.lines });
          if (n.kind === "tip") collected.tips.push({ ch: curChapter, title: n.title, lines: n.lines });
          if (n.kind === "term") n.lines.forEach((l) => { const m = l.text.match(/^\*\*(.+?)\*\*/); if (m) collected.terms.push(stripMd(m[1])); });
        }
        out.push(box(n.kind, n.title, n.lines), gap(90));
        break;
      case "table": {
        const spec = n.spec || {};
        out.push(dataTable(n.head, n.rows, { ratios: spec.ratios, headFill: spec.fill === "blue" ? C.blue : C.navy }), gap(100));
        break;
      }
      case "timeline": out.push(...timeline(n.title, n.rows), gap(100)); break;
      case "dates": out.push(dateGrid(n.rows.map((r) => [r[0], r[1]])), gap(100)); break;
      case "person":
        if (!ctx.noCollect) collected.persons.push({ name: n.name, ch: curChapter });
        out.push(personCard(n.name, n.meta, n.rows), gap(110));
        break;
      case "cause": out.push(...causeScheme(n.title, n.S, n.V, n.N), gap(100)); break;
      case "tree": out.push(...tree(n.title, n.lines), gap(100)); break;
    }
  });
  return out;
}

// ---------- Umumiy bloklar ----------
const headerFor = (right) => new Header({ children: [new Paragraph({
  tabStops: [{ type: TabStopType.RIGHT, position: W }],
  border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C.greyLine, space: 3 } },
  spacing: { after: 0 },
  children: [
    new TextRun({ text: "O‘zbekiston tarixi · DTM uchun qo‘llanma", font: SANS, size: 16, color: C.grey }),
    new TextRun({ text: "\t" + right, font: SANS, size: 16, color: C.navy, bold: true }),
  ],
})] });
const footer = () => new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0 }, children: [
  new TextRun({ children: [PageNumber.CURRENT], font: SANS, size: 18, color: C.navy, bold: true }),
] })] });
const pageProps = (extra = {}) => ({
  page: { size: { width: PAGE_W, height: PAGE_H }, margin: { top: 1000, bottom: 900, left: MARGIN, right: MARGIN, header: 480, footer: 420 } },
  ...extra,
});
function H1(t, sub) {
  const out = [new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: t })] })];
  if (sub) out.push(P(sub, { font: SANS, size: 20, color: C.grey, align: AlignmentType.LEFT, after: 160 }));
  return out;
}
const readTsv = (f) => fs.readFileSync(path.join(DATA, f), "utf8").split(/\r?\n/).filter((l) => l.trim()).slice(1).map((l) => l.split("\t"));

// ---------- Hujjat qismlari ----------
const sections = [];

// Muqova + foydalanish
const cover = [
  gap(1400),
  new Paragraph({ spacing: { after: 60 }, children: [new TextRun({ text: "O‘ZBEKISTON TARIXI", font: SANS, size: 64, bold: true, color: C.navy })] }),
  new Paragraph({ spacing: { after: 100 }, children: [new TextRun({ text: "DTM imtihoniga tayyorlanish uchun to‘liq qo‘llanma", font: SANS, size: 30, color: C.blue })] }),
  new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 24, color: C.blue, space: 4 } }, spacing: { after: 200 }, children: [] }),
  P("7, 8, 9 va 10-sinf «O‘zbekiston tarixi» darsliklari asosida · IV asrdan 1991-yilgacha", { font: SANS, size: 24, color: C.grey, align: AlignmentType.LEFT, after: 500 }),
  dataTable(["Qism", "Davr", "Asosiy darslik"], [
    ["I qism", "IV – XV asrlar: ilk o‘rta asrlar, arab xalifaligi, mustaqil davlatlar, mo‘g‘ullar, Amir Temur va temuriylar", "7-sinf"],
    ["II qism", "XVI – XIX asr o‘rtalari: Buxoro, Xiva, Qo‘qon xonliklari, qoraqalpoqlar", "8-sinf va 9-sinf (birlashtirilgan)"],
    ["III qism", "XIX asr ikkinchi yarmi – 1991-yil: istilo, mustamlaka, jadidlar, sovet davri, mustaqillik sari", "10-sinf"],
    ["Ilovalar", "xronologiya, hukmdorlar, asarlar, joylar, raqamlar, tuzoqlar, imtihon oldidan, ko‘rsatkich", "—"],
  ], { ratios: [1.2, 6, 2.2] }),
  gap(300),
  smallTitle("QO‘LLANMADAGI BELGILAR", C.navy),
  box("warn", "Chalkashtirmang / tuzoq", [{ text: "Testda adashtiradigan o‘xshash sana, ism, raqam va atamalar – o‘z mavzusi ichida." }]),
  gap(50),
  box("diff", "", [{ text: "Darsliklar bir-biridan farq qiladigan joylar: har ikki ma’lumot beriladi (masalan, «8-sinfda: …; 9-sinfda: …»), hech biri noto‘g‘ri deb belgilanmaydi." }]),
  gap(50),
  box("key", "", [{ text: "Mavzu bo‘yicha eng muhim xulosa va yodlanadigan zanjir." }]),
  gap(50),
  box("tip", "", [{ text: "Eslab qolish usuli. Bu darslik matni emas, faqat yodlashga yordam." }]),
  gap(50),
  P([new TextRun({ text: "Matn ichida: ", font: SANS, size: 20, bold: true }), ...inl("**qalin** – muhim fakt;  ==qizil fonli== – tuzoq bo‘ladigan joy;  {!⚠ qizil izoh!} – o‘sha joydagi ogohlantirish.", { font: SANS, size: 20 })], { align: AlignmentType.LEFT }),
];
sections.push({ properties: pageProps({ titlePage: true }), headers: { default: headerFor(""), first: new Header({ children: [new Paragraph({ children: [] })] }) }, footers: { default: footer(), first: new Footer({ children: [new Paragraph({ children: [] })] }) }, children: cover });

// Mundarija
sections.push({ properties: pageProps({ type: SectionType.NEXT_PAGE }), headers: { default: headerFor("Mundarija") }, footers: { default: footer() }, children: [
  new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: "MUNDARIJA", font: SANS, size: 40, bold: true, color: C.navy })] }),
  new TableOfContents("Mundarija", { hyperlink: true, headingStyleRange: "1-3" }),
] });

// Asosiy qismlar
const files = fs.readdirSync(SRC).filter((f) => /^\d-\d\d-.*\.md$/.test(f)).sort();
const parts = [];
files.forEach((f) => {
  const nodes = parse(fs.readFileSync(path.join(SRC, f), "utf8"));
  if (nodes[0] && nodes[0].t === "part") parts.push({ title: nodes[0].title, nodes: [] });
  parts[parts.length - 1].nodes.push(...nodes);
});
const partShort = (t) => { const m = t.match(/^([IVX]+)\s*QISM\.?\s*(.*)$/i); return m ? `${m[1]} qism · ${m[2]}` : t; };
parts.forEach((p) => {
  partNo++;
  const m = p.title.match(/^([IVX]+\s*QISM)\.?\s*(.*)$/i);
  const children = [
    ...H1(m ? m[1].toUpperCase() + ". " + m[2] : p.title),
    ...render(p.nodes),
  ];
  sections.push({ properties: pageProps({ type: SectionType.NEXT_PAGE }), headers: { default: headerFor(partShort(p.title)) }, footers: { default: footer() }, children });
});

// ---------- ILOVALAR ----------
const app = [];
const ap = (...x) => app.push(...x);
ap(...H1("ILOVALAR", "Butun qo‘llanma bo‘yicha jamlangan jadvallar: takrorlash va tezkor qidirish uchun. Har bir ma’lumot yuqoridagi mavzulardan olingan."));

// A. Shajara
if (fs.existsSync(path.join(DATA, "shajara.md"))) {
  ap(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("A. Hukmdorlar va sulolalar shajarasi")] }));
  ap(...render(parse(fs.readFileSync(path.join(DATA, "shajara.md"), "utf8")), { shift: 1, noCollect: true }));
}
// B. Xronologiya
ap(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("B. Umumiy xronologiya")] }));
const DAVR = { ilk: "Ilk o‘rta asrlar", arab: "Arab xalifaligi davri", mustaqil: "Mustaqil davlatlar (IX–XIII asrlar)", mogul: "Mo‘g‘ullar va Chig‘atoy ulusi", temur: "Amir Temur va temuriylar", xonlik: "Uch xonlik davri (XVI – XIX asr o‘rtasi)", mustamlaka: "Rossiya istilosi va mustamlaka davri", sovet: "Sovet davri va mustaqillik sari" };
const san = readTsv("sanalar.tsv");
const order = Object.keys(DAVR);
const byDavr = {};
san.forEach((r) => { const d = (r[2] || "").trim(); (byDavr[d] = byDavr[d] || []).push(r); });
Object.keys(byDavr).sort((a, b) => order.indexOf(a) - order.indexOf(b)).forEach((d) => {
  ap(new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(DAVR[d] || d || "Boshqa")] }));
  ap(dataTable(["Sana", "Voqea"], byDavr[d].map((r) => [r[0], r[1]]), { ratios: [1.3, 5] }), gap(80));
});
// C. Asarlar
ap(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("C. Asarlar va mualliflar")] }));
ap(dataTable(["Asar", "Muallif", "Davr", "Mazmuni"], readTsv("asarlar.tsv"), { ratios: [3, 3, 1.4, 4], headFill: C.blue }), gap(80));
// D. Joylar
ap(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("D. Joy nomlari")] }));
const joy = readTsv("joylar.tsv").sort((a, b) => a[0].localeCompare(b[0], "uz"));
ap(dataTable(["Joy nomi", "Nima bilan bog‘liq"], joy, { ratios: [2, 5] }), gap(80));
// E. Raqamlar
ap(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("E. Muhim raqamlar")] }));
ap(dataTable(["Ko‘rsatkich", "Qiymat", "Izoh"], readTsv("raqamlar.tsv"), { ratios: [3, 2.2, 3], headFill: C.blue }), gap(80));
// F. Tuzoqlar
ap(new Paragraph({ heading: HeadingLevel.HEADING_2, pageBreakBefore: true, children: [new TextRun("F. Tuzoqlar to‘plami")] }));
ap(P("Testda eng ko‘p adashtiradigan o‘xshash ma’lumotlar davrlar bo‘yicha jamlandi. Har birining batafsil izohi o‘z mavzusida, qizil «Diqqat» blokida berilgan.", { after: 100 }));
const tz = fs.readFileSync(path.join(DATA, "tuzoqlar.md"), "utf8").replace(/^# .*$/m, "");
ap(...render(parse(tz), { shift: 1, noCollect: true }));
// F2. Diqqat bloklari ko‘rsatkichi
ap(new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun("Mavzulardagi «Diqqat» bloklari ro‘yxati")] }));
const wpage = (IDX && IDX.__warn) || {};
ap(dataTable(["Mavzu", "Tuzoq", "Bet"], collected.warns.map((w, i) => [String(w.ch.no), w.title || stripMd(w.lines[0].text).slice(0, 80), String(wpage[i] || "…")]), { ratios: [0.8, 8, 0.8] }), gap(80));

// G. Imtihon oldidan
ap(new Paragraph({ heading: HeadingLevel.HEADING_2, pageBreakBefore: true, children: [new TextRun("G. Imtihon oldidan: mavzular xulosasi")] }));
ap(P("Imtihondan oldingi kun uchun: har mavzuning yakuniy xulosalari bir joyda.", { after: 100 }));
let lastCh = null;
collected.keys.forEach((k) => {
  if (lastCh !== k.ch.no) { ap(smallTitle(`${k.ch.no}. ${k.ch.title}`, C.navy)); lastCh = k.ch.no; }
  ap(box("key", k.title, k.lines), gap(60));
});
// H. Eslab qolish
ap(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("H. Eslab qolish usullari")] }));
ap(box("tip", "", [{ text: "Bu bo‘limdagi usullar darslik matni emas – faqat yodlashni osonlashtirish uchun tuzilgan. Faktlarning o‘zi yuqoridagi mavzulardan olingan." }]), gap(80));
collected.tips.forEach((t) => ap(box("tip", t.title, t.lines), gap(60)));
if (fs.existsSync(path.join(DATA, "eslab.md"))) ap(...render(parse(fs.readFileSync(path.join(DATA, "eslab.md"), "utf8")), { shift: 1, noCollect: true }));

sections.push({ properties: pageProps({ type: SectionType.NEXT_PAGE }), headers: { default: headerFor("Ilovalar") }, footers: { default: footer() }, children: app });

// I. Alifbo ko‘rsatkichi (2 ustun)
const idxTerms = [];
const addT = (t, cat) => { t = t.trim(); if (t.length >= 3 && !idxTerms.find((x) => x.t === t)) idxTerms.push({ t, cat }); };
collected.persons.forEach((p) => addT(stripMd(p.name), "s"));
readTsv("joylar.tsv").forEach((r) => addT(r[0], "j"));
readTsv("asarlar.tsv").forEach((r) => addT(r[0].replace(/[“”«»"]/g, "").replace(/\s*\((drama|roman|gazeta|turkum)\)/, ""), "a"));
collected.terms.forEach((t) => addT(t, "t"));
idxTerms.sort((a, b) => a.t.localeCompare(b.t, "uz"));
fs.writeFileSync(path.join(__dirname, "index-terms.json"), JSON.stringify({ terms: idxTerms, warns: collected.warns.map((w) => w.title || stripMd(w.lines[0].text)) }, null, 1));
const idxChildren = [new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("I. Alifbo ko‘rsatkichi")] }),
  P("Shaxslar, joy nomlari, asarlar va atamalar; raqamlar – sahifalar.", { font: SANS, size: 18, color: C.grey, align: AlignmentType.LEFT, after: 80 })];
let letter = "";
idxTerms.forEach((x) => {
  const pages = IDX && IDX[x.t];
  if (IDX && (!pages || !pages.length)) return;
  const L0 = x.t[0].toUpperCase();
  if (L0 !== letter) { letter = L0; idxChildren.push(new Paragraph({ keepNext: true, spacing: { before: 100, after: 20 }, children: [new TextRun({ text: letter, font: SANS, size: 22, bold: true, color: C.blue })] })); }
  idxChildren.push(new Paragraph({ spacing: { after: 10, line: 228 }, indent: { left: 160, hanging: 160 }, keepLines: true, children: [
    new TextRun({ text: x.t, font: SERIF, size: 18, italics: x.cat === "a" }),
    new TextRun({ text: "  " + (pages ? pages.join(", ") : "…"), font: SANS, size: 16, color: C.navy }),
  ] }));
});
sections.push({ properties: pageProps({ type: SectionType.NEXT_PAGE, column: { count: 2, space: 500 } }), headers: { default: headerFor("Alifbo ko‘rsatkichi") }, footers: { default: footer() }, children: idxChildren });

// ---------- Hujjat ----------
const doc = new Document({
  creator: "O‘zbekiston tarixi qo‘llanmasi",
  title: "O‘zbekiston tarixi – DTM uchun qo‘llanma",
  styles: {
    default: { document: { run: { font: SERIF, size: SZ.body, color: C.text }, paragraph: { spacing: { after: 80, line: 260 } } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: SANS, size: 44, bold: true, color: C.navy },
        paragraph: { spacing: { before: 0, after: 120, line: 240, lineRule: LineRuleType.AUTO }, keepNext: true, keepLines: true, outlineLevel: 0,
          shading: { type: ShadingType.CLEAR, fill: C.navyBg, color: "auto" },
          border: { left: { style: BorderStyle.SINGLE, size: 48, color: C.navy, space: 8 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: SANS, size: 36, bold: true, color: C.navy },
        paragraph: { spacing: { before: 40, after: 120, line: 240, lineRule: LineRuleType.AUTO }, keepNext: true, keepLines: true, outlineLevel: 1,
          border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: C.blue, space: 4 } } } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: SANS, size: 28, bold: true, color: C.navy },
        paragraph: { spacing: { before: 200, after: 80, line: 240, lineRule: LineRuleType.AUTO }, keepNext: true, keepLines: true, outlineLevel: 2 } },
      { id: "Heading4", name: "Heading 4", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: SANS, size: 25, bold: true, color: C.blue },
        paragraph: { spacing: { before: 140, after: 60, line: 240, lineRule: LineRuleType.AUTO }, keepNext: true, keepLines: true, outlineLevel: 3 } },
      { id: "TOC1", name: "toc 1", basedOn: "Normal", next: "Normal", run: { font: SANS, size: 22, bold: true, color: C.navy }, paragraph: { spacing: { before: 140, after: 30 } } },
      { id: "TOC2", name: "toc 2", basedOn: "Normal", next: "Normal", run: { font: SANS, size: 20, bold: true, color: C.text }, paragraph: { spacing: { before: 50, after: 10 }, indent: { left: 240 } } },
      { id: "TOC3", name: "toc 3", basedOn: "Normal", next: "Normal", run: { font: SERIF, size: 19, color: C.grey }, paragraph: { spacing: { before: 0, after: 0 }, indent: { left: 520 } } },
    ],
  },
  numbering: { config: [{ reference: "bul", levels: [
    { level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 300, hanging: 200 } }, run: { color: C.blue, font: SANS } } },
    { level: 1, format: LevelFormat.BULLET, text: "–", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 640, hanging: 200 } }, run: { color: C.blue, font: SANS } } },
  ] }] },
  sections,
});
Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(OUT, buf);
  console.log("ok", OUT, "chapters", chapNo, "warns", collected.warns.length, "keys", collected.keys.length, "persons", collected.persons.length, "idxTerms", idxTerms.length);
});
