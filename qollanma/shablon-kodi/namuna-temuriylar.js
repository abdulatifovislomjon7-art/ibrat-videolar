// Tarix qo'llanmasi — dizayn namunasi (shablon) generatori
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType,
  ShadingType, BorderStyle, AlignmentType, HeadingLevel, TableOfContents,
  Header, Footer, PageNumber, TabStopType, LevelFormat, VerticalAlign,
  PageBreak, TableLayoutType,
} = require("docx");

// ---------- Dizayn tokenlari ----------
const C = {
  navy: "1F3864", blue: "2E75B6", sky: "EAF2FA", skyHead: "D6E4F2",
  grey: "595959", greyMid: "8C8C8C", greyLine: "BFBFBF", greyBg: "F2F2F2",
  red: "B03A2E", redBg: "FBEDEB", navyBg: "E9EDF5", white: "FFFFFF", text: "1A1A1A",
};
const SERIF = "Times New Roman";
const SANS = "Arial";
const PAGE_W = 11906, MARGIN = 1000;
const W = PAGE_W - 2 * MARGIN; // 9906 DXA — kontent kengligi
const SZ = { body: 22, small: 19, table: 19, tableHead: 18, label: 16 };

// ---------- Yordamchi funksiyalar ----------
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: none, bottom: none, left: none, right: none };
const thin = (color = C.greyLine) => ({ style: BorderStyle.SINGLE, size: 4, color });
const gridBorders = (color = C.greyLine) => ({
  top: thin(color), bottom: thin(color), left: thin(color), right: thin(color),
});

// Matn bo'laklari: "oddiy", {b:"qalin"}, {ph:"[o'rin]"}, {i:"kursiv"}, {src:"[K1: 12]"}
function runs(parts, base = {}) {
  if (!Array.isArray(parts)) parts = [parts];
  return parts.map((p) => {
    const o = { font: base.font || SERIF, size: base.size || SZ.body, color: base.color || C.text };
    if (typeof p === "string") return new TextRun({ ...o, text: p, bold: base.bold });
    if (p.b) return new TextRun({ ...o, text: p.b, bold: true, color: p.color || base.color || C.text });
    if (p.i) return new TextRun({ ...o, text: p.i, italics: true });
    if (p.tz) return new TextRun({ ...o, text: p.tz, bold: true, color: "8E2A20", shading: { type: ShadingType.CLEAR, fill: "FBE1DE", color: "auto" } });
    if (p.note) return new TextRun({ ...o, font: SANS, text: p.note, italics: true, size: (base.size || SZ.body) - 3, color: C.red });
    if (p.ph) return new TextRun({ ...o, text: p.ph, italics: true, color: C.greyMid, bold: base.bold });
    if (p.src) return new TextRun({ ...o, font: SANS, text: p.src, size: (base.size || SZ.body) - 4, color: C.blue });
    if (p.t) return new TextRun({ ...o, ...p, text: p.t });
    return new TextRun({ ...o, text: String(p) });
  });
}

function P(parts, opt = {}) {
  return new Paragraph({
    children: runs(parts, opt),
    alignment: opt.align || AlignmentType.JUSTIFIED,
    spacing: { before: opt.before || 0, after: opt.after ?? 80, line: opt.line || 264 },
    keepNext: opt.keepNext, keepLines: true,
    indent: opt.indent, numbering: opt.numbering,
  });
}
const bullet = (parts, opt = {}) => P(parts, { ...opt, numbering: { reference: "bul", level: 0 }, after: 40, align: AlignmentType.LEFT });

const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const H3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(t)] });

function cell(parts, o = {}) {
  const paras = (o.paras || [parts]).map((pp, idx) =>
    new Paragraph({
      children: runs(pp, { font: o.font || SANS, size: o.size || SZ.table, bold: o.bold, color: o.color }),
      alignment: o.align || AlignmentType.LEFT,
      spacing: { before: 0, after: idx === (o.paras ? o.paras.length - 1 : 0) ? 0 : 40, line: 240 },
      keepNext: o.keepNext, keepLines: true,
    })
  );
  return new TableCell({
    children: paras,
    width: { size: o.w, type: WidthType.DXA },
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    borders: o.borders || gridBorders(),
    margins: { top: o.mt ?? 50, bottom: o.mb ?? 50, left: o.ml ?? 90, right: o.mr ?? 90 },
    verticalAlign: o.valign || VerticalAlign.TOP,
    columnSpan: o.span,
  });
}

// Standart ma'lumot jadvali: sarlavha qatori rangli, har sahifada takrorlanadi, qatorlar bo'linmaydi
function dataTable(cols, rows, o = {}) {
  const widths = cols.map((c) => c.w);
  const head = new TableRow({
    tableHeader: true, cantSplit: true,
    children: cols.map((c) => cell([{ b: c.t }], {
      w: c.w, fill: o.headFill || C.navy, color: C.white, size: SZ.tableHead,
      borders: gridBorders(o.headFill || C.navy), align: c.align,
    })),
  });
  const body = rows.map((r, ri) => new TableRow({
    cantSplit: true,
    children: r.map((v, ci) => cell(v, {
      w: widths[ci], fill: ri % 2 === 1 ? "F7F9FC" : undefined, align: cols[ci].align,
      bold: cols[ci].bold, color: cols[ci].color,
    })),
  }));
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...body], layout: TableLayoutType.FIXED });
}

// Rangli izoh bloki (bitta katakli jadval, chap tomonda qalin chiziq)
function box(kind, label, contentParas) {
  const K = {
    date: { line: C.blue, fill: C.sky, lab: C.blue },
    term: { line: C.greyMid, fill: C.greyBg, lab: C.grey },
    warn: { line: C.red, fill: C.redBg, lab: C.red },
    key: { line: C.navy, fill: C.navyBg, lab: C.navy },
  }[kind];
  const children = [
    new Paragraph({
      children: [new TextRun({ text: label, font: SANS, size: SZ.label, bold: true, color: K.lab, characterSpacing: 20 })],
      spacing: { before: 0, after: 40 }, keepNext: true,
    }),
    ...contentParas.map((pp, i) => new Paragraph({
      children: runs(pp.parts || pp, { size: 21 }),
      numbering: pp.bullet ? { reference: "bul", level: 0 } : undefined,
      spacing: { before: 0, after: i === contentParas.length - 1 ? 0 : 40, line: 252 },
      keepLines: true, keepNext: i !== contentParas.length - 1,
    })),
  ];
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W], layout: TableLayoutType.FIXED,
    rows: [new TableRow({ cantSplit: true, children: [new TableCell({
      children, width: { size: W, type: WidthType.DXA },
      shading: { fill: K.fill, type: ShadingType.CLEAR, color: "auto" },
      borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 24, color: K.line } },
      margins: { top: 80, bottom: 80, left: 160, right: 140 },
    })] })],
  });
}
const gap = (after = 100) => new Paragraph({ children: [], spacing: { before: 0, after, line: 120 } });

// Muhim sanalar panjarasi (kartochkalar)
function dateGrid(items, perRow = 4) {
  const cw = Math.floor(W / perRow);
  const widths = Array(perRow).fill(cw); widths[perRow - 1] = W - cw * (perRow - 1);
  const rows = [];
  for (let i = 0; i < items.length; i += perRow) {
    const slice = items.slice(i, i + perRow);
    while (slice.length < perRow) slice.push(null);
    rows.push(new TableRow({ cantSplit: true, children: slice.map((it, k) => new TableCell({
      width: { size: widths[k], type: WidthType.DXA },
      shading: it ? { fill: C.sky, type: ShadingType.CLEAR, color: "auto" } : undefined,
      borders: { top: { style: BorderStyle.SINGLE, size: 18, color: it ? C.blue : "FFFFFF" }, bottom: thin("FFFFFF"), left: thin("FFFFFF"), right: thin("FFFFFF") },
      margins: { top: 60, bottom: 70, left: 110, right: 90 },
      children: it ? [
        new Paragraph({ children: runs([it[0]], { font: SANS, size: 28, bold: true, color: C.navy }), spacing: { after: 20 } }),
        new Paragraph({ children: runs(it[1], { font: SANS, size: 18 }), spacing: { after: 20 } }),
        
      ] : [new Paragraph({ children: [] })],
    })) }));
  }
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: widths, rows, layout: TableLayoutType.FIXED });
}

// Vaqt chizig'i
function timeline(items) {
  const w1 = 1500, w2 = 300, w3 = W - w1 - w2;
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [w1, w2, w3], layout: TableLayoutType.FIXED,
    rows: items.map((it) => new TableRow({ cantSplit: true, children: [
      cell([it[0]], { w: w1, align: AlignmentType.RIGHT, bold: true, color: C.navy, size: 20, borders: noBorders, mt: 40, mb: 60 }),
      new TableCell({
        width: { size: w2, type: WidthType.DXA }, borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 18, color: C.blue } },
        margins: { top: 20, bottom: 0, left: 0, right: 0 },
        children: [new Paragraph({ children: [new TextRun({ text: "●", color: C.blue, size: 18, font: SANS })], spacing: { after: 0 }, indent: { left: -75 } })],
      }),
      cell(null, { w: w3, borders: noBorders, mt: 40, mb: 60, paras: [
        [{ b: it[1] }],
        [{ t: "Natija: ", color: C.grey, size: 18 }, { t: it[2], size: 20 }],
      ] }),
    ] })),
  });
}

// Tarixiy shaxs kartasi
function personCard(name, meta, fields) {
  const lw = 1550, vw = Math.floor((W - 2 * lw) / 2);
  const widths = [lw, vw, lw, W - 2 * lw - vw];
  const head = new TableRow({ cantSplit: true, children: [new TableCell({
    columnSpan: 4, width: { size: W, type: WidthType.DXA },
    shading: { fill: C.navy, type: ShadingType.CLEAR, color: "auto" }, borders: gridBorders(C.navy),
    margins: { top: 60, bottom: 60, left: 120, right: 120 },
    children: [new Paragraph({ keepNext: true, spacing: { after: 0 }, children: [
      new TextRun({ text: name, font: SANS, size: 22, bold: true, color: C.white }),
      new TextRun({ text: "   " + meta, font: SANS, size: 18, color: "D9E2F3" }),
    ] })],
  })] });
  const rows = [head];
  for (let i = 0; i < fields.length; i += 2) {
    const a = fields[i], b = fields[i + 1] || ["", ""];
    rows.push(new TableRow({ cantSplit: true, children: [
      cell([{ b: a[0] }], { w: widths[0], fill: C.skyHead, size: 18, color: C.navy, keepNext: true }),
      cell(a[1], { w: widths[1], keepNext: true }),
      cell([{ b: b[0] }], { w: widths[2], fill: C.skyHead, size: 18, color: C.navy, keepNext: true }),
      cell(b[1], { w: widths[3], keepNext: true }),
    ] }));
  }
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: widths, rows, layout: TableLayoutType.FIXED });
}

// Sabab — voqea — oqibat sxemasi
function causeScheme(S1, S2, S3) {
  const a = 380, col = Math.floor((W - 2 * a) / 3);
  const widths = [col, a, col, a, W - 2 * col - 2 * a];
  const arrow = (w) => new TableCell({ width: { size: w, type: WidthType.DXA }, borders: noBorders, verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "►", font: SANS, size: 24, color: C.blue })] })] });
  const stage = (w, title, lines, fill, line) => new TableCell({
    width: { size: w, type: WidthType.DXA }, shading: { fill, type: ShadingType.CLEAR, color: "auto" },
    borders: { top: { style: BorderStyle.SINGLE, size: 18, color: line }, bottom: thin(fill), left: thin(fill), right: thin(fill) },
    margins: { top: 70, bottom: 70, left: 110, right: 110 },
    children: [
      new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: title, font: SANS, size: SZ.label, bold: true, color: line })] }),
      ...lines.map((l) => new Paragraph({ spacing: { after: 30, line: 240 }, numbering: { reference: "bul", level: 0 }, children: runs([l], { font: SANS, size: 18 }) })),
    ],
  });
  const row1 = new TableRow({ cantSplit: true, children: [
    stage(widths[0], "SABABLAR", S1, C.greyBg, C.greyMid),
    arrow(a),
    stage(widths[2], "VOQEA", S2, C.sky, C.blue),
    arrow(a),
    stage(widths[4], "NATIJA VA OQIBATLAR", S3, C.navyBg, C.navy),
  ] });
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: widths, rows: [row1], layout: TableLayoutType.FIXED });
}

// ---------- NAMUNA MAZMUNI: Amir Temur va Temuriylar ----------
const ERA = { teal: "1B6F74", tealBg: "E4F1F1" };
const content = [];
const add = (...x) => content.push(...x);

// Davr belgisi (rangli yorliq)
function eraTag(text, color, size = 16) {
  return new TextRun({ text: `  ${text}  `, font: SANS, size, bold: true, color: C.white, shading: { type: ShadingType.CLEAR, fill: color, color: "auto" } });
}
const eras = [
  ["Qadimgi davr", "8A6A3F"], ["Ilk o‘rta asrlar", "6B5B95"], ["IX–XII asrlar", "2E75B6"], ["Mo‘g‘ullar", "7F7F7F"],
  ["Temuriylar", ERA.teal], ["Xonliklar", "A0522D"], ["Mustamlaka", "7A2E3A"], ["Sovet davri", "4F6D7A"], ["Mustaqillik", C.navy],
];

// Shajara (sulola daraxti) — jadval asosida
function treeNode(lines, o = {}) {
  return new TableCell({
    width: { size: o.w, type: WidthType.DXA }, columnSpan: o.span,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    borders: o.fill ? { top: { style: BorderStyle.SINGLE, size: 12, color: o.line || ERA.teal }, bottom: thin("FFFFFF"), left: thin("FFFFFF"), right: thin("FFFFFF") } : gridBorders("FFFFFF"),
    margins: { top: 50, bottom: 50, left: 90, right: 90 }, verticalAlign: VerticalAlign.TOP,
    children: lines.map((l, i) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: i === lines.length - 1 ? 0 : 20, line: 236 },
      children: runs(l, { font: SANS, size: i === 0 ? 19 : 17, bold: i === 0 && !o.plain, color: i === 0 ? (o.color || C.navy) : C.grey }) })),
  });
}
const arrowRow = (cols) => new TableRow({ cantSplit: true, children: cols.map((c) => new TableCell({
  width: { size: c.w, type: WidthType.DXA }, columnSpan: c.span, borders: gridBorders("FFFFFF"), margins: { top: 0, bottom: 0, left: 0, right: 0 },
  children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0, line: 200 }, children: [new TextRun({ text: c.on ? "▼" : "", font: SANS, size: 14, color: ERA.teal })] })],
})) });

function shajara() {
  const cw = Math.floor(W / 4), widths = [cw, cw, cw, W - 3 * cw];
  const row = (cells) => new TableRow({ cantSplit: true, children: cells });
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: widths, layout: TableLayoutType.FIXED,
    rows: [
      row([treeNode([["AMIR TEMUR"], ["hukmronligi: 1370–1405"]], { w: W, span: 4, fill: ERA.tealBg, color: ERA.teal })]),
      arrowRow(widths.map((w) => ({ w, on: true }))),
      row([
        treeNode([["Umarshayx"], ["o‘g‘li"]], { w: widths[0], fill: C.greyBg, line: C.greyMid }),
        treeNode([["Jahongir"], ["o‘g‘li"]], { w: widths[1], fill: C.greyBg, line: C.greyMid }),
        treeNode([["Mironshoh"], ["o‘g‘li"]], { w: widths[2], fill: C.greyBg, line: C.greyMid }),
        treeNode([["Shohrux"], ["Hirot: 1409–1447"]], { w: widths[3], fill: C.greyBg, line: C.greyMid }),
      ]),
      arrowRow([{ w: widths[0] }, { w: widths[1], on: true }, { w: widths[2], on: true }, { w: widths[3], on: true }]),
      row([
        treeNode([[""]], { w: widths[0] }),
        treeNode([["Muhammad Sulton"], ["Pirmuhammad"]], { w: widths[1], fill: C.sky, line: C.blue }),
        treeNode([["Xalil Sulton"], ["Samarqand: 1405–1409"]], { w: widths[2], fill: C.sky, line: C.blue }),
        treeNode([["Mirzo Ulug‘bek"], ["Samarqand: 1409–1449"], ["Boysung‘ur, Ibrohim Sulton"]], { w: widths[3], fill: C.sky, line: C.blue }),
      ]),
      arrowRow([{ w: widths[0] }, { w: widths[1] }, { w: widths[2], on: true }, { w: widths[3], on: true }]),
      row([
        treeNode([[""]], { w: widths[0] }),
        treeNode([[""]], { w: widths[1] }),
        treeNode([["Abusaid"], ["Mironshohning nevarasi"], ["1451–1469"]], { w: widths[2], fill: C.navyBg, line: C.navy }),
        treeNode([["Abdullatif"], ["Ulug‘bekning o‘g‘li"]], { w: widths[3], fill: C.redBg, line: C.red, color: C.red }),
      ]),
      arrowRow([{ w: widths[0] }, { w: widths[1] }, { w: widths[2], on: true }, { w: widths[3] }]),
      row([
        treeNode([[""]], { w: widths[0] }),
        treeNode([[""]], { w: widths[1] }),
        treeNode([["Umarshayx Mirzo → Bobur"], ["Boburning otasi va o‘zi"]], { w: widths[2], fill: C.navyBg, line: C.navy }),
        treeNode([[""]], { w: widths[3] }),
      ]),
    ],
  });
}

add(
  new Paragraph({ spacing: { before: 0, after: 30 }, children: [new TextRun({ text: "O‘ZBEKISTON TARIXI", font: SANS, size: 40, bold: true, color: C.navy })] }),
  new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "DTM uchun jamlangan qo‘llanma  ·  7–10-sinf darsliklari asosida", font: SANS, size: 22, color: C.grey })] }),
  new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: C.blue, space: 4 } }, spacing: { after: 120 }, children: [] }),
  box("warn", "DIZAYN NAMUNASI", [[
    "Bu sahifalar faqat ko‘rinishni ko‘rsatish uchun tayyorlandi. Ma’lumotlar umumiy bilimdan olingan va ", { b: "darsliklar bilan hali solishtirilmagan" },
    ". Haqiqiy qo‘llanmadagi har bir fakt faqat siz yuboradigan darsliklardan olinadi.",
  ]]),
  gap(100),
  new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "DAVRLAR RANGI", font: SANS, size: 16, bold: true, color: C.grey, characterSpacing: 20 })] }),
  new Paragraph({ spacing: { after: 60, line: 320 }, children: eras.flatMap(([t, c], i) => [eraTag(t, c, 15), new TextRun({ text: i < eras.length - 1 ? " " : "", size: 15 })]) }),
  new Paragraph({ spacing: { after: 120 }, children: runs([
    { b: "Belgilar: " }, { b: "qalin" }, " – muhim sana, ism, atama;  ", { tz: "qizil fon" }, " – testda chalg‘itadigan fakt;  ",
    { note: "⚠ izoh" }, " – farq shu joyning o‘zida;  ", { b: "💡" }, " – eslab qolish usuli (darslikdan emas).",
  ], { size: 20 }) }),

  // ===== Bob =====
  new Paragraph({ spacing: { before: 160, after: 140, line: 240 }, keepNext: true, children: [eraTag("TEMURIYLAR DAVRI  ·  XIV–XVI asr boshi", ERA.teal)] }),
  new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("Amir Temur va Temuriylar davlati")] }),

  H2("Amir Temurning hokimiyat tepasiga kelishi"),
  P([{ b: "Amir Temur" }, " ", { b: "1336-yil 9-aprelda" }, " Kesh (Shahrisabz) yaqinidagi ", { b: "Xo‘ja Ilg‘or" }, " qishlog‘ida tug‘ilgan. Otasi – barlos beklaridan ",
    { b: "Amir Tarag‘ay" }, ". ", { tz: "1370-yilda Balx qurultoyida" }, " u Movarounnahr amiri deb e’lon qilindi va ", { b: "Samarqand" }, "ni poytaxt qildi. ",
    { note: "⚠ Qurultoy Balxda bo‘lgan, poytaxt esa Samarqand – testda bu ikkisi almashtiriladi." }]),
  gap(30),
  dateGrid([
    ["1336", ["Temur Xo‘ja Ilg‘orda tug‘ildi"]],
    ["1370", ["Balx qurultoyi – Temur amir"]],
    ["1402", ["Anqara jangi – Boyazid asir"]],
    ["1405", ["Temur O‘trorda vafot etdi"]],
  ]),
  gap(30),

  H2("Harbiy yurishlar"),
  P(["Temurning Eron va G‘arbiy Osiyoga qilgan uch katta yurishi davomiyligiga qarab nomlanadi: ",
    { tz: "uch yillik (1386–1388)" }, ", ", { tz: "besh yillik (1392–1396)" }, " va ", { tz: "yetti yillik (1399–1404)" }, ". ",
    "Oltin O‘rda xoni ", { b: "To‘xtamish" }, " bilan hal qiluvchi janglar ", { b: "1391-yil Qunduzcha" }, " va ", { b: "1395-yil Terek" }, " daryosi bo‘yida bo‘lgan. ",
    { b: "1398–1399" }, "-yillarda Hindiston yurishi amalga oshirildi."]),
  P([{ b: "1402-yil Anqara jangi" }, "da Usmonli sultoni ", { b: "Boyazid I Yildirim" }, " yengilib, asir olindi. Temur ", { b: "1405-yil 18-fevralda" },
    " Xitoy yurishi paytida ", { b: "O‘tror" }, "da vafot etdi va Samarqanddagi ", { b: "Go‘ri Amir" }, " maqbarasiga dafn etildi. ",
    { note: "⚠ Vafot etgan joy – O‘tror, dafn etilgan joy – Samarqand." }]),
  gap(20),
  timeline([
    ["1386–1388", "Uch yillik yurish", "Eron va Kavkaz yerlariga yurish"],
    ["1391", "Qunduzcha jangi", "To‘xtamish yengildi"],
    ["1392–1396", "Besh yillik yurish", "Eron, Iroq, Kavkaz; 1395-yilda Terek jangi"],
    ["1398–1399", "Hindiston yurishi", "Dehli egallandi"],
    ["1399–1404", "Yetti yillik yurish", "1402-yil Anqara jangi – Boyazid I asir olindi"],
  ]),
  gap(40),
  box("warn", "⚠  CHALKASHTIRMANG: TEMUR YURISHLARI", [
    [{ b: "Nomdagi son = davomiylik: " }, "3 → 1386–1388,  5 → 1392–1396,  7 → 1399–1404. ", { b: "Anqara jangi (1402)" }, " yetti yillik yurish ichida, ",
      { b: "Terek jangi (1395)" }, " esa besh yillik yurish ichida bo‘lgan."],
  ]),
  gap(40),
  box("term", "💡  ESLAB QOLISH USULI  (darslikdan emas)", [
    ["«", { b: "3–5–7" }, "»: yurishlar nomi toq sonlar tartibida; har biri oldingisi tugagach ", { b: "3–4 yil" }, " o‘tib boshlanadi (1388 → 1392, 1396 → 1399)."],
  ]),

  H2("Sabab va oqibat: Anqara jangi"),
  causeScheme(
    ["Kichik Osiyo ustidan raqobat", "Boyazid Temur dushmanlari – Qora Yusuf va Ahmad Jaloyirga boshpana bergan"],
    ["1402-yil, Anqara yaqini", "Temur qo‘shini va Usmonli sultoni Boyazid I", "Boyazid asir olindi"],
    ["Usmonli davlati vaqtincha zaiflashdi", "Usmonlilarning Yevropaga hujumi susaydi"],
  ),

  H2("Tarixiy shaxslar"),
  personCard("Amir Temur", "1336–1405  ·  hukmronligi: 1370–1405", [
    ["Tug‘ilgan joyi", [{ b: "Xo‘ja Ilg‘or" }, " (Kesh yaqini)"]], ["Otasi", "Amir Tarag‘ay (barlos)"],
    ["Poytaxti", [{ b: "Samarqand" }]], ["Vafoti", [{ b: "1405" }, ", O‘tror"]],
    ["Asosiy janglar", "Qunduzcha (1391), Terek (1395), Anqara (1402)"], ["Dafn joyi", "Go‘ri Amir, Samarqand"],
  ]),
  gap(70),
  personCard("Mirzo Ulug‘bek", "1394–1449  ·  Samarqand hokimi: 1409–1449", [
    ["Nasabi", "Shohruxning o‘g‘li, Temurning nevarasi"], ["Madrasalari", [{ tz: "Buxoro (1417), Samarqand (1417–1420), G‘ijduvon (1433)" }]],
    ["Ilmiy asari", [{ b: "«Ziji jadidi Ko‘ragoniy»" }]], ["O‘limi", [{ b: "1449" }, ", o‘g‘li Abdullatif buyrug‘i bilan"]],
  ]),

  H2("Temuriylar shajarasi"),
  shajara(),
  gap(50),
  box("warn", "⚠  CHALKASHTIRMANG: ISMDOSH SHAXSLAR", [
    { bullet: true, parts: [{ b: "Umarshayx" }, " – Amir Temurning o‘g‘li."] },
    { bullet: true, parts: [{ b: "Umarshayx Mirzo" }, " – ", { b: "Boburning otasi" }, ", Abusaidning o‘g‘li (Mironshoh avlodi)."] },
    { bullet: false, parts: [{ b: "Farqi: " }, "Bobur Shohrux yoki Jahongir emas, ", { tz: "Mironshoh" }, " avlodidan."] },
  ]),

  H2("Asar – muallif"),
  dataTable([
    { t: "Asar", w: 2700, bold: true, color: C.navy }, { t: "Muallif", w: 2600 }, { t: "Yozilgan vaqti", w: 1700 }, { t: "Mazmuni", w: W - 7000 },
  ], [
    [[{ tz: "«Zafarnoma»" }], "Nizomiddin Shomiy", "Temur hayotligida (1404)", "Temur hayoti va yurishlari"],
    [[{ tz: "«Zafarnoma»" }], "Sharafiddin Ali Yazdiy", "1425-yil", "Temur tarixi; Ibrohim Sulton topshirig‘i bilan"],
    ["«Ziji jadidi Ko‘ragoniy»", "Mirzo Ulug‘bek", "XV asr", "Astronomik jadvallar, yulduzlar katalogi"],
    ["«Boburnoma»", "Zahiriddin Muhammad Bobur", "XVI asr boshi", "Bobur hayoti, Movarounnahr, Afg‘oniston, Hindiston"],
  ]),
  gap(50),
  dataTable([
    { t: "Taqqoslash mezoni", w: 2300, bold: true }, { t: "Shomiy «Zafarnoma»si", w: 3100 }, { t: "Yazdiy «Zafarnoma»si", w: 3100 }, { t: "Asosiy farq", w: W - 8500 },
  ], [
    ["Yozilgan vaqti", [{ b: "1404" }, " – Temur hayotligida"], [{ b: "1425" }, " – Temur vafotidan keyin"], "Shomiyniki oldin"],
    ["Buyurtmachi", "Amir Temur", "Ibrohim Sulton (Shohruxning o‘g‘li)", "Temur / nevarasi"],
  ], { headFill: C.blue }),

  H2("Darsliklar orasidagi farq"),
  box("key", "FORMAT NAMUNASI", [
    ["Agar bir ma’lumot ikki darslikda turlicha berilsa, u shu ko‘rinishda ko‘rsatiladi:  ", { b: "7-sinfda:" }, " … ;  ", { b: "8-sinfda:" }, " … . ",
      "Qaysi biri to‘g‘ri ekani hal qilinmaydi – imtihonda ikkala variantni ham tanishingiz kerak."],
  ]),
  gap(50),
  box("key", "TAKRORLASH UCHUN QISQA XULOSA", [
    { bullet: true, parts: [{ b: "1336" }, " tug‘ildi → ", { b: "1370" }, " Balx qurultoyi → ", { b: "1402" }, " Anqara → ", { b: "1405" }, " O‘trorda vafot."] },
    { bullet: true, parts: ["Yurishlar: ", { b: "3 yillik" }, " (1386–1388), ", { b: "5 yillik" }, " (1392–1396), ", { b: "7 yillik" }, " (1399–1404)."] },
    { bullet: true, parts: ["Ikki «Zafarnoma»: ", { b: "Shomiy – 1404" }, ", ", { b: "Yazdiy – 1425" }, "."] },
    { bullet: true, parts: ["Ulug‘bek ", { b: "1449" }, "-yilda o‘g‘li ", { b: "Abdullatif" }, " buyrug‘i bilan o‘ldirilgan; Bobur – ", { b: "Mironshoh" }, " avlodi."] },
  ]),
);

const doc = new Document({
  creator: "O‘zbekiston tarixi qo‘llanmasi",
  title: "O‘zbekiston tarixi — dizayn namunasi",
  styles: {
    default: { document: { run: { font: SERIF, size: SZ.body, color: C.text }, paragraph: { spacing: { after: 80, line: 264 } } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: SANS, size: 38, bold: true, color: C.navy },
        paragraph: { spacing: { before: 0, after: 100 }, keepNext: true, keepLines: true, outlineLevel: 0,
          border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: ERA.teal, space: 4 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: SANS, size: 27, bold: true, color: ERA.teal },
        paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, keepLines: true, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: SANS, size: 24, bold: true, color: C.blue },
        paragraph: { spacing: { before: 120, after: 60 }, keepNext: true, keepLines: true, outlineLevel: 2 } },
    ],
  },
  numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 300, hanging: 200 } }, run: { color: C.blue } } }] }] },
  sections: [{
    properties: { page: { size: { width: PAGE_W, height: 16838 }, margin: { top: 1000, bottom: 900, left: MARGIN, right: MARGIN, header: 480, footer: 420 } } },
    headers: { default: new Header({ children: [new Paragraph({
      tabStops: [{ type: TabStopType.RIGHT, position: W }],
      border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C.greyLine, space: 3 } }, spacing: { after: 0 },
      children: [
        new TextRun({ text: "O‘zbekiston tarixi · DTM qo‘llanmasi", font: SANS, size: 16, color: C.grey }),
        new TextRun({ text: "\tTemuriylar davri", font: SANS, size: 16, color: ERA.teal, bold: true }),
      ] })] }) },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0 }, children: [
      new TextRun({ children: [PageNumber.CURRENT], font: SANS, size: 18, color: C.navy, bold: true }),
      new TextRun({ children: [" / ", PageNumber.TOTAL_PAGES], font: SANS, size: 18, color: C.greyMid }),
    ] })] }) },
    children: content,
  }],
});
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(process.argv[2], buf); console.log("ok"); });
