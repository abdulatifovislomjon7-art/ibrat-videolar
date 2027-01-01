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
        new Paragraph({ children: runs([{ ph: it[0] }], { font: SANS, size: 28, bold: true, color: C.navy }), spacing: { after: 20 } }),
        new Paragraph({ children: runs(it[1], { font: SANS, size: 18 }), spacing: { after: 20 } }),
        new Paragraph({ children: runs([{ src: it[2] }], { font: SANS, size: 20 }), spacing: { after: 0 } }),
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
      cell([{ ph: it[0] }], { w: w1, align: AlignmentType.RIGHT, bold: true, color: C.navy, size: 20, borders: noBorders, mt: 40, mb: 60 }),
      new TableCell({
        width: { size: w2, type: WidthType.DXA }, borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 18, color: C.blue } },
        margins: { top: 20, bottom: 0, left: 0, right: 0 },
        children: [new Paragraph({ children: [new TextRun({ text: "●", color: C.blue, size: 18, font: SANS })], spacing: { after: 0 }, indent: { left: -75 } })],
      }),
      cell(null, { w: w3, borders: noBorders, mt: 40, mb: 60, paras: [
        [{ b: it[1] }],
        [{ t: "Natija: ", color: C.grey, size: 18 }, { ph: it[2] }, "  ", { src: it[3] }],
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
      cell([{ ph: a[1] }], { w: widths[1], keepNext: true }),
      cell([{ b: b[0] }], { w: widths[2], fill: C.skyHead, size: 18, color: C.navy, keepNext: true }),
      cell([{ ph: b[1] }], { w: widths[3], keepNext: true }),
    ] }));
  }
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: widths, rows, layout: TableLayoutType.FIXED });
}

// Sabab — voqea — oqibat sxemasi
function causeScheme() {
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
      ...lines.map((l) => new Paragraph({ spacing: { after: 30, line: 240 }, numbering: { reference: "bul", level: 0 }, children: runs([{ ph: l }], { font: SANS, size: 18 }) })),
    ],
  });
  const row1 = new TableRow({ cantSplit: true, children: [
    stage(widths[0], "SABABLAR VA SHART-SHAROIT", ["[asosiy sabab]", "[shart-sharoit]", "[bahona / turtki]"], C.greyBg, C.greyMid),
    arrow(a),
    stage(widths[2], "VOQEA: ISHTIROKCHILAR VA RIVOJ", ["[ishtirokchilar]", "[asosiy bosqichlar]", "[hal qiluvchi nuqta]"], C.sky, C.blue),
    arrow(a),
    stage(widths[4], "NATIJA VA OQIBATLAR", ["[yakuniy natija]", "[siyosiy oqibat]", "[iqtisodiy-ijtimoiy oqibat]"], C.navyBg, C.navy),
  ] });
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: widths, rows: [row1], layout: TableLayoutType.FIXED });
}

// ---------- MAZMUN ----------
const content = [];
const add = (...x) => content.push(...x);

// 1-bet: nom, manbalar, belgilar, mundarija
add(
  new Paragraph({ spacing: { before: 0, after: 40 }, children: [new TextRun({ text: "TARIX FANIDAN IMTIHON QO‘LLANMASI", font: SANS, size: 40, bold: true, color: C.navy })] }),
  new Paragraph({ spacing: { before: 0, after: 60 }, children: runs([{ ph: "[Davr / mavzu nomi]" }, "  ·  manbalar asosida tizimlashtirilgan bilim bazasi"], { font: SANS, size: 24, color: C.grey }) }),
  new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: C.blue, space: 4 } }, spacing: { after: 140 }, children: [] }),
  box("warn", "DIZAYN NAMUNASI", [[
    "Bu fayl qo‘llanmaning dizayn va sahifalash shabloni. Kulrang kursiv ", { ph: "[qavs ichidagi]" },
    " matnlar o‘rniga yuklangan kitoblardagi haqiqiy ma’lumotlar, sahifa havolalari bilan yoziladi. Shablonda birorta ham tarixiy fakt yo‘q.",
  ]]),
  gap(120),
  H3("Manbalar va havola tizimi"),
  dataTable([
    { t: "Kod", w: 700, bold: true, color: C.navy, align: AlignmentType.CENTER }, { t: "Kitob nomi", w: 3700 }, { t: "Muallif(lar)", w: 2300 },
    { t: "Nashr", w: 1400 }, { t: "Sahifa / holati", w: W - 8100 },
  ], [
    ["K1", [{ ph: "[1-kitob nomi]" }], [{ ph: "[muallif]" }], [{ ph: "[shahar, yil]" }], [{ ph: "[n bet]" }]],
    ["K2", [{ ph: "[2-kitob nomi]" }], [{ ph: "[muallif]" }], [{ ph: "[shahar, yil]" }], [{ ph: "[n bet]" }]],
    ["K3", [{ ph: "[3-kitob nomi]" }], [{ ph: "[muallif]" }], [{ ph: "[shahar, yil]" }], [{ ph: "[n bet]" }]],
  ]),
  gap(60),
  P([{ b: "Havola: " }, { src: "[K1: 112]" }, " – 1-kitob, 112-bet. ", { src: "[K1: 112; K2: 87]" }, " – ikki manba tasdiqlagan fakt. ",
    { b: "≠" }, " – manbalarda farq bor (9-bandga qarang). ", { b: "[?]" }, " – manbada aniq emas yoki o‘qilmagan; taxmin bilan to‘ldirilmaydi."], { after: 60 }),
  H3("Vizual bloklar"),
  dataTable([
    { t: "Blok", w: 2300, bold: true }, { t: "Rang", w: 1500 }, { t: "Vazifasi", w: W - 3800 },
  ], [
    ["Muhim sana", "Moviy", "Yodlanishi shart sanalar; kartochka yoki blok ko‘rinishida."],
    ["Shaxs kartasi", "To‘q ko‘k", "Ism, yillar, lavozim, ishlari, aloqalari, ahamiyati – bitta ixcham kartada."],
    ["Vaqt chizig‘i", "Moviy chiziq", "Voqealar ketma-ketligi va natijasi."],
    ["Sabab–oqibat sxemasi", "Kulrang → ko‘k", "Sabab, voqea va oqibatlar zanjiri."],
    ["Atama", "Kulrang", "Tarixiy atama, ma’nosi va qo‘llanish davri."],
    ["Chalkashtirmang!", "Qizil", "Testda adashtirishi mumkin bo‘lgan o‘xshash ma’lumotlar."],
    ["Xulosa", "To‘q ko‘k", "Bo‘lim yakunidagi asosiy fikrlar."],
  ]),
  gap(60),
  H3("Mundarija"),
  new TableOfContents("Mundarija", { hyperlink: true, headingStyleRange: "1-2" }),
);

// 1-BOB
add(
  new Paragraph({ children: [new PageBreak()], spacing: { after: 0 } }),
  H1("1-BOB. [Mavzu nomi]"),
  P([{ i: "Davr: " }, { ph: "[boshlanish – tugash yili]" }, { i: "   Hudud: " }, { ph: "[hudud]" }, { i: "   Manbalar: " }, { src: "[K1: 00–00; K2: 00–00; K3: 00–00]" }], { align: AlignmentType.LEFT, after: 100 }),

  H2("1.1. Mavzuning bayoni"),
  P(["Bu bo‘limda mavzu yuklangan manbalar asosida, sabab–oqibat zanjiri bo‘yicha izchil bayon qilinadi. Har bir jumla oxirida manba kodi va sahifa qo‘yiladi, shuning uchun har bir fakt kitobning qaysi betidan olinganini darhol tekshirish mumkin. ",
    { ph: "[Bayon matni: voqealar fonida asosiy jarayonlar, shaxslar va ularning roli.]" }, " ", { src: "[K1: 00]" }]),
  P(["Manbalar bir-birini tasdiqlagan joyda ikkala havola beriladi. Farq bo‘lsa, ", { b: "≠" }, " belgisi qo‘yiladi va batafsil solishtirish 1.9-bandga ko‘chiriladi: bayonning o‘zida qaysi manba to‘g‘ri ekani hal qilinmaydi. ",
    { ph: "[Bayonning davomi.]" }, " ", { src: "[K2: 00]" }]),
  gap(40),
  dateGrid([
    ["[yil, oy, kun]", [{ ph: "[voqea qisqacha]" }], "[K1: 00]"],
    ["[yil]", [{ ph: "[voqea qisqacha]" }], "[K1: 00; K2: 00]"],
    ["[yil]", [{ ph: "[voqea qisqacha]" }], "[K2: 00]"],
    ["[yil]", [{ ph: "[voqea qisqacha]" }], "[K3: 00]"],
  ]),
  gap(40),

  H2("1.2. Batafsil xronologiya"),
  dataTable([
    { t: "Sana", w: 1150, bold: true, color: C.navy }, { t: "Voqea", w: 2500 }, { t: "Ishtirokchilar", w: 1700 },
    { t: "Hudud", w: 1250 }, { t: "Natija", w: 2000 }, { t: "Manba", w: W - 8600 },
  ], [
    [[{ ph: "[sana]" }], [{ ph: "[voqea]" }], [{ ph: "[shaxslar]" }], [{ ph: "[joy]" }], [{ ph: "[natija]" }], [{ src: "[K1: 00]" }]],
    [[{ ph: "[yil]" }], [{ ph: "[voqea]" }], [{ ph: "[shaxslar]" }], [{ ph: "[joy]" }], [{ ph: "[natija]" }], [{ src: "[K1: 00; K2: 00]" }]],
    [[{ ph: "[yil]" }], [{ ph: "[bir yildagi 2-voqea]" }], [{ ph: "[shaxslar]" }], [{ ph: "[joy]" }], [{ ph: "[natija]" }], [{ src: "[K2: 00]" }]],
    [[{ ph: "[yil–yil]" }], [{ ph: "[jarayon: boshlanishi – yakuni]" }], [{ ph: "[shaxslar]" }], [{ ph: "[joy]" }], [{ ph: "[natija]" }], [{ src: "[K3: 00]" }]],
    [[{ ph: "[yil]" }, " ≠"], [{ ph: "[sanasi manbalarda farqli voqea]" }], [{ ph: "[shaxslar]" }], [{ ph: "[joy]" }], [{ ph: "[natija]" }], [{ src: "[K1: 00 / K2: 00]" }]],
  ]),
  gap(80),
  P([{ b: "Vaqt chizig‘i" }, " – test uchun eng muhim bosqichlar:"], { after: 60, keepNext: true }),
  timeline([
    ["[yil]", "[1-bosqich: boshlanish]", "[natija]", "[K1: 00]"],
    ["[yil]", "[2-bosqich: rivojlanish]", "[natija]", "[K2: 00]"],
    ["[yil]", "[3-bosqich: burilish nuqtasi]", "[natija]", "[K1: 00]"],
    ["[yil]", "[4-bosqich: yakun]", "[natija]", "[K3: 00]"],
  ]),

  H2("1.3. Tarixiy shaxslar"),
  personCard("[To‘liq ismi]", "[tug‘ilgan – vafot yili]  ·  faoliyati: [yil – yil]", [
    ["Lavozimlari", "[lavozim, yili bilan]"], ["Sulola / davlat", "[mansubligi]"],
    ["Muhim ishlari", "[islohot, qurilish, asar...]"], ["Ishtirok etgan voqealar", "[voqealar]"],
    ["Aloqalari", "[kimning o‘g‘li, raqibi, ittifoqchisi]"], ["Tarixiy ahamiyati", "[qisqa baho]"],
  ]),
  gap(80),
  personCard("[Ikkinchi shaxs ismi]", "[yillar]  ·  faoliyati: [yil – yil]", [
    ["Lavozimlari", "[lavozim]"], ["Sulola / davlat", "[mansubligi]"],
    ["Muhim ishlari", "[ishlari]"], ["Manba", "[K1: 00; K2: 00]"],
  ]),
  gap(80),
  box("warn", "⚠  CHALKASHTIRMANG: ISMDOSH SHAXSLAR", [
    { bullet: true, parts: [{ b: "[Ism I]" }, " – ", { ph: "[yillari, lavozimi, asosiy ishi]" }, " ", { src: "[K1: 00]" }] },
    { bullet: true, parts: [{ b: "[Ism II]" }, " – ", { ph: "[yillari, lavozimi, asosiy ishi]" }, " ", { src: "[K2: 00]" }] },
    { bullet: false, parts: [{ b: "Farqni eslab qolish: " }, { ph: "[bitta belgi bilan ajratish usuli]" }] },
  ]),

  H2("1.4. Muhim voqealar"),
  dataTable([
    { t: "Voqea", w: 2100, bold: true }, { t: "Sana", w: 1100 }, { t: "Tomonlar / qo‘mondonlar", w: 2200 },
    { t: "Joy", w: 1300 }, { t: "Natija", w: W - 7700 - 1000 }, { t: "Manba", w: 1000 },
  ], [
    [[{ ph: "[jang / qo‘zg‘olon]" }], [{ ph: "[sana]" }], [{ ph: "[tomonlar]" }], [{ ph: "[joy]" }], [{ ph: "[natija]" }], [{ src: "[K1: 00]" }]],
    [[{ ph: "[shartnoma / bitim]" }], [{ ph: "[sana]" }], [{ ph: "[tomonlar]" }], [{ ph: "[joy]" }], [{ ph: "[shartlari]" }], [{ src: "[K2: 00]" }]],
    [[{ ph: "[islohot]" }], [{ ph: "[sana]" }], [{ ph: "[tashabbuskor]" }], [{ ph: "[hudud]" }], [{ ph: "[mazmuni]" }], [{ src: "[K3: 00]" }]],
  ]),

  H2("1.5. Muhim raqamlar"),
  dataTable([
    { t: "Ko‘rsatkich", w: 3600, bold: true }, { t: "Qiymat", w: 1500, align: AlignmentType.CENTER, color: C.navy }, { t: "Izoh", w: W - 6300 }, { t: "Manba", w: 1200 },
  ], [
    [[{ ph: "[qo‘shin soni / aholi / soliq miqdori]" }], [{ ph: "[son]" }], [{ ph: "[qaysi yil, kimga tegishli]" }], [{ src: "[K1: 00]" }]],
    [[{ ph: "[ko‘rsatkich]" }], [{ ph: "[son] ≠ [son]" }], [{ ph: "[manbalar farqi]" }], [{ src: "[K1 / K2]" }]],
  ]),

  H2("1.6. Tarixiy atamalar"),
  box("term", "ATAMALAR", [
    [{ b: "[Atama 1]" }, " – ", { ph: "[ma’nosi; qaysi davrda, qayerda qo‘llangan]" }, " ", { src: "[K1: 00]" }],
    [{ b: "[Atama 2]" }, " – ", { ph: "[ma’nosi]" }, " ", { src: "[K2: 00]" }],
    [{ b: "[Atama 3]" }, " – ", { ph: "[ma’nosi]" }, " ", { src: "[K3: 00]" }],
  ]),

  H2("1.7. O‘xshash ma’lumotlarning farqlari"),
  dataTable([
    { t: "Taqqoslash mezoni", w: 2200, bold: true }, { t: "1-ma’lumot", w: 2500 }, { t: "2-ma’lumot", w: 2500 }, { t: "Asosiy farq", w: W - 7200 },
  ], [
    ["Sana", [{ ph: "[voqea A — yil]" }], [{ ph: "[voqea B — yil]" }], [{ ph: "[farq]" }]],
    ["Ishtirokchilar", [{ ph: "[A tomonlari]" }], [{ ph: "[B tomonlari]" }], [{ ph: "[farq]" }]],
    ["Joy", [{ ph: "[A joyi]" }], [{ ph: "[B joyi]" }], [{ ph: "[farq]" }]],
    ["Natija", [{ ph: "[A natijasi]" }], [{ ph: "[B natijasi]" }], [{ ph: "[farq]" }]],
    ["Manba", [{ src: "[K1: 00]" }], [{ src: "[K2: 00]" }], ["—"]],
  ], { headFill: C.blue }),

  H2("1.8. Sabab va oqibatlar"),
  P([{ b: "[Voqea nomi]" }, " – manbalarda keltirilgan zanjir:"], { after: 60, keepNext: true }),
  causeScheme(),

  H2("1.9. Kitoblar o‘rtasidagi tafovutlar"),
  dataTable([
    { t: "Masala", w: 2000, bold: true }, { t: "K1", w: 2100 }, { t: "K2", w: 2100 }, { t: "K3", w: 2100 }, { t: "Tafovut turi", w: W - 8300 },
  ], [
    [[{ ph: "[voqea sanasi]" }], [{ ph: "[yil]" }, " ", { src: "[00-b.]" }], [{ ph: "[yil]" }, " ", { src: "[00-b.]" }], ["— ", { i: "(yo‘q)" }], ["Sana"]],
    [[{ ph: "[shaxs ismi]" }], [{ ph: "[yozilishi]" }], [{ ph: "[yozilishi]" }], [{ ph: "[yozilishi]" }], ["Ism"]],
    [[{ ph: "[voqea bahosi]" }], [{ ph: "[talqin]" }], [{ ph: "[talqin]" }], [{ ph: "[talqin]" }], ["Talqin"]],
  ], { headFill: C.grey }),
  P([{ i: "Izoh: qaysi manba to‘g‘ri ekani belgilanmaydi – faqat farq va sahifalar qayd etiladi." }], { before: 60, after: 60 }),

  H2("1.10. Test uchun eng muhim ma’lumotlar"),
  bullet([{ b: "Sana: " }, { ph: "[eng ko‘p so‘raladigan sana va voqea]" }, " ", { src: "[K1: 00]" }]),
  bullet([{ b: "Shaxs: " }, { ph: "[shaxs → asosiy ishi]" }, " ", { src: "[K2: 00]" }]),
  bullet([{ b: "Ketma-ketlik: " }, { ph: "[voqea 1] → [voqea 2] → [voqea 3]" }]),
  bullet([{ b: "Tuzoq: " }, { ph: "[testda chalg‘ituvchi variant sifatida beriladigan o‘xshash fakt]" }], { after: 80 }),
  gap(40),
  box("key", "1.11. TAKRORLASH UCHUN QISQA XULOSA", [
    { bullet: true, parts: [{ ph: "[1-asosiy fikr — bir jumlada]" }] },
    { bullet: true, parts: [{ ph: "[2-asosiy fikr]" }] },
    { bullet: true, parts: [{ ph: "[3-asosiy fikr]" }] },
  ]),
);

// Test bo'limlari (A–J)
add(
  H1("TEST UCHUN YAKUNIY BO‘LIMLAR"),
  P(["Bu qism barcha boblardagi ma’lumotlarni test formatida qayta guruhlaydi: har bir qator tegishli bob va manbaga havola qiladi."], { after: 80 }),
  H2("A–B. Eng muhim sanalar va shaxslar"),
  dataTable([
    { t: "Sana", w: 1300, bold: true, color: C.navy }, { t: "Voqea", w: 3300 }, { t: "Shaxs", w: 2200 }, { t: "Bob", w: 900, align: AlignmentType.CENTER }, { t: "Manba", w: W - 7700 },
  ], [
    [[{ ph: "[yil]" }], [{ ph: "[voqea]" }], [{ ph: "[shaxs]" }], ["1"], [{ src: "[K1: 00]" }]],
    [[{ ph: "[yil]" }], [{ ph: "[voqea]" }], [{ ph: "[shaxs]" }], ["1"], [{ src: "[K2: 00]" }]],
  ]),
  H2("C–E. Moslashtirish jadvallari"),
  dataTable([
    { t: "Tur", w: 2200, bold: true }, { t: "Chap ustun", w: 2700 }, { t: "→", w: 500, align: AlignmentType.CENTER }, { t: "O‘ng ustun", w: 3000 }, { t: "Manba", w: W - 8400 },
  ], [
    ["C. Shaxs – voqea", [{ ph: "[shaxs]" }], "→", [{ ph: "[voqea]" }], [{ src: "[K1: 00]" }]],
    ["D. Sana – voqea", [{ ph: "[sana]" }], "→", [{ ph: "[voqea]" }], [{ src: "[K2: 00]" }]],
    ["E. Hukmdor – sulola", [{ ph: "[hukmdor]" }], "→", [{ ph: "[sulola, hukmronlik yillari]" }], [{ src: "[K3: 00]" }]],
  ]),
  H2("F–J. Sabab–oqibat, ketma-ketlik, atamalar, tuzoqlar"),
  P(["Bu bandlar 1.7–1.10-bo‘limlardagi format bilan tuziladi: F – sabab va oqibatlar, G – o‘xshash ma’lumotlar farqi, H – tartiblash uchun voqealar ro‘yxati, I – atamalar lug‘ati, J – chalkashishi mumkin bo‘lgan ma’lumotlar."], { after: 80 }),
  box("warn", "⚠  J. CHALKASHISHI MUMKIN BO‘LGAN MA’LUMOTLAR", [
    { bullet: true, parts: [{ ph: "[Yaqin yillar: A — yil / B — yil]" }, " ", { src: "[K1: 00]" }] },
    { bullet: true, parts: [{ ph: "[Bir xil nomdagi janglar: 1-jang / 2-jang]" }, " ", { src: "[K2: 00]" }] },
  ]),
  H2("Aniqlanmagan ma’lumotlar"),
  dataTable([
    { t: "Ma’lumot", w: 3500, bold: true }, { t: "Sababi", w: 3600 }, { t: "Manba", w: W - 7100 },
  ], [
    [[{ ph: "[ma’lumot]" }], [{ ph: "[sahifa o‘qilmadi / manbada aniq emas / manbalar zid]" }], [{ src: "[K1: 00]" }]],
  ], { headFill: C.grey }),
);

// ---------- Hujjat ----------
const doc = new Document({
  creator: "Tarix qo‘llanmasi",
  title: "Tarix fanidan imtihon qo‘llanmasi — dizayn namunasi",
  features: { updateFields: false },
  styles: {
    default: { document: { run: { font: SERIF, size: SZ.body, color: C.text }, paragraph: { spacing: { after: 80, line: 264 } } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: SANS, size: 40, bold: true, color: C.navy },
        paragraph: { spacing: { before: 360, after: 100 }, keepNext: true, keepLines: true, outlineLevel: 0,
          border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: C.blue, space: 4 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: SANS, size: 28, bold: true, color: C.navy },
        paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, keepLines: true, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: SANS, size: 24, bold: true, color: C.blue },
        paragraph: { spacing: { before: 120, after: 60 }, keepNext: true, keepLines: true, outlineLevel: 2 } },
      { id: "TOC1", name: "toc 1", basedOn: "Normal", next: "Normal", run: { font: SANS, size: 21, bold: true, color: C.navy }, paragraph: { spacing: { before: 40, after: 20 } } },
      { id: "TOC2", name: "toc 2", basedOn: "Normal", next: "Normal", run: { font: SERIF, size: 21 }, paragraph: { spacing: { before: 0, after: 10 }, indent: { left: 300 } } },
    ],
  },
  numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 300, hanging: 200 } }, run: { color: C.blue } } }] }] },
  sections: [{
    properties: {
      titlePage: true,
      page: { size: { width: PAGE_W, height: 16838 }, margin: { top: 1000, bottom: 900, left: MARGIN, right: MARGIN, header: 480, footer: 420 } },
    },
    headers: {
      default: new Header({ children: [new Paragraph({
        tabStops: [{ type: TabStopType.RIGHT, position: W }],
        border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C.greyLine, space: 3 } },
        spacing: { after: 0 },
        children: [
          new TextRun({ text: "Tarix fanidan imtihon qo‘llanmasi", font: SANS, size: 16, color: C.grey }),
          new TextRun({ text: "\tManbalar: K1 · K2 · K3", font: SANS, size: 16, color: C.grey }),
        ],
      })] }),
      first: new Header({ children: [new Paragraph({ children: [] })] }),
    },
    footers: {
      default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0 }, children: [
        new TextRun({ children: [PageNumber.CURRENT], font: SANS, size: 18, color: C.navy, bold: true }),
        new TextRun({ children: [" / ", PageNumber.TOTAL_PAGES], font: SANS, size: 18, color: C.greyMid }),
      ] })] }),
      first: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0 }, children: [
        new TextRun({ children: [PageNumber.CURRENT], font: SANS, size: 18, color: C.navy, bold: true }),
        new TextRun({ children: [" / ", PageNumber.TOTAL_PAGES], font: SANS, size: 18, color: C.greyMid }),
      ] })] }),
    },
    children: content,
  }],
});

Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(process.argv[2], buf); console.log("ok", process.argv[2]); });
