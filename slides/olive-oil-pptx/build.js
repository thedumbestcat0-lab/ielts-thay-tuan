// Team 02 · Case 9 · Olive oil in Spain — PowerPoint build (pptxgenjs)
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const pi = require("react-icons/pi");
const JSZip = require("jszip");
const fs = require("fs");
const SKILL = "/root/.claude/skills/synced/b91bcea4-0d00-45c0-92aa-dfe3096dba1d_9e7bcde4-b4ee-4b69-80bc-93fd1b132ca4/pptx";
const { applyTheme } = require(SKILL + "/scripts/apply_theme.js");

const OUT = process.argv[2] || "deck.pptx";
const NOTES = JSON.parse(fs.readFileSync(__dirname + "/notes.json", "utf8")).map(n => n.replace(/Group 09/g, "Team 02"));

// ---------- Theme (UI UX Pro Max: "Agriculture" earth green + harvest gold, tuned to olive) ----------
const THEME = {
  name: "Olive Grove",
  headFontFace: "Calibri",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "12160C", lt1: "FFFFFF", dk2: "24360E", lt2: "F5F6EE",
    accent1: "4E7A1C", accent2: "D9481F", accent3: "F0B21A", accent4: "2E6BE6",
    accent5: "CFE86A", accent6: "6B7160", hlink: "2E6BE6", folHlink: "4E7A1C",
  },
};
const H = THEME.colors;
const SOFT = { lime: "EEF6CF", gold: "FFF1C9", terra: "FCE3D9", line: "E2E4D6", muted: "5A604E", olive2: "6E9F2A", deep: "1B2A0A" };

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.title = "Why did the price of olive oil jump?";
pres.author = "Team 02";
pres.subject = "BA117IU Introduction to Microeconomics, Case 9";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;
const W = 13.333, HH = 7.5;

// ---------- Images ----------
async function png(svg, w) { return "image/png;base64," + (await sharp(Buffer.from(svg)).resize({ width: w }).png().toBuffer()).toString("base64"); }
const iconCache = {};
async function icon(name, color) {
  const k = name + color; if (iconCache[k]) return iconCache[k];
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(pi[name], { color: "#" + color, size: 256 }));
  return (iconCache[k] = await png(svg, 256));
}
function branchSVG(o = {}) {
  // hand-drawn olive branch: curved stem, two-tone leaves, olives with highlights
  const leafA = o.leafA || "#6E9F2A", leafB = o.leafB || "#4E7A1C", olive = o.olive || "#2F4A12", vein = o.vein || "#CFE86A";
  const leaves = [
    [120, 470, -40, 1], [175, 420, 30, 0], [230, 380, -55, 1], [290, 330, 20, 0], [340, 300, -60, 1],
    [400, 255, 15, 0], [450, 230, -70, 1], [510, 190, 5, 0], [560, 170, -75, 1], [615, 135, -10, 0], [665, 118, -60, 1],
  ];
  let s = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 760 560">`;
  s += `<path d="M40 540 C 180 430, 330 330, 470 240 S 650 120, 730 95" fill="none" stroke="${leafB}" stroke-width="9" stroke-linecap="round"/>`;
  leaves.forEach(([x, y, r, side], i) => {
    const off = side ? -1 : 1;
    s += `<g transform="translate(${x},${y}) rotate(${r + (side ? -30 : 150)})">`;
    s += `<path d="M0 0 C 30 -26, 95 -24, 130 0 C 95 24, 30 26, 0 0 Z" fill="${i % 2 ? leafA : leafB}"/>`;
    s += `<path d="M4 0 L 124 0" stroke="${vein}" stroke-opacity="0.55" stroke-width="2.5"/></g>`;
  });
  [[300, 372, 1], [328, 392, 0], [520, 238, 1], [548, 252, 0], [212, 445, 0]].forEach(([x, y, big]) => {
    const rx = big ? 26 : 22, ry = big ? 34 : 29;
    s += `<line x1="${x}" y1="${y - ry}" x2="${x - 6}" y2="${y - ry - 18}" stroke="${leafB}" stroke-width="4"/>`;
    s += `<ellipse cx="${x}" cy="${y}" rx="${rx}" ry="${ry}" fill="${olive}" transform="rotate(-18 ${x} ${y})"/>`;
    s += `<ellipse cx="${x - 8}" cy="${y - 11}" rx="${rx * 0.28}" ry="${ry * 0.2}" fill="#FFFFFF" fill-opacity="0.45" transform="rotate(-30 ${x - 8} ${y - 11})"/>`;
  });
  return s + `</svg>`;
}
function dropSVG(color) { // oil drop
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 260"><path d="M100 8 C 60 80, 18 130, 18 172 A 82 82 0 0 0 182 172 C 182 130, 140 80, 100 8 Z" fill="${color}"/><ellipse cx="68" cy="170" rx="16" ry="30" fill="#fff" fill-opacity="0.35" transform="rotate(20 68 170)"/></svg>`;
}

// ---------- Helpers ----------
const shadow = () => ({ type: "outer", blur: 14, offset: 3, angle: 90, color: "1B2A0A", opacity: 0.1 });
function T(slide, text, o) {
  slide.addText(text, Object.assign({ isTextBox: true, margin: 0, fontSize: 14, color: C.text1, valign: "top" }, o));
}
function card(slide, x, y, w, h, o = {}) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x, y, w, h, rectRadius: o.r ?? 0.14, fill: { color: o.fill || "FFFFFF" },
    line: o.line ? { color: o.line, width: 1 } : { type: "none" },
    shadow: o.noShadow ? undefined : shadow(), objectName: o.name,
  });
}
async function tile(slide, name, x, y, s, bg, fg, o = {}) {
  slide.addShape(o.circle ? pres.shapes.OVAL : pres.shapes.ROUNDED_RECTANGLE, { x, y, w: s, h: s, rectRadius: s * 0.28, fill: { color: bg }, line: { type: "none" }, objectName: o.name });
  slide.addImage({ data: await icon(name, fg), x: x + s * 0.22, y: y + s * 0.22, w: s * 0.56, h: s * 0.56, altText: o.alt || "" });
}
function chip(slide, text, x, y, w, bg, fg, o = {}) {
  slide.addText(text, { isTextBox: true, x, y, w, h: 0.34, margin: [0, 8, 0, 8], fontSize: o.size || 11, bold: true, color: fg, fill: { color: bg }, align: "center", valign: "middle", shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.17, charSpacing: o.cs ?? 1, objectName: o.name });
}
function line(slide, x1, y1, x2, y2, o) {
  const flipH = x2 < x1, flipV = y2 < y1;
  slide.addShape(pres.shapes.LINE, { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.max(Math.abs(x2 - x1), 0.001), h: Math.max(Math.abs(y2 - y1), 0.001), flipH, flipV, line: Object.assign({ color: H.dk1, width: 2 }, o.line), objectName: o.name });
}
const accentRun = (t, color = C.accent1) => ({ text: t, options: { fontFace: "Cambria", italic: true, color } });

// ---------- Layouts ----------
let BR_SMALL, BR_LIGHT;
async function defineLayouts() {
  BR_SMALL = await png(branchSVG(), 900);
  BR_LIGHT = await png(branchSVG({ leafA: "#4E7A1C", leafB: "#3A5C14", olive: "#CFE86A", vein: "#CFE86A" }), 1400);
  pres.defineSlideMaster({
    title: "Content", background: { color: "F6F7F1" },
    margin: [0.5, 0.6, 0.6, 0.6],
    objects: [
      { image: { data: BR_SMALL, x: 11.35, y: 0.18, w: 1.75, h: 1.29, transparency: 25, altText: "" } },
      { line: { x: 0.6, y: 7.0, w: 12.13, h: 0, line: { color: SOFT.line, width: 1 } } },
      { text: { text: "Team 02 · Case 9 · Olive oil in Spain", options: { x: 0.6, y: 7.08, w: 6, h: 0.28, fontSize: 10, color: SOFT.muted, margin: 0 } } },
      { placeholder: { options: { name: "kicker", type: "body", x: 0.6, y: 0.42, w: 9.5, h: 0.32, fontSize: 12, bold: true, color: C.accent1, charSpacing: 2, margin: 0 }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.74, w: 10.6, h: 0.86, fontSize: 30, bold: true, color: C.text1, margin: 0, valign: "top", align: "left" }, text: "" } },
    ],
    slideNumber: { x: 12.23, y: 7.08, w: 0.5, h: 0.28, fontSize: 10, color: SOFT.muted, align: "right" },
  });
  pres.defineSlideMaster({
    title: "Dark", background: { color: H.dk2 },
    objects: [
      { placeholder: { options: { name: "kicker", type: "body", x: 0.7, y: 0.55, w: 9, h: 0.32, fontSize: 12, bold: true, color: C.accent5, charSpacing: 2, margin: 0 }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: 0.7, y: 0.9, w: 10.0, h: 1.0, fontSize: 30, bold: true, color: C.background1, margin: 0, valign: "top", align: "left" }, text: "" } },
    ],
  });
}

// supply/demand geometry (normalised u,v in [0,1], v grows downward)
const Dl = [[0.08, 0.10], [0.92, 0.88]];
const Sl = (dx) => [[0.30 + dx, 0.90], [0.95 + dx, 0.12]];
function inter(a, b) {
  const [[x1, y1], [x2, y2]] = a, [[x3, y3], [x4, y4]] = b;
  const d = (x1 - x2) * (y3 - y4) - (y1 - y2) * (x3 - x4);
  const t = ((x1 - x3) * (y3 - y4) - (y1 - y3) * (x3 - x4)) / d;
  return [x1 + t * (x2 - x1), y1 + t * (y2 - y1)];
}
function sdDiagram(slide, box, st) {
  const { x, y, w, h } = box; const X = u => x + u * w, Y = v => y + v * h;
  card(slide, x - 0.35, y - 0.3, w + 0.7, h + 0.85, { name: "!!sdcard" });
  // axes
  line(slide, X(0), Y(1), X(0), Y(-0.02), { line: { color: H.dk1, width: 1.75, endArrowType: "triangle" }, name: "!!axisP" });
  line(slide, X(0), Y(1), X(1.02), Y(1), { line: { color: H.dk1, width: 1.75, endArrowType: "triangle" }, name: "!!axisQ" });
  T(slide, "Price", { x: X(0) + 0.1, y: Y(-0.04), w: 1, h: 0.26, fontSize: 11, bold: true, color: SOFT.muted, objectName: "!!lblP" });
  T(slide, "Quantity", { x: X(1) - 0.9, y: Y(1) + 0.08, w: 1, h: 0.26, fontSize: 11, bold: true, color: SOFT.muted, align: "right", objectName: "!!lblQ" });
  // demand
  line(slide, X(Dl[0][0]), Y(Dl[0][1]), X(Dl[1][0]), Y(Dl[1][1]), { line: { color: H.accent4, width: 3.5 }, name: "!!D" });
  T(slide, "D", { x: X(Dl[1][0]) - 0.05, y: Y(Dl[1][1]) - 0.42, w: 0.4, h: 0.32, fontSize: 16, bold: true, color: C.accent4, objectName: "!!Dlbl" });
  // ghost (old) supply
  if (st.ghost != null) {
    const g = Sl(st.ghost);
    line(slide, X(g[0][0]), Y(g[0][1]), X(g[1][0]), Y(g[1][1]), { line: { color: "A4A994", width: 2.25, dashType: "dash" }, name: "ghostS" });
    T(slide, st.ghostLabel, { x: X(g[1][0]) + 0.05, y: Y(g[1][1]) - 0.1, w: 1.2, h: 0.3, fontSize: 13, bold: true, color: "8A9078" });
    const e0 = inter(Dl, g);
    slide.addShape(pres.shapes.OVAL, { x: X(e0[0]) - 0.08, y: Y(e0[1]) - 0.08, w: 0.16, h: 0.16, fill: { color: "FFFFFF" }, line: { color: "8A9078", width: 1.5 } });
  }
  const s = Sl(st.dx);
  line(slide, X(s[0][0]), Y(s[0][1]), X(s[1][0]), Y(s[1][1]), { line: { color: H.accent2, width: 3.5 }, name: "!!S" });
  T(slide, st.sLabel, { x: X(s[1][0]) + 0.05, y: Y(s[1][1]) - 0.1, w: 1.3, h: 0.3, fontSize: 15, bold: true, color: C.accent2, objectName: "!!Slbl" });
  const e = inter(Dl, s);
  line(slide, X(0), Y(e[1]), X(e[0]), Y(e[1]), { line: { color: "8A9078", width: 1.25, dashType: "sysDash" }, name: "!!gP" });
  line(slide, X(e[0]), Y(e[1]), X(e[0]), Y(1), { line: { color: "8A9078", width: 1.25, dashType: "sysDash" }, name: "!!gQ" });
  T(slide, st.pLabel, { x: X(0) - 0.62, y: Y(e[1]) - 0.13, w: 0.55, h: 0.28, fontSize: 12, bold: true, align: "right", color: C.text1, objectName: "!!Pval" });
  T(slide, st.qLabel, { x: X(e[0]) - 0.3, y: Y(1) + 0.08, w: 0.6, h: 0.28, fontSize: 12, bold: true, align: "center", color: C.text1, objectName: "!!Qval" });
  slide.addShape(pres.shapes.OVAL, { x: X(e[0]) - 0.13, y: Y(e[1]) - 0.13, w: 0.26, h: 0.26, fill: { color: H.dk1 }, line: { color: "FFFFFF", width: 2 }, objectName: "!!E" });
  T(slide, st.eLabel, { x: X(e[0]) + 0.18, y: Y(e[1]) - 0.05, w: 0.5, h: 0.3, fontSize: 14, bold: true, color: C.text1, objectName: "!!Elbl" });
  if (st.arrow) { // shift arrow between curves
    const yy = 0.32, from = st.arrow[0], to = st.arrow[1];
    const ux = v => (v === "S" ? Sl(st.dx) : Sl(st.ghost))[0][0] + ((v === "S" ? Sl(st.dx) : Sl(st.ghost))[1][0] - (v === "S" ? Sl(st.dx) : Sl(st.ghost))[0][0]) * ((0.90 - yy) / 0.78);
    line(slide, X(ux("G")) + (to === "left" ? -0.12 : 0.12), Y(yy), X(ux("S")) + (to === "left" ? 0.12 : -0.12), Y(yy), { line: { color: H.accent2, width: 2.5, endArrowType: "triangle" }, name: "shiftArrow" });
  }
}

async function build() {
  await defineLayouts();
  const notes = NOTES;

  // ===== 1. Cover =====
  pres.addSection({ title: "Opening" });
  let s = pres.addSlide({ masterName: "Dark", sectionTitle: "Opening" });
  s.background = { color: H.dk2 };
  s.addImage({ data: BR_LIGHT, x: 6.6, y: 1.9, w: 7.6, h: 5.6, transparency: 10, altText: "Olive branch illustration" });
  s.addText("BA117IU · INTRODUCTION TO MICROECONOMICS", { placeholder: "kicker" });
  T(s, [{ text: "Why did the price of " }, accentRun("olive oil", H.accent5), { text: " jump?" }],
    { x: 0.7, y: 1.35, w: 7.6, h: 2.4, fontSize: 52, bold: true, color: C.background1, objectName: "!!coverTitle" });
  T(s, "Spain’s olive oil market, 2019–2025: a drought, a price spike and a slow way back down.",
    { x: 0.7, y: 3.85, w: 6.4, h: 0.8, fontSize: 18, color: "D7E3BE" });
  chip(s, "TEAM 02", 0.7, 4.95, 1.25, H.accent5, H.dk2);
  chip(s, "CASE 9", 2.05, 4.95, 1.1, "3A5418", "EEF6CF");
  chip(s, "SPAIN · 2019–2025", 3.25, 4.95, 2.1, "3A5418", "EEF6CF");
  // stat card
  card(s, 0.7, 5.6, 5.6, 1.35, { fill: "FFFFFF", name: "!!coverStat" });
  s.addImage({ data: await png(dropSVG("#F0B21A"), 200), x: 0.95, y: 5.8, w: 0.72, h: 0.94, altText: "" });
  T(s, "+98%", { x: 1.85, y: 5.75, w: 2.0, h: 0.75, fontSize: 40, bold: true, color: C.accent2 });
  T(s, [{ text: "World price, 2021/22 → 2023/24", options: { bold: true, breakLine: true } }, { text: "$4,470 → $8,860 per tonne" }],
    { x: 3.75, y: 5.86, w: 2.45, h: 0.8, fontSize: 12, color: C.text1 });
  s.addNotes(notes[0]);

  // ===== 2. Members =====
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Opening" });
  s.addText("TEAM 02 · CASE 9", { placeholder: "kicker" });
  s.addText("Members and contribution", { placeholder: "title" });
  const mem = [
    ["1", "Hồ Thiên Tuấn", "BAEMIU26103"], ["2", "Trần Diệp Khang", "BAMKIU26063"], ["3", "Trần Mỹ Vân", "BABAMQ26020"],
    ["4", "Mai Diệu Chi", "BABASY26006"], ["5", "Phạm Băng Tâm", "BABASY26015"],
  ];
  const hdr = ["No.", "Full name", "Student ID", "Contribution"].map(t => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: H.dk2 }, fontSize: 14 } }));
  const rows = [hdr].concat(mem.map((r, i) => [
    { text: r[0], options: { align: "center", bold: true, color: H.accent1 } }, { text: r[1], options: { bold: true } }, { text: r[2], options: { fontFace: "Consolas", color: SOFT.muted } }, { text: "     %", options: { align: "center", color: SOFT.muted } },
  ].map(c => (c.options.fill = { color: i % 2 ? "F5F6EE" : "FFFFFF" }, c))));
  rows.push([{ text: "", options: { fill: { color: SOFT.lime } } }, { text: "Total", options: { bold: true, fill: { color: SOFT.lime } } }, { text: "", options: { fill: { color: SOFT.lime } } }, { text: "100%", options: { bold: true, align: "center", fill: { color: SOFT.lime }, color: H.accent1 } }]);
  card(s, 0.6, 1.85, 8.2, 4.85, { name: "memCard" });
  s.addTable(rows, { x: 0.85, y: 2.1, w: 7.7, colW: [0.8, 3.1, 2.1, 1.7], rowH: 0.56, fontSize: 15, color: H.dk1, valign: "middle", border: { type: "solid", pt: 0.75, color: SOFT.line }, margin: [0, 0.12, 0, 0.12] });
  card(s, 9.2, 1.85, 3.55, 4.85, { fill: H.dk2 });
  s.addImage({ data: await icon("PiUsersThreeBold", H.accent5), x: 9.55, y: 2.2, w: 0.75, h: 0.75, altText: "" });
  T(s, "5", { x: 9.55, y: 3.1, w: 2.5, h: 1.1, fontSize: 66, bold: true, color: C.accent5 });
  T(s, "members, one case:", { x: 9.55, y: 4.2, w: 3, h: 0.35, fontSize: 15, color: "D7E3BE" });
  T(s, [{ text: "Olive oil – Spain, 2019–2025", options: { bold: true, breakLine: true } }, { text: "Two years of drought cut olive harvests.", options: { color: "D7E3BE" } }],
    { x: 9.55, y: 4.65, w: 2.95, h: 1.4, fontSize: 15, color: "FFFFFF" });
  s.addNotes("(Not presented. Fill in the contribution % for each member before submitting. The total must be 100%.)");

  // ===== 3. Background =====
  pres.addSection({ title: "Background" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Background" });
  s.addText("BACKGROUND", { placeholder: "kicker" });
  s.addText([{ text: "Two dry years " }, accentRun("halved"), { text: " Spain’s olive oil harvest" }], { placeholder: "title" });
  card(s, 0.6, 1.85, 7.9, 4.95);
  T(s, "Spain’s olive oil production, thousand tonnes", { x: 0.9, y: 2.05, w: 6, h: 0.3, fontSize: 13, bold: true, color: SOFT.muted });
  const seasons = ["2019/20", "2020/21", "2021/22", "2022/23", "2023/24", "2024/25"];
  const prod = [1125, 1389, 1492, 666, 853, 1380];
  s.addChart(pres.charts.BAR, [{ name: "Production", labels: seasons, values: prod }], {
    x: 0.8, y: 2.4, w: 7.5, h: 4.2, barDir: "col", barGapWidthPct: 45,
    chartColors: ["6E9F2A", "6E9F2A", "6E9F2A", "D9481F", "D9481F", "4E7A1C"],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", dataLabelFontSize: 13, dataLabelFontBold: true, dataLabelColor: H.dk1, dataLabelFontFace: "+mn-lt",
    catAxisLabelColor: SOFT.muted, catAxisLabelFontSize: 12, catAxisLabelFontFace: "+mn-lt", catAxisLineShow: false,
    valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, valAxisMinVal: 0, valAxisMaxVal: 1700,
    showLegend: false, showTitle: false,
  });
  // legend chips (not colour alone: text says which years)
  chip(s, "■ DROUGHT + HEAT: 2022/23, 2023/24", 4.35, 2.0, 3.95, SOFT.terra, "A1330F", { size: 10 });
  card(s, 8.85, 1.85, 3.9, 2.35, { fill: H.dk2 });
  s.addImage({ data: await icon("PiTrendDownBold", "F7A68C"), x: 9.15, y: 2.1, w: 0.55, h: 0.55, altText: "Down" });
  T(s, "−55%", { x: 9.15, y: 2.65, w: 3.4, h: 0.85, fontSize: 50, bold: true, color: "F7A68C" });
  T(s, "1,491.5 → 665.8 thousand tonnes, 2021/22 to 2022/23", { x: 9.15, y: 3.5, w: 3.4, h: 0.55, fontSize: 12.5, color: "D7E3BE" });
  const bg = [["PiCrownSimpleBold", "World’s No. 1 producer", "Spain makes more olive oil than any other country."], ["PiCloudRainBold", "Rain at the right time", "Olive trees need water in spring and autumn to give a good crop."]];
  for (let i = 0; i < 2; i++) {
    const yy = 4.42 + i * 1.22;
    card(s, 8.85, yy, 3.9, 1.08);
    await tile(s, bg[i][0], 9.05, yy + 0.2, 0.66, SOFT.lime, H.accent1);
    T(s, [{ text: bg[i][1], options: { bold: true, breakLine: true, fontSize: 14 } }, { text: bg[i][2], options: { color: SOFT.muted, fontSize: 11.5 } }], { x: 9.85, y: yy + 0.15, w: 2.8, h: 0.85 });
  }
  T(s, "Source: Team 02 case pack (International Olive Council; Olive Oil Times).", { x: 0.6, y: 6.74, w: 8, h: 0.24, fontSize: 9.5, color: SOFT.muted });
  s.addNotes(notes[2]);

  // ===== 4. Q1 =====
  pres.addSection({ title: "Analysis" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Analysis" });
  s.addText("QUESTION 1 · PRICE AND QUANTITY", { placeholder: "kicker" });
  s.addText([{ text: "When Spain made less oil, the world price went " }, accentRun("up", H.accent2)], { placeholder: "title" });
  card(s, 0.6, 1.85, 7.6, 4.95);
  T(s, "Spain’s production (thousand t)", { x: 0.9, y: 2.02, w: 4, h: 0.28, fontSize: 12.5, bold: true, color: C.accent1 });
  s.addChart(pres.charts.BAR, [{ name: "Production", labels: seasons, values: prod }], {
    x: 0.75, y: 2.25, w: 7.3, h: 2.1, barDir: "col", barGapWidthPct: 55, chartColors: ["6E9F2A"],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", dataLabelFontSize: 11, dataLabelColor: H.dk1, dataLabelFontFace: "+mn-lt",
    catAxisHidden: true, valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, valAxisMinVal: 0, valAxisMaxVal: 1800, showLegend: false,
  });
  T(s, "World price of olive oil (USD per tonne)", { x: 0.9, y: 4.35, w: 4.5, h: 0.28, fontSize: 12.5, bold: true, color: C.accent2 });
  s.addChart(pres.charts.LINE, [{ name: "World price", labels: seasons, values: [2628, 4185, 4470, 7710, 8860, 5465] }], {
    x: 0.75, y: 4.55, w: 7.3, h: 2.15, chartColors: ["D9481F"], lineSize: 3, lineDataSymbol: "circle", lineDataSymbolSize: 9,
    showValue: true, dataLabelPosition: "t", dataLabelFormatCode: "\"$\"#,##0", dataLabelFontSize: 11, dataLabelFontBold: true, dataLabelColor: "A1330F", dataLabelFontFace: "+mn-lt",
    catAxisLabelColor: SOFT.muted, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", catAxisLineShow: false,
    valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 11000, valGridLine: { color: "ECEDE4", size: 0.5 }, catGridLine: { style: "none" }, showLegend: false,
  });
  const q1 = [
    ["2022/23", "Production −55%", "Price +72%", "Drought: the harvest halves, the price jumps.", "PiTrendUpBold", SOFT.terra, "A1330F"],
    ["2023/24", "Production +28%", "Price +15%", "World output fell again and stocks were low.", "PiTrendUpBold", SOFT.gold, "8A5A00"],
    ["2024/25", "Production +62%", "Price −38%", "Rain returns: more oil, lower price.", "PiTrendDownBold", SOFT.lime, H.accent1],
  ];
  for (let i = 0; i < 3; i++) {
    const yy = 1.85 + i * 1.7, q = q1[i];
    card(s, 8.5, yy, 4.25, 1.52);
    chip(s, q[0], 8.72, yy + 0.2, 1.05, H.dk2, "FFFFFF");
    T(s, q[1], { x: 9.95, y: yy + 0.22, w: 2.6, h: 0.3, fontSize: 12.5, bold: true, color: SOFT.muted });
    await tile(s, q[4], 8.72, yy + 0.68, 0.62, q[5], q[6]);
    T(s, q[2], { x: 9.5, y: yy + 0.62, w: 3.1, h: 0.42, fontSize: 21, bold: true, color: q[6] });
    T(s, q[3], { x: 9.5, y: yy + 1.04, w: 3.15, h: 0.4, fontSize: 11.5, color: SOFT.muted });
  }
  T(s, "Sources: IOC; Olive Oil Times; IMF via FRED (POLVOILUSDM); IOC Dec 2023.", { x: 0.6, y: 6.74, w: 8, h: 0.24, fontSize: 9.5, color: SOFT.muted });
  s.addNotes(notes[3]);

  // ===== 5–6. Q2 (Morph pair) =====
  const SD = { x: 1.25, y: 2.25, w: 6.0, h: 3.95 };
  const split = (t, k) => { const i = t.indexOf(k); return i < 0 ? [t, ""] : [t.slice(0, i).trim(), t.slice(i).trim()]; };
  const [q2a, q2b] = split(notes[4], "The equilibrium");
  const q2cards = [
    ["PiDropSlashBold", SOFT.terra, "A1330F", "Fewer olives", "Less oil at every price, so supply shifts left: S₁ → S₂."],
    ["PiUsersBold", "E3ECFC", H.accent4, "Demand stays put", "Tastes, incomes and the number of buyers barely changed."],
    ["PiScalesBold", SOFT.lime, H.accent1, "E₁ → E₂", "Price up, quantity down. A demand rise would push both up, so this was a supply shock."],
  ];
  for (const after of [false, true]) {
    s = pres.addSlide({ masterName: "Content", sectionTitle: "Analysis" });
    s.addText("QUESTION 2 · DEMAND OR SUPPLY", { placeholder: "kicker" });
    s.addText([{ text: "The drought moved " }, accentRun("supply", H.accent2), { text: ", not demand" }], { placeholder: "title" });
    sdDiagram(s, SD, after
      ? { dx: -0.2, ghost: 0, ghostLabel: "S₁", sLabel: "S₂", pLabel: "P₂", qLabel: "Q₂", eLabel: "E₂", arrow: ["G", "left"] }
      : { dx: 0, sLabel: "S₁", pLabel: "P₁", qLabel: "Q₁", eLabel: "E₁" });
    const n = after ? 3 : 2;
    for (let i = 0; i < n; i++) {
      const yy = 1.85 + i * 1.65, c = q2cards[i];
      card(s, 8.5, yy, 4.25, 1.48, { name: "!!q2c" + i });
      await tile(s, c[0], 8.72, yy + 0.24, 0.7, c[1], c[2], { name: "!!q2t" + i });
      T(s, [{ text: c[3], options: { bold: true, fontSize: 16, breakLine: true } }, { text: c[4], options: { fontSize: 12, color: SOFT.muted } }], { x: 9.6, y: yy + 0.2, w: 3.0, h: 1.15, objectName: "!!q2x" + i });
    }
    if (!after) T(s, "Next: watch the supply curve move →", { x: 8.5, y: 5.25, w: 4.25, h: 0.3, fontSize: 12, italic: true, color: SOFT.muted, align: "center" });
    s.addNotes(after ? (q2b || "(Supply shifts left: S1 → S2.)") : q2a);
  }

  // ===== 7. Q3 elasticity gauge =====
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Analysis" });
  s.addText("QUESTION 3 · ELASTICITY", { placeholder: "kicker" });
  s.addText([{ text: "Buyers barely cut back, so the price had to " }, accentRun("rise a lot", H.accent2)], { placeholder: "title" });
  card(s, 0.6, 1.85, 5.6, 4.95);
  T(s, "Price elasticity of demand · midpoint method", { x: 0.9, y: 2.03, w: 5, h: 0.28, fontSize: 12.5, bold: true, color: SOFT.muted });
  const gc = { x: 3.4, y: 4.75 }, R = 2.05;
  s.addShape(pres.shapes.BLOCK_ARC, { x: gc.x - R, y: gc.y - R, w: 2 * R, h: 2 * R, angleRange: [180, 270], arcThicknessRatio: 0.26, fill: { color: H.accent2 }, line: { type: "none" } });
  s.addShape(pres.shapes.BLOCK_ARC, { x: gc.x - R, y: gc.y - R, w: 2 * R, h: 2 * R, angleRange: [270, 360], arcThicknessRatio: 0.26, fill: { color: "D9DCCB" }, line: { type: "none" } });
  T(s, "INELASTIC  < 1", { x: gc.x - R - 0.1, y: gc.y - R - 0.42, w: 1.9, h: 0.3, fontSize: 11, bold: true, color: "A1330F", charSpacing: 1 });
  T(s, "ELASTIC  > 1", { x: gc.x + R - 1.6, y: gc.y - R - 0.42, w: 1.7, h: 0.3, fontSize: 11, bold: true, color: SOFT.muted, align: "right", charSpacing: 1 });
  T(s, "0", { x: gc.x - R - 0.05, y: gc.y + 0.06, w: 0.55, h: 0.28, fontSize: 12, bold: true, color: SOFT.muted, align: "center" });
  T(s, "1", { x: gc.x - 0.2, y: gc.y - R - 0.08 + 0.6, w: 0.4, h: 0.28, fontSize: 12, bold: true, color: SOFT.muted, align: "center" });
  T(s, "2", { x: gc.x + R - 0.5, y: gc.y + 0.06, w: 0.55, h: 0.28, fontSize: 12, bold: true, color: SOFT.muted, align: "center" });
  const ang = (180 + 0.30 * 90) * Math.PI / 180, nl = R * 0.86;
  line(s, gc.x, gc.y, gc.x + nl * Math.cos(ang), gc.y + nl * Math.sin(ang), { line: { color: H.dk1, width: 4.5, endArrowType: "triangle" } });
  s.addShape(pres.shapes.OVAL, { x: gc.x - 0.2, y: gc.y - 0.2, w: 0.4, h: 0.4, fill: { color: H.dk1 }, line: { color: "FFFFFF", width: 2 } });
  T(s, "0.30", { x: 0.9, y: 5.05, w: 5, h: 0.95, fontSize: 56, bold: true, color: C.text1, align: "center" });
  T(s, "16.1 ÷ 53.2 = 0.30 · inelastic, less than 1", { x: 0.9, y: 6.0, w: 5, h: 0.3, fontSize: 13, color: SOFT.muted, align: "center" });
  // two stat tiles
  const st = [["Quantity (world consumption)", "3,329 → 2,834 thousand t", "%ΔQ = −16.1%", "PiTrendDownBold", "E3ECFC", H.accent4], ["Price per tonne", "$4,470 → $7,710", "%ΔP = +53.2%", "PiTrendUpBold", SOFT.terra, "A1330F"]];
  for (let i = 0; i < 2; i++) {
    const xx = 6.5 + i * 3.17; card(s, xx, 1.85, 3.0, 1.75);
    T(s, st[i][0], { x: xx + 0.22, y: 2.02, w: 2.6, h: 0.28, fontSize: 11.5, bold: true, color: SOFT.muted });
    await tile(s, st[i][3], xx + 0.22, 2.42, 0.55, st[i][4], st[i][5]);
    T(s, st[i][2], { x: xx + 0.88, y: 2.43, w: 2.05, h: 0.5, fontSize: 19, bold: true, color: st[i][5], valign: "middle" });
    T(s, st[i][1], { x: xx + 0.22, y: 3.1, w: 2.7, h: 0.3, fontSize: 12, color: C.text1 });
  }
  const why = [["PiSwapBold", "Few substitutes", "Other oils do not taste the same in Mediterranean food."], ["PiShoppingCartBold", "Bought every week", "A basic kitchen product for families."], ["PiCoinsBold", "Small share of spending", "A price rise hardly dents the budget."], ["PiTimerBold", "Habits take time", "In the short run people keep cooking the same way."]];
  for (let i = 0; i < 4; i++) {
    const xx = 6.5 + (i % 2) * 3.17, yy = 3.82 + Math.floor(i / 2) * 1.22;
    card(s, xx, yy, 3.0, 1.08);
    await tile(s, why[i][0], xx + 0.18, yy + 0.2, 0.62, SOFT.lime, H.accent1);
    T(s, [{ text: why[i][1], options: { bold: true, fontSize: 13, breakLine: true } }, { text: why[i][2], options: { fontSize: 10.5, color: SOFT.muted } }], { x: xx + 0.92, y: yy + 0.14, w: 1.98, h: 0.88 });
  }
  T(s, "World consumption: IOC, Dec 2023. Price: IMF via FRED. Supply is inelastic too in the short run: new trees take years to give olives.", { x: 0.6, y: 6.74, w: 12, h: 0.24, fontSize: 9.5, color: SOFT.muted });
  s.addNotes(notes[5]);

  // ===== 8–9. Q4 (Morph pair) =====
  const [q4a, q4b] = split(notes[6], "The world price");
  for (const after of [false, true]) {
    s = pres.addSlide({ masterName: "Content", sectionTitle: "Analysis" });
    s.addText("QUESTION 4 · THE FALL IN 2024/25", { placeholder: "kicker" });
    s.addText([{ text: "The rain came back, supply moved " }, accentRun("right"), { text: ", prices fell" }], { placeholder: "title" });
    sdDiagram(s, SD, after
      ? { dx: 0, ghost: -0.2, ghostLabel: "S 23/24", sLabel: "S 24/25", pLabel: "P₂", qLabel: "Q₂", eLabel: "E₂", arrow: ["G", "right"] }
      : { dx: -0.2, sLabel: "S 23/24", pLabel: "P₁", qLabel: "Q₁", eLabel: "E₁" });
    if (!after) {
      card(s, 8.5, 1.85, 4.25, 2.2, { name: "!!q4a" });
      await tile(s, "PiCloudRainBold", 8.75, 2.1, 0.8, "E3ECFC", H.accent4, { name: "!!q4icon" });
      T(s, [{ text: "2024/25: the rain returns", options: { bold: true, fontSize: 17, breakLine: true } }, { text: "Spain’s production 852.6 → 1,380 thousand t", options: { fontSize: 12.5, color: SOFT.muted } }], { x: 9.7, y: 2.12, w: 2.9, h: 1.0 });
      T(s, "+62%", { x: 8.75, y: 3.1, w: 3.8, h: 0.8, fontSize: 40, bold: true, color: C.accent1 });
      T(s, "Next: what happens to the price? →", { x: 8.5, y: 4.3, w: 4.25, h: 0.3, fontSize: 12, italic: true, color: SOFT.muted, align: "center" });
    } else {
      card(s, 8.5, 1.85, 4.25, 3.15, { name: "!!q4a" });
      const tr = [["", "Before", "After", "Change"], ["Production, Spain (k t)", "852.6", "1,380", "▲ +62%"], ["World price (USD/t)", "8,860", "5,465", "▼ −38%"], ["Farm price, EV (€/kg)", "8.99", "3.93", "▼ −56%"]];
      s.addTable(tr.map((r, i) => r.map((c, j) => ({ text: c, options: {
        bold: i === 0 || j === 3, fontSize: i === 0 ? 11 : 12, color: i === 0 ? SOFT.muted : j === 3 ? (i === 1 ? H.accent1 : "A1330F") : H.dk1,
        align: j === 0 ? "left" : "right", fill: { color: i === 0 ? "F5F6EE" : "FFFFFF" },
      } }))), { x: 8.7, y: 2.05, w: 3.85, colW: [1.75, 0.65, 0.65, 0.8], rowH: 0.62, valign: "middle", border: { type: "solid", pt: 0.5, color: SOFT.line }, margin: [0, 0.06, 0, 0.06] });
      T(s, "Farm price: Jan 2024 vs Feb 2025. Experts expected €3–4/kg, the 2021–22 level.", { x: 8.7, y: 4.6, w: 3.9, h: 0.36, fontSize: 10, color: SOFT.muted });
      card(s, 8.5, 5.2, 4.25, 1.55, { fill: SOFT.gold, noShadow: true });
      await tile(s, "PiStorefrontBold", 8.72, 5.42, 0.7, "FFFFFF", "8A5A00");
      T(s, [{ text: "But in supermarkets, prices came down ", options: {} }, { text: "much more slowly.", options: { bold: true } }], { x: 9.6, y: 5.42, w: 3.0, h: 1.15, fontSize: 15, color: "5C3D00", valign: "middle" });
    }
    s.addNotes(after ? (q4b || notes[6]) : q4a);
  }

  // ===== 10. Q5 =====
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Analysis" });
  s.addText("QUESTION 5 · SHOP PRICES", { placeholder: "kicker" });
  s.addText([{ text: "Farm prices " }, accentRun("halved"), { text: "; shop prices barely moved" }], { placeholder: "title" });
  card(s, 0.6, 1.85, 3.9, 2.35, { fill: H.dk2 });
  s.addImage({ data: await icon("PiPlantBold", H.accent5), x: 0.88, y: 2.08, w: 0.5, h: 0.5, altText: "" });
  T(s, "AT THE FARM", { x: 1.5, y: 2.17, w: 2.5, h: 0.3, fontSize: 11, bold: true, color: C.accent5, charSpacing: 2 });
  T(s, "−56%", { x: 0.88, y: 2.6, w: 3.4, h: 0.85, fontSize: 50, bold: true, color: "FFFFFF" });
  T(s, "€8.99 → €3.93 per kg, extra virgin, Jan 2024 → Feb 2025", { x: 0.88, y: 3.48, w: 3.4, h: 0.55, fontSize: 11.5, color: "D7E3BE" });
  card(s, 0.6, 4.4, 3.9, 2.35);
  s.addImage({ data: await icon("PiShoppingCartBold", "A1330F"), x: 0.88, y: 4.63, w: 0.5, h: 0.5, altText: "" });
  T(s, "IN SUPERMARKETS", { x: 1.5, y: 4.72, w: 2.6, h: 0.3, fontSize: 11, bold: true, color: "A1330F", charSpacing: 2 });
  T(s, "−€0.20", { x: 0.88, y: 5.15, w: 3.4, h: 0.85, fontSize: 50, bold: true, color: C.text1 });
  T(s, "per litre: the cut some chains made in February 2025", { x: 0.88, y: 6.03, w: 3.4, h: 0.55, fontSize: 11.5, color: SOFT.muted });
  card(s, 4.8, 1.85, 4.75, 4.9);
  T(s, "Five possible reasons", { x: 5.08, y: 2.03, w: 4, h: 0.32, fontSize: 15, bold: true });
  const rs = [["PiPackageBold", "Stocks", "bought when prices were high"], ["PiFileTextBold", "Contracts", "fixed for several months"], ["PiTruckBold", "Other costs", "bottling, transport, wages"], ["PiBuildingsBold", "Market power", "a few big bottlers and chains (oligopoly)"], ["PiTagBold", "Menu costs", "new prices and labels cost time and money"]];
  for (let i = 0; i < 5; i++) {
    const yy = 2.5 + i * 0.83;
    await tile(s, rs[i][0], 5.08, yy, 0.6, SOFT.lime, H.accent1);
    T(s, [{ text: `${i + 1}. ${rs[i][1]}`, options: { bold: true, fontSize: 13.5, breakLine: true } }, { text: rs[i][2], options: { fontSize: 11.5, color: SOFT.muted } }], { x: 5.85, y: yy + 0.02, w: 3.55, h: 0.62 });
  }
  card(s, 9.85, 1.85, 2.9, 4.9, { fill: SOFT.gold, noShadow: true });
  s.addImage({ data: await icon("PiReceiptBold", "8A5A00"), x: 10.12, y: 2.1, w: 0.6, h: 0.6, altText: "" });
  T(s, "What the government did", { x: 10.12, y: 2.85, w: 2.5, h: 0.7, fontSize: 15, bold: true, color: "5C3D00" });
  T(s, "VAT on olive oil", { x: 10.12, y: 3.6, w: 2.5, h: 0.3, fontSize: 12, color: "5C3D00" });
  [["0%", "July – Sept 2024"], ["2%", "Oct – Dec 2024"]].forEach(([v, d], i) => {
    const yy = 4.0 + i * 1.25; card(s, 10.1, yy, 2.4, 1.08, { noShadow: true });
    T(s, v, { x: 10.3, y: yy + 0.12, w: 1, h: 0.6, fontSize: 30, bold: true, color: "8A5A00" });
    T(s, d, { x: 10.3, y: yy + 0.7, w: 2.1, h: 0.28, fontSize: 11.5, color: SOFT.muted });
  });
  T(s, "Sources: Olive Oil Times (Feb 2025); Government of Spain, Council of Ministers (25 June 2024). Reasons: our analysis.", { x: 0.6, y: 6.78, w: 12, h: 0.2, fontSize: 9.5, color: SOFT.muted });
  s.addNotes(notes[7]);

  // ===== 11. Conclusion (dark) =====
  pres.addSection({ title: "Close" });
  s = pres.addSlide({ masterName: "Dark", sectionTitle: "Close" });
  s.addText("CONCLUSION", { placeholder: "kicker" });
  s.addText([{ text: "A supply shock, made bigger by " }, accentRun("inelastic demand", H.accent5)], { placeholder: "title" });
  const rowsC = [
    { tag: "2022–2024 · THE SPIKE", color: "F7A68C", items: [["PiSunBold", "Drought", "Spain’s production −55%"], ["PiArrowLeftBold", "Supply shifts left", "Less oil at every price"], ["PiScalesBold", "Inelastic demand", "Ed ≈ 0.30: Q −16%, P +53%"], ["PiTrendUpBold", "Price nearly doubles", "$4,470 → $8,860 / t"]] },
    { tag: "2024/25 · THE WAY BACK", color: H.accent5, items: [["PiCloudRainBold", "Rain returns", "Production +62%"], ["PiArrowRightBold", "Supply shifts right", "More oil at every price"], ["PiTrendDownBold", "Farm price −56%", "€8.99 → €3.93 / kg"], ["PiStorefrontBold", "Shops lag behind", "Stocks, contracts, costs, power"]] },
  ];
  for (let r = 0; r < 2; r++) {
    const yy = 2.25 + r * 2.3, row = rowsC[r];
    T(s, row.tag, { x: 0.7, y: yy, w: 5, h: 0.3, fontSize: 12, bold: true, color: row.color, charSpacing: 2 });
    for (let i = 0; i < 4; i++) {
      const xx = 0.7 + i * 3.05;
      card(s, xx, yy + 0.42, 2.7, 1.55, { fill: "2F4614", noShadow: true });
      s.addImage({ data: await icon(row.items[i][0], row.color), x: xx + 0.2, y: yy + 0.6, w: 0.45, h: 0.45, altText: "" });
      T(s, [{ text: row.items[i][1], options: { bold: true, fontSize: 15, color: "FFFFFF", breakLine: true } }, { text: row.items[i][2], options: { fontSize: 11.5, color: "C9D6AE" } }], { x: xx + 0.2, y: yy + 1.15, w: 2.4, h: 0.75 });
      if (i < 3) line(s, xx + 2.75, yy + 1.2, xx + 3.0, yy + 1.2, { line: { color: row.color, width: 2, endArrowType: "triangle" } });
    }
  }
  s.addImage({ data: BR_LIGHT, x: 10.75, y: 0.2, w: 2.4, h: 1.77, transparency: 35, altText: "" });
  T(s, "Thank you · questions welcome", { x: 0.7, y: 6.85, w: 6, h: 0.35, fontSize: 14, bold: true, color: C.accent5 });
  s.addNotes(notes[8]);

  // ===== 12. References =====
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Close" });
  s.addText("REFERENCES", { placeholder: "kicker" });
  s.addText("Sources", { placeholder: "title" });
  const refs = [
    ["International Olive Council (2022, December). World olive oil balance.", "internationaloliveoil.org", false],
    ["International Olive Council (2023, December). World olive oil balance.", "internationaloliveoil.org", true],
    ["Olive Oil Times (2025, February). Spanish olive oil prices fall as production recovers.", "oliveoiltimes.com", false],
    ["International Monetary Fund. Global price of olive oil (POLVOILUSDM), via FRED, Federal Reserve Bank of St. Louis.", "fred.stlouisfed.org/series/POLVOILUSDM", false],
    ["Government of Spain, La Moncloa (2024, June 25). Council of Ministers press conference.", "lamoncloa.gob.es", true],
    ["BA117IU Case 9 case pack (2026). Olive oil – Spain, 2019–2025.", "Course material", false],
  ];
  card(s, 0.6, 1.85, 12.15, 4.95);
  for (let i = 0; i < refs.length; i++) {
    const yy = 2.05 + i * 0.77;
    s.addShape(pres.shapes.OVAL, { x: 0.9, y: yy + 0.04, w: 0.46, h: 0.46, fill: { color: SOFT.lime }, line: { type: "none" } });
    T(s, String(i + 1), { x: 0.9, y: yy + 0.04, w: 0.46, h: 0.46, fontSize: 13, bold: true, color: C.accent1, align: "center", valign: "middle" });
    T(s, [{ text: refs[i][0], options: { fontSize: 13.5, breakLine: true } }, { text: refs[i][1], options: { fontSize: 11, color: SOFT.muted } }], { x: 1.6, y: yy, w: 9.3, h: 0.62 });
    if (refs[i][2]) chip(s, "ADDED BY OUR TEAM", 10.85, yy + 0.1, 1.7, SOFT.gold, "8A5A00", { size: 9 });
  }
  s.addNotes("(No need to present this slide. Keep it on screen during questions.)");

  // ===== 13. Backup =====
  pres.addSection({ title: "Backup" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Backup" });
  s.addText("BACKUP · ONLY IF SOMEONE ASKS", { placeholder: "kicker" });
  s.addText([{ text: "Who " }, accentRun("gained", H.accent1), { text: " and who " }, accentRun("lost?", H.accent2)], { placeholder: "title" });
  const bk = [
    ["LOST", SOFT.terra, "A1330F", "PiShoppingCartBold", "Consumers", "Paid about 72% more and bought less, so consumer surplus fell. Some may switch to sunflower oil.", "−CS"],
    ["LOST", SOFT.terra, "A1330F", "PiPlantBold", "Spanish farmers, 2022/23", "Revenue (production × world price) fell: output fell 55%, more than the price rose.", "$6.7bn → $5.1bn"],
    ["GAINED", SOFT.lime, H.accent1, "PiHandCoinsBold", "Sellers with oil to sell", "Farmers with normal harvests and firms with stocks sold at record prices.", "$14.9bn → $21.8bn"],
  ];
  for (let i = 0; i < 3; i++) {
    const xx = 0.6 + i * 4.12, b = bk[i];
    card(s, xx, 1.85, 3.9, 4.3);
    await tile(s, b[3], xx + 0.28, 2.1, 0.75, b[1], b[2]);
    chip(s, (b[0] === "LOST" ? "▼ " : "▲ ") + b[0], xx + 2.45, 2.3, 1.2, b[1], b[2]);
    T(s, b[4], { x: xx + 0.28, y: 3.05, w: 3.4, h: 0.4, fontSize: 18, bold: true });
    T(s, b[5], { x: xx + 0.28, y: 3.5, w: 3.4, h: 1.2, fontSize: 12.5, color: SOFT.muted });
    T(s, b[6], { x: xx + 0.28, y: 5.05, w: 3.4, h: 0.7, fontSize: 24, bold: true, color: b[2] });
  }
  card(s, 0.6, 6.3, 12.15, 0.55, { fill: H.dk2, noShadow: true, r: 0.1 });
  T(s, "With inelastic demand, a fall in supply raises total spending (P × Q): world spending +47%.", { x: 0.85, y: 6.3, w: 11.7, h: 0.55, fontSize: 13.5, bold: true, color: "FFFFFF", valign: "middle" });
  s.addNotes("(Backup slide: show it only if someone asks who gained or lost. Revenue figures are our estimates: tonnes × world price.)");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  await addTransitions(OUT);
  console.log("wrote", OUT);
}

// Morph transitions (fallback: fade) on every slide
async function addTransitions(file) {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const names = Object.keys(zip.files).filter(n => /^ppt\/slides\/slide\d+\.xml$/.test(n));
  for (const n of names) {
    const num = +n.match(/(\d+)/)[1];
    const dur = [6, 9].includes(num) ? 1800 : 900;
    const spd = dur > 1000 ? "slow" : "med";
    let x = await zip.file(n).async("string");
    if (x.includes("<p:transition")) continue;
    const tr = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159"><p:transition xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="${spd}" p14:dur="${dur}"><p159:morph option="byObject"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="${spd}"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>`;
    x = x.replace("</p:clrMapOvr>", "</p:clrMapOvr>" + tr);
    zip.file(n, x);
  }
  fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

build().catch(e => { console.error(e); process.exit(1); });
