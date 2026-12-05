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
// ---------- 3D renders (three.js, studio light) ----------
const R3 = __dirname + "/r3d/";
const img = (f) => "image/png;base64," + fs.readFileSync(R3 + f).toString("base64");
const rule = (slide, x, y, w, color = SOFT.line, wt = 1) => slide.addShape(pres.shapes.LINE, { x, y, w, h: 0, line: { color, width: wt } });
const num = (slide, n, x, y, color = C.accent1, size = 30) => T(slide, n, { x, y, w: 0.9, h: 0.6, fontSize: size, fontFace: "Cambria", italic: true, color });

async function defineLayouts() {
  pres.defineSlideMaster({
    title: "Content", background: { color: "F6F7F1" },
    margin: [0.5, 0.6, 0.6, 0.6],
    objects: [
      { text: { text: "Team 02 · Case 9 · Olive oil in Spain", options: { x: 0.6, y: 7.05, w: 6, h: 0.28, fontSize: 10, color: SOFT.muted, margin: 0 } } },
      { placeholder: { options: { name: "kicker", type: "body", x: 0.6, y: 0.42, w: 9.5, h: 0.32, fontSize: 12, bold: true, color: C.accent1, charSpacing: 3, margin: 0 }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.74, w: 12.1, h: 0.86, fontSize: 32, bold: true, color: C.text1, margin: 0, valign: "top", align: "left" }, text: "" } },
    ],
    slideNumber: { x: 12.23, y: 7.05, w: 0.5, h: 0.28, fontSize: 10, color: SOFT.muted, align: "right" },
  });
  pres.defineSlideMaster({
    title: "Dark", background: { color: H.dk2 },
    objects: [
      { placeholder: { options: { name: "kicker", type: "body", x: 0.7, y: 0.55, w: 9, h: 0.32, fontSize: 12, bold: true, color: C.accent5, charSpacing: 3, margin: 0 }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: 0.7, y: 0.9, w: 10.0, h: 1.0, fontSize: 32, bold: true, color: C.background1, margin: 0, valign: "top", align: "left" }, text: "" } },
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
  card(slide, x - 0.45, y - 0.35, w + 0.9, h + 0.95, { name: "!!sdcard", r: 0.2 });
  line(slide, X(0), Y(1), X(0), Y(-0.02), { line: { color: H.dk1, width: 1.75, endArrowType: "triangle" }, name: "!!axisP" });
  line(slide, X(0), Y(1), X(1.02), Y(1), { line: { color: H.dk1, width: 1.75, endArrowType: "triangle" }, name: "!!axisQ" });
  T(slide, "Price", { x: X(0) + 0.1, y: Y(-0.04), w: 1, h: 0.26, fontSize: 11, bold: true, color: SOFT.muted, objectName: "!!lblP" });
  T(slide, "Quantity", { x: X(1) - 0.9, y: Y(1) + 0.08, w: 1, h: 0.26, fontSize: 11, bold: true, color: SOFT.muted, align: "right", objectName: "!!lblQ" });
  line(slide, X(Dl[0][0]), Y(Dl[0][1]), X(Dl[1][0]), Y(Dl[1][1]), { line: { color: H.accent4, width: 4 }, name: "!!D" });
  T(slide, "D", { x: X(Dl[1][0]) - 0.05, y: Y(Dl[1][1]) - 0.42, w: 0.4, h: 0.32, fontSize: 16, bold: true, color: C.accent4, objectName: "!!Dlbl" });
  if (st.ghost != null) {
    const g = Sl(st.ghost);
    line(slide, X(g[0][0]), Y(g[0][1]), X(g[1][0]), Y(g[1][1]), { line: { color: "A4A994", width: 2.25, dashType: "dash" }, name: "ghostS" });
    T(slide, st.ghostLabel, { x: X(g[1][0]) + 0.05, y: Y(g[1][1]) - 0.1, w: 1.2, h: 0.3, fontSize: 13, bold: true, color: "8A9078" });
    const e0 = inter(Dl, g);
    slide.addShape(pres.shapes.OVAL, { x: X(e0[0]) - 0.08, y: Y(e0[1]) - 0.08, w: 0.16, h: 0.16, fill: { color: "FFFFFF" }, line: { color: "8A9078", width: 1.5 } });
  }
  const s = Sl(st.dx);
  line(slide, X(s[0][0]), Y(s[0][1]), X(s[1][0]), Y(s[1][1]), { line: { color: H.accent2, width: 4 }, name: "!!S" });
  T(slide, st.sLabel, { x: X(s[1][0]) + 0.05, y: Y(s[1][1]) - 0.1, w: 1.3, h: 0.3, fontSize: 15, bold: true, color: C.accent2, objectName: "!!Slbl" });
  const e = inter(Dl, s);
  line(slide, X(0), Y(e[1]), X(e[0]), Y(e[1]), { line: { color: "8A9078", width: 1.25, dashType: "sysDash" }, name: "!!gP" });
  line(slide, X(e[0]), Y(e[1]), X(e[0]), Y(1), { line: { color: "8A9078", width: 1.25, dashType: "sysDash" }, name: "!!gQ" });
  T(slide, st.pLabel, { x: X(0) - 0.62, y: Y(e[1]) - 0.13, w: 0.55, h: 0.28, fontSize: 12, bold: true, align: "right", color: C.text1, objectName: "!!Pval" });
  T(slide, st.qLabel, { x: X(e[0]) - 0.3, y: Y(1) + 0.08, w: 0.6, h: 0.28, fontSize: 12, bold: true, align: "center", color: C.text1, objectName: "!!Qval" });
  slide.addShape(pres.shapes.OVAL, { x: X(e[0]) - 0.14, y: Y(e[1]) - 0.14, w: 0.28, h: 0.28, fill: { color: H.dk1 }, line: { color: "FFFFFF", width: 2 }, objectName: "!!E", shadow: shadow() });
  T(slide, st.eLabel, { x: X(e[0]) + 0.2, y: Y(e[1]) - 0.05, w: 0.5, h: 0.3, fontSize: 14, bold: true, color: C.text1, objectName: "!!Elbl" });
  if (st.arrow) {
    const yy = 0.32, at = (L) => L[0][0] + (L[1][0] - L[0][0]) * ((0.90 - yy) / 0.78);
    const from = at(Sl(st.ghost)), to = at(Sl(st.dx)), d = to > from ? 1 : -1;
    line(slide, X(from) + 0.15 * d, Y(yy), X(to) - 0.15 * d, Y(yy), { line: { color: H.accent2, width: 2.5, endArrowType: "triangle" }, name: "shiftArrow" });
  }
}

async function build() {
  await defineLayouts();
  const notes = NOTES;
  const HERO = img("hero.png"), DROP = img("drop.png"), BARS = img("bars.png"), GAUGE = img("gauge.png");

  // ===== 1. Cover =====
  pres.addSection({ title: "Opening" });
  let s = pres.addSlide({ masterName: "Dark", sectionTitle: "Opening" });
  s.addImage({ data: HERO, x: 5.2, y: 0.55, w: 8.6, h: 6.45, objectName: "!!olive", altText: "3D olive branch with olives and drops of oil" });
  s.addText("BA117IU · INTRODUCTION TO MICROECONOMICS", { placeholder: "kicker" });
  T(s, [{ text: "Why did the price of " }, accentRun("olive oil", H.accent5), { text: " jump?" }],
    { x: 0.7, y: 1.3, w: 6.6, h: 2.6, fontSize: 54, bold: true, color: C.background1, objectName: "!!coverTitle" });
  T(s, "Spain’s olive oil market, 2019–2025: a drought, a price spike and a slow way back down.",
    { x: 0.7, y: 4.0, w: 5.6, h: 0.8, fontSize: 18, color: "D7E3BE" });
  rule(s, 0.7, 5.15, 5.0, "4A6326");
  T(s, "+98%", { x: 0.7, y: 5.35, w: 2.6, h: 1.0, fontSize: 60, bold: true, color: C.accent3, objectName: "!!bigstat" });
  T(s, [{ text: "World price of olive oil", options: { bold: true, breakLine: true, color: "FFFFFF" } }, { text: "$4,470 → $8,860 per tonne, 2021/22 → 2023/24" }],
    { x: 3.25, y: 5.5, w: 2.9, h: 0.8, fontSize: 12.5, color: "C9D6AE" });
  T(s, "TEAM 02  ·  CASE 9  ·  SPAIN 2019–2025", { x: 0.7, y: 6.75, w: 6, h: 0.3, fontSize: 11, bold: true, color: C.accent5, charSpacing: 3 });
  s.addNotes(notes[0]);

  // ===== 2. Members =====
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Opening" });
  s.addText("TEAM 02 · CASE 9", { placeholder: "kicker" });
  s.addText("Who we are", { placeholder: "title" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 8.55, y: 0.35, w: 4.45, h: 6.5, rectRadius: 0.25, fill: { color: H.dk2 }, line: { type: "none" }, objectName: "!!panel" });
  s.addImage({ data: HERO, x: 8.4, y: 3.15, w: 4.6, h: 3.45, objectName: "!!olive", altText: "3D olive branch" });
  T(s, "Olive oil – Spain", { x: 8.95, y: 0.8, w: 3.8, h: 0.45, fontSize: 20, bold: true, color: "FFFFFF" });
  T(s, "2019–2025 · Two years of drought cut olive harvests.", { x: 8.95, y: 1.3, w: 3.7, h: 0.7, fontSize: 13, color: "C9D6AE" });
  const mem = [["Hồ Thiên Tuấn", "BAEMIU26103"], ["Trần Diệp Khang", "BAMKIU26063"], ["Trần Mỹ Vân", "BABAMQ26020"], ["Mai Diệu Chi", "BABASY26006"], ["Phạm Băng Tâm", "BABASY26015"]];
  rule(s, 0.6, 1.95, 7.4, H.dk1, 1.25);
  mem.forEach(([n, id], i) => {
    const yy = 2.1 + i * 0.95;
    num(s, "0" + (i + 1), 0.6, yy + 0.08, C.accent1, 28);
    T(s, n, { x: 1.6, y: yy + 0.12, w: 4.2, h: 0.5, fontSize: 24, bold: true, valign: "middle" });
    T(s, id, { x: 5.6, y: yy + 0.12, w: 2.4, h: 0.5, fontSize: 15, fontFace: "Consolas", color: SOFT.muted, align: "right", valign: "middle" });
    rule(s, 0.6, yy + 0.85, 7.4);
  });
  s.addNotes("(Not presented: member list.)");

  // ===== 3. Background =====
  pres.addSection({ title: "Background" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Background" });
  s.addText("BACKGROUND", { placeholder: "kicker" });
  s.addText([{ text: "Two dry years " }, accentRun("halved"), { text: " Spain’s olive oil harvest" }], { placeholder: "title" });
  T(s, "Spain’s olive oil production, thousand tonnes", { x: 0.6, y: 1.8, w: 6, h: 0.3, fontSize: 13, bold: true, color: SOFT.muted });
  s.addImage({ data: BARS, x: 0.3, y: 2.05, w: 7.6, h: 4.97, objectName: "!!bars", altText: "3D bar chart: 1,125; 1,389; 1,492; 666; 853; 1,380 thousand tonnes, 2019/20 to 2024/25" });
  T(s, [{ text: "■ ", options: { color: "E0702F" } }, { text: "Orange = drought and heat years (2022/23, 2023/24)" }], { x: 0.6, y: 6.72, w: 7, h: 0.25, fontSize: 10.5, color: SOFT.muted });
  T(s, "−55%", { x: 8.5, y: 1.85, w: 4.3, h: 1.45, fontSize: 96, bold: true, color: C.accent2, objectName: "!!bigstat" });
  T(s, "Spain’s harvest: 1,491.5 → 665.8 thousand tonnes, from 2021/22 to 2022/23.", { x: 8.55, y: 3.35, w: 4.1, h: 0.62, fontSize: 14, color: C.text1 });
  rule(s, 8.55, 4.2, 4.2, H.dk1, 1.25);
  [["World’s No. 1 producer", "Spain makes more olive oil than any other country."], ["Rain at the right time", "Olive trees need water in spring and autumn to give a good crop."]].forEach(([a, b], i) => {
    const yy = 4.35 + i * 1.15;
    num(s, "0" + (i + 1), 8.55, yy, C.accent1, 24);
    T(s, [{ text: a, options: { bold: true, fontSize: 16, breakLine: true } }, { text: b, options: { fontSize: 12.5, color: SOFT.muted } }], { x: 9.35, y: yy + 0.05, w: 3.4, h: 0.95 });
    if (i === 0) rule(s, 8.55, yy + 1.05, 4.2);
  });
  T(s, "Source: Team 02 case pack (International Olive Council; Olive Oil Times).", { x: 8.55, y: 6.72, w: 4.3, h: 0.25, fontSize: 9.5, color: SOFT.muted });
  s.addNotes(notes[2]);

  // ===== 4. Q1 (native 3D column chart + line) =====
  pres.addSection({ title: "Analysis" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Analysis" });
  s.addText("QUESTION 1 · PRICE AND QUANTITY", { placeholder: "kicker" });
  s.addText([{ text: "When Spain made less oil, the world price went " }, accentRun("up", H.accent2)], { placeholder: "title" });
  const seasons = ["2019/20", "2020/21", "2021/22", "2022/23", "2023/24", "2024/25"];
  const prod = [1125, 1389, 1492, 666, 853, 1380];
  card(s, 0.6, 1.8, 7.0, 5.0, { r: 0.2, name: "!!q1card" });
  T(s, [{ text: "■ ", options: { color: "6E9F2A" } }, { text: "Spain’s production, thousand t" }], { x: 0.85, y: 1.98, w: 4, h: 0.28, fontSize: 12.5, bold: true });
  s.addChart(pres.charts.BAR3D, [{ name: "Production", labels: seasons, values: prod }], {
    x: 0.7, y: 2.2, w: 6.8, h: 2.35, barDir: "col", bar3DShape: "box", v3DRotX: 12, v3DRotY: 18, v3DPerspective: 25, v3DRAngAx: false,
    barGapWidthPct: 60, chartColors: ["6E9F2A"], showValue: true, dataLabelFormatCode: "#,##0", dataLabelFontSize: 11, dataLabelFontBold: true, dataLabelColor: H.dk1, dataLabelFontFace: "+mn-lt",
    catAxisHidden: true, valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, valAxisMinVal: 0, valAxisMaxVal: 1700, showLegend: false,
  });
  T(s, [{ text: "● ", options: { color: "D9481F" } }, { text: "World price, USD per tonne" }], { x: 0.85, y: 4.55, w: 4, h: 0.28, fontSize: 12.5, bold: true });
  s.addChart(pres.charts.LINE, [{ name: "World price", labels: seasons, values: [2628, 4185, 4470, 7710, 8860, 5465] }], {
    x: 0.7, y: 4.75, w: 6.8, h: 1.95, chartColors: ["D9481F"], lineSize: 3.5, lineDataSymbol: "circle", lineDataSymbolSize: 10, lineSmooth: true,
    showValue: true, dataLabelPosition: "t", dataLabelFormatCode: "\"$\"#,##0", dataLabelFontSize: 11, dataLabelFontBold: true, dataLabelColor: "A1330F", dataLabelFontFace: "+mn-lt",
    catAxisLabelColor: SOFT.muted, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", catAxisLineShow: false,
    valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 11000, valGridLine: { color: "ECEDE4", size: 0.5 }, catGridLine: { style: "none" }, showLegend: false,
  });
  const q1 = [["2022/23", "−55%", "+72%", "The harvest halves, the price jumps.", "A1330F"], ["2023/24", "+28%", "+15%", "World output fell again and stocks were low.", "8A5A00"], ["2024/25", "+62%", "−38%", "Rain returns: more oil, lower price.", H.accent1]];
  rule(s, 8.1, 1.85, 4.65, H.dk1, 1.25);
  T(s, "PRODUCTION", { x: 9.55, y: 1.95, w: 1.5, h: 0.25, fontSize: 9.5, bold: true, color: SOFT.muted, charSpacing: 2 });
  T(s, "PRICE", { x: 11.2, y: 1.95, w: 1.5, h: 0.25, fontSize: 9.5, bold: true, color: SOFT.muted, charSpacing: 2 });
  q1.forEach((q, i) => {
    const yy = 2.3 + i * 1.5;
    T(s, q[0], { x: 8.1, y: yy + 0.08, w: 1.4, h: 0.45, fontSize: 19, fontFace: "Cambria", italic: true, color: C.text1 });
    T(s, q[1], { x: 9.55, y: yy, w: 1.6, h: 0.65, fontSize: 30, bold: true, color: SOFT.muted });
    T(s, q[2], { x: 11.2, y: yy, w: 1.6, h: 0.65, fontSize: 30, bold: true, color: q[4] });
    T(s, q[3], { x: 9.55, y: yy + 0.68, w: 3.2, h: 0.5, fontSize: 12, color: SOFT.muted });
    rule(s, 8.1, yy + 1.32, 4.65);
  });
  T(s, "Sources: IOC; Olive Oil Times; IMF via FRED (POLVOILUSDM); IOC Dec 2023.", { x: 8.1, y: 6.72, w: 4.7, h: 0.25, fontSize: 9.5, color: SOFT.muted });
  s.addNotes(notes[3]);

  // ===== 5–6. Q2 (Morph pair) =====
  const SD = { x: 1.3, y: 2.3, w: 6.0, h: 3.85 };
  const split = (t, k) => { const i = t.indexOf(k); return i < 0 ? [t, ""] : [t.slice(0, i).trim(), t.slice(i).trim()]; };
  const [q2a, q2b] = split(notes[4], "The equilibrium");
  const steps2 = [["Fewer olives", "Less oil at every price, so supply shifts left: S₁ → S₂."], ["Demand stays put", "Tastes, incomes and the number of buyers barely changed."], ["E₁ → E₂", "Price up, quantity down. A demand rise would push both up, so this was a supply shock."]];
  for (const after of [false, true]) {
    s = pres.addSlide({ masterName: "Content", sectionTitle: "Analysis" });
    s.addText("QUESTION 2 · DEMAND OR SUPPLY", { placeholder: "kicker" });
    s.addText([{ text: "The drought moved " }, accentRun("supply", H.accent2), { text: ", not demand" }], { placeholder: "title" });
    sdDiagram(s, SD, after
      ? { dx: -0.2, ghost: 0, ghostLabel: "S₁", sLabel: "S₂", pLabel: "P₂", qLabel: "Q₂", eLabel: "E₂", arrow: true }
      : { dx: 0, sLabel: "S₁", pLabel: "P₁", qLabel: "Q₁", eLabel: "E₁" });
    rule(s, 8.4, 1.85, 4.35, H.dk1, 1.25);
    steps2.forEach((c, i) => {
      const yy = 2.0 + i * 1.55, on = after || i < 2;
      num(s, "0" + (i + 1), 8.4, yy, on ? C.accent2 : "C9CCBC", 30);
      T(s, [{ text: c[0], options: { bold: true, fontSize: 18, breakLine: true } }, { text: c[1], options: { fontSize: 13, color: SOFT.muted } }], { x: 9.25, y: yy + 0.05, w: 3.5, h: 1.25, color: on ? C.text1 : "B5B9A6", objectName: "!!step" + i });
      rule(s, 8.4, yy + 1.4, 4.35);
    });
    s.addNotes(after ? (q2b || "(Supply shifts left.)") : q2a);
  }

  // ===== 7. Q3 (3D gauge) =====
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Analysis" });
  s.addText("QUESTION 3 · ELASTICITY", { placeholder: "kicker" });
  s.addText([{ text: "Buyers barely cut back, so the price had to " }, accentRun("rise a lot", H.accent2)], { placeholder: "title" });
  T(s, "Price elasticity of demand · midpoint method · world market, 2021/22 → 2022/23", { x: 0.6, y: 1.75, w: 7, h: 0.3, fontSize: 12.5, bold: true, color: SOFT.muted });
  s.addImage({ data: GAUGE, x: 0.75, y: 2.0, w: 5.9, h: 4.02, objectName: "!!gauge", altText: "3D gauge: elasticity 0.30, in the inelastic zone below 1" });
  T(s, "INELASTIC", { x: 0.9, y: 2.55, w: 1.6, h: 0.3, fontSize: 11, bold: true, color: "A1330F", charSpacing: 2 });
  T(s, "ELASTIC", { x: 5.2, y: 2.55, w: 1.4, h: 0.3, fontSize: 11, bold: true, color: SOFT.muted, charSpacing: 2, align: "right" });
  T(s, "0.30", { x: 2.0, y: 5.6, w: 3.4, h: 1.05, fontSize: 64, bold: true, align: "center", color: C.text1, objectName: "!!bigstat" });
  T(s, "less than 1 → inelastic", { x: 2.0, y: 6.62, w: 3.4, h: 0.3, fontSize: 13, align: "center", color: SOFT.muted });
  // fraction
  T(s, "%ΔQ", { x: 7.6, y: 1.9, w: 1.2, h: 0.4, fontSize: 14, bold: true, color: SOFT.muted });
  T(s, "−16.1%", { x: 8.8, y: 1.75, w: 2.3, h: 0.7, fontSize: 36, bold: true, color: C.accent4 });
  T(s, "3,329 → 2,834 thousand t consumed", { x: 11.0, y: 1.85, w: 1.8, h: 0.6, fontSize: 10.5, color: SOFT.muted });
  rule(s, 7.6, 2.6, 5.15, H.dk1, 2);
  T(s, "%ΔP", { x: 7.6, y: 2.85, w: 1.2, h: 0.4, fontSize: 14, bold: true, color: SOFT.muted });
  T(s, "+53.2%", { x: 8.8, y: 2.7, w: 2.3, h: 0.7, fontSize: 36, bold: true, color: C.accent2 });
  T(s, "$4,470 → $7,710 per tonne", { x: 11.0, y: 2.8, w: 1.8, h: 0.6, fontSize: 10.5, color: SOFT.muted });
  T(s, "WHY BUYERS BARELY REACT", { x: 7.6, y: 3.8, w: 5, h: 0.3, fontSize: 11, bold: true, color: C.accent1, charSpacing: 2 });
  const why = [["Few substitutes", "Other oils do not taste the same."], ["Bought every week", "A basic kitchen product."], ["Small share of spending", "A rise hardly dents the budget."], ["Habits take time", "People keep cooking the same way."]];
  why.forEach((w, i) => {
    const xx = 7.6 + (i % 2) * 2.65, yy = 4.2 + Math.floor(i / 2) * 1.2;
    rule(s, xx, yy, 2.45);
    T(s, [{ text: w[0], options: { bold: true, fontSize: 14, breakLine: true } }, { text: w[1], options: { fontSize: 11.5, color: SOFT.muted } }], { x: xx, y: yy + 0.12, w: 2.45, h: 0.95 });
  });
  T(s, "World consumption: IOC, Dec 2023. Price: IMF via FRED. Supply is inelastic too in the short run.", { x: 7.6, y: 6.72, w: 5.2, h: 0.25, fontSize: 9.5, color: SOFT.muted });
  s.addNotes(notes[5]);

  // ===== 8–9. Q4 (Morph pair) =====
  const [q4a, q4b] = split(notes[6], "The world price");
  for (const after of [false, true]) {
    s = pres.addSlide({ masterName: "Content", sectionTitle: "Analysis" });
    s.addText("QUESTION 4 · THE FALL IN 2024/25", { placeholder: "kicker" });
    s.addText([{ text: "The rain came back, supply moved " }, accentRun("right"), { text: ", prices fell" }], { placeholder: "title" });
    sdDiagram(s, SD, after
      ? { dx: 0, ghost: -0.2, ghostLabel: "S 23/24", sLabel: "S 24/25", pLabel: "P₂", qLabel: "Q₂", eLabel: "E₂", arrow: true }
      : { dx: -0.2, sLabel: "S 23/24", pLabel: "P₁", qLabel: "Q₁", eLabel: "E₁" });
    rule(s, 8.4, 1.85, 4.35, H.dk1, 1.25);
    if (!after) {
      T(s, "2024/25 · RAIN RETURNS", { x: 8.4, y: 2.05, w: 4.3, h: 0.3, fontSize: 11, bold: true, color: C.accent4, charSpacing: 2 });
      T(s, "+62%", { x: 8.4, y: 2.4, w: 4.3, h: 1.5, fontSize: 96, bold: true, color: C.accent1, objectName: "!!bigstat" });
      T(s, "Spain’s production: 852.6 → 1,380 thousand tonnes.", { x: 8.4, y: 3.95, w: 4.2, h: 0.6, fontSize: 15 });
      T(s, "More oil at every price. What happens to the price?", { x: 8.4, y: 4.7, w: 4.2, h: 0.6, fontSize: 13, italic: true, color: SOFT.muted });
    } else {
      const tr = [["", "Before", "After", "Change"], ["Production, Spain (k t)", "852.6", "1,380", "▲ +62%"], ["World price (USD/t)", "8,860", "5,465", "▼ −38%"], ["Farm price, EV (€/kg)", "8.99", "3.93", "▼ −56%"]];
      s.addTable(tr.map((r, i) => r.map((c, j) => ({ text: c, options: {
        bold: i === 0 || j === 3, fontSize: i === 0 ? 10.5 : 13, color: i === 0 ? SOFT.muted : j === 3 ? (i === 1 ? H.accent1 : "A1330F") : H.dk1,
        align: j === 0 ? "left" : "right", border: [{ type: "none" }, { type: "none" }, { type: "solid", pt: 0.75, color: SOFT.line }, { type: "none" }],
      } }))), { x: 8.4, y: 2.0, w: 4.35, colW: [1.85, 0.75, 0.75, 1.0], rowH: 0.6, valign: "middle", margin: [0, 0.04, 0, 0.04] });
      T(s, "Farm price: Jan 2024 vs Feb 2025. Experts expected €3–4/kg, the 2021–22 level.", { x: 8.4, y: 4.55, w: 4.3, h: 0.4, fontSize: 10.5, color: SOFT.muted });
      card(s, 8.4, 5.15, 4.35, 1.45, { fill: SOFT.gold, noShadow: true, r: 0.2 });
      T(s, [{ text: "But in supermarkets, prices came down " }, { text: "much more slowly.", options: { bold: true } }], { x: 8.65, y: 5.3, w: 3.9, h: 1.15, fontSize: 17, color: "5C3D00", valign: "middle" });
    }
    s.addNotes(after ? (q4b || notes[6]) : q4a);
  }

  // ===== 10. Q5 =====
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Analysis" });
  s.addText("QUESTION 5 · SHOP PRICES", { placeholder: "kicker" });
  s.addText([{ text: "Farm prices " }, accentRun("halved"), { text: "; shop prices barely moved" }], { placeholder: "title" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 1.8, w: 4.6, h: 5.0, rectRadius: 0.22, fill: { color: H.dk2 }, line: { type: "none" }, objectName: "!!panel" });
  s.addImage({ data: DROP, x: 2.75, y: 3.05, w: 2.7, h: 3.04, objectName: "!!drop", altText: "3D drop of olive oil" });
  T(s, "AT THE FARM", { x: 0.95, y: 2.05, w: 3, h: 0.3, fontSize: 11, bold: true, color: C.accent5, charSpacing: 2 });
  T(s, "−56%", { x: 0.95, y: 2.35, w: 3.5, h: 1.05, fontSize: 64, bold: true, color: "FFFFFF" });
  T(s, "€8.99 → €3.93 per kg, extra virgin, Jan 2024 → Feb 2025", { x: 0.95, y: 3.4, w: 2.2, h: 0.95, fontSize: 11.5, color: "C9D6AE" });
  rule(s, 0.95, 4.65, 1.9, "4A6326");
  T(s, "IN SUPERMARKETS", { x: 0.95, y: 4.85, w: 3, h: 0.3, fontSize: 11, bold: true, color: "F7A68C", charSpacing: 2 });
  T(s, "−€0.20", { x: 0.95, y: 5.15, w: 2.6, h: 0.8, fontSize: 40, bold: true, color: "FFFFFF" });
  T(s, "per litre, Feb 2025", { x: 0.95, y: 5.95, w: 2.2, h: 0.3, fontSize: 11.5, color: "C9D6AE" });
  T(s, "FIVE POSSIBLE REASONS", { x: 5.65, y: 1.85, w: 4, h: 0.3, fontSize: 11, bold: true, color: C.accent1, charSpacing: 2 });
  const rs = [["Stocks", "bought when prices were high"], ["Contracts", "fixed for several months"], ["Other costs", "bottling, transport, wages"], ["Market power", "a few big bottlers and chains (oligopoly)"], ["Menu costs", "new prices and labels cost time and money"]];
  rs.forEach((r, i) => {
    const yy = 2.25 + i * 0.9;
    rule(s, 5.65, yy, 4.0);
    num(s, "0" + (i + 1), 5.65, yy + 0.1, C.accent1, 22);
    T(s, [{ text: r[0], options: { bold: true, fontSize: 15, breakLine: true } }, { text: r[1], options: { fontSize: 12, color: SOFT.muted } }], { x: 6.4, y: yy + 0.12, w: 3.3, h: 0.72 });
  });
  // VAT timeline
  T(s, "WHAT THE GOVERNMENT DID", { x: 10.1, y: 1.85, w: 2.7, h: 0.3, fontSize: 11, bold: true, color: "8A5A00", charSpacing: 2 });
  T(s, "VAT on olive oil, 2024", { x: 10.1, y: 2.2, w: 2.7, h: 0.3, fontSize: 12.5, color: SOFT.muted });
  [["0%", "July – September", H.accent3], ["2%", "October – December", "F7D27A"]].forEach(([v, d, c], i) => {
    const yy = 2.75 + i * 1.75;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 10.1, y: yy, w: 0.18, h: 1.45, rectRadius: 0.09, fill: { color: c }, line: { type: "none" } });
    T(s, v, { x: 10.5, y: yy, w: 2.2, h: 0.95, fontSize: 54, bold: true, color: "8A5A00" });
    T(s, d, { x: 10.5, y: yy + 0.95, w: 2.3, h: 0.3, fontSize: 12.5, color: SOFT.muted });
  });
  T(s, "Sources: Olive Oil Times (Feb 2025); Government of Spain, Council of Ministers (25 June 2024). Reasons: our analysis.", { x: 5.65, y: 6.72, w: 7.1, h: 0.25, fontSize: 9.5, color: SOFT.muted });
  s.addNotes(notes[7]);

  // ===== 11. Conclusion (dark) =====
  pres.addSection({ title: "Close" });
  s = pres.addSlide({ masterName: "Dark", sectionTitle: "Close" });
  s.addText("CONCLUSION", { placeholder: "kicker" });
  s.addText([{ text: "A supply shock, made bigger by " }, accentRun("inelastic demand", H.accent5)], { placeholder: "title" });
  s.addImage({ data: HERO, x: 10.2, y: 0.1, w: 3.0, h: 2.25, objectName: "!!olive", altText: "3D olive branch" });
  const rowsC = [
    { tag: "2022–2024 · THE SPIKE", color: "F7A68C", items: [["Drought", "Production −55%"], ["Supply shifts left", "Less oil at every price"], ["Inelastic demand", "Ed ≈ 0.30"], ["Price nearly doubles", "$4,470 → $8,860 / t"]] },
    { tag: "2024/25 · THE WAY BACK", color: H.accent5, items: [["Rain returns", "Production +62%"], ["Supply shifts right", "More oil at every price"], ["Farm price −56%", "€8.99 → €3.93 / kg"], ["Shops lag behind", "Stocks, contracts, power"]] },
  ];
  rowsC.forEach((row, r) => {
    const yy = 2.55 + r * 2.0;
    T(s, row.tag, { x: 0.7, y: yy, w: 5, h: 0.3, fontSize: 12, bold: true, color: row.color, charSpacing: 3 });
    rule(s, 0.7, yy + 0.42, 11.9, "4A6326");
    row.items.forEach((it, i) => {
      const xx = 0.7 + i * 3.0;
      s.addShape(pres.shapes.OVAL, { x: xx, y: yy + 0.32, w: 0.2, h: 0.2, fill: { color: row.color }, line: { type: "none" } });
      T(s, [{ text: it[0], options: { bold: true, fontSize: 18, color: "FFFFFF", breakLine: true } }, { text: it[1], options: { fontSize: 12.5, color: "C9D6AE" } }], { x: xx, y: yy + 0.7, w: 2.7, h: 0.95 });
    });
  });
  T(s, "Thank you · questions welcome", { x: 0.7, y: 6.75, w: 6, h: 0.35, fontSize: 15, bold: true, color: C.accent5 });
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
  rule(s, 0.6, 1.85, 12.15, H.dk1, 1.25);
  refs.forEach((r, i) => {
    const yy = 1.98 + i * 0.8;
    num(s, String(i + 1).padStart(2, "0"), 0.6, yy, C.accent1, 20);
    T(s, [{ text: r[0], options: { fontSize: 14, breakLine: true } }, { text: r[1], options: { fontSize: 11, color: SOFT.muted } }], { x: 1.35, y: yy + 0.05, w: 9.5, h: 0.62 });
    if (r[2]) T(s, "ADDED BY OUR TEAM", { x: 10.85, y: yy + 0.12, w: 1.9, h: 0.3, fontSize: 9.5, bold: true, color: "8A5A00", charSpacing: 2, align: "right" });
    rule(s, 0.6, yy + 0.74, 12.15);
  });
  s.addNotes("(No need to present this slide. Keep it on screen during questions.)");

  // ===== 13. Backup =====
  pres.addSection({ title: "Backup" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Backup" });
  s.addText("BACKUP · ONLY IF SOMEONE ASKS", { placeholder: "kicker" });
  s.addText([{ text: "Who " }, accentRun("gained", H.accent1), { text: " and who " }, accentRun("lost?", H.accent2)], { placeholder: "title" });
  s.addImage({ data: DROP, x: 11.25, y: 0.2, w: 1.6, h: 1.8, objectName: "!!drop", altText: "" });
  const bk = [
    ["▼ LOST", "A1330F", "Consumers", "Paid about 72% more and bought less, so consumer surplus fell. Some may switch to sunflower oil.", "+72%", "price paid, 2022/23"],
    ["▼ LOST", "A1330F", "Spanish farmers, 2022/23", "Revenue (production × world price) fell: output fell 55%, more than the price rose.", "$6.7bn → $5.1bn", "revenue, −23%"],
    ["▲ GAINED", H.accent1, "Sellers with oil to sell", "Farmers with normal harvests and firms with stocks sold at record prices.", "$14.9bn → $21.8bn", "world spending, +47%"],
  ];
  bk.forEach((b, i) => {
    const xx = 0.6 + i * 4.12;
    rule(s, xx, 1.9, 3.85, b[1], 3);
    T(s, b[0], { x: xx, y: 2.05, w: 3, h: 0.3, fontSize: 11, bold: true, color: b[1], charSpacing: 2 });
    T(s, b[2], { x: xx, y: 2.45, w: 3.85, h: 0.45, fontSize: 20, bold: true });
    T(s, b[3], { x: xx, y: 3.0, w: 3.7, h: 1.3, fontSize: 13, color: SOFT.muted });
    T(s, b[4], { x: xx, y: 4.55, w: 3.85, h: 0.75, fontSize: i ? 30 : 40, bold: true, color: b[1] });
    T(s, b[5], { x: xx, y: 5.3, w: 3.85, h: 0.3, fontSize: 12, color: SOFT.muted });
  });
  card(s, 0.6, 6.0, 12.15, 0.7, { fill: H.dk2, noShadow: true, r: 0.15 });
  T(s, "With inelastic demand, a fall in supply raises total spending (P × Q). Revenue figures are our estimates: tonnes × world price.", { x: 0.85, y: 6.0, w: 11.7, h: 0.7, fontSize: 13.5, bold: true, color: "FFFFFF", valign: "middle" });
  s.addNotes("(Backup slide: show it only if someone asks who gained or lost.)");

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
    const dur = [6, 9].includes(num) ? 1800 : 1200;
    let x = await zip.file(n).async("string");
    if (x.includes("<p:transition")) continue;
    const tr = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159"><p:transition xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="slow" p14:dur="${dur}"><p159:morph option="byObject"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>`;
    x = x.replace("</p:clrMapOvr>", "</p:clrMapOvr>" + tr);
    zip.file(n, x);
  }
  fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

build().catch(e => { console.error(e); process.exit(1); });
