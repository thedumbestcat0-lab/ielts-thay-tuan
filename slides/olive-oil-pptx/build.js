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
  headFontFace: "Cambria",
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
// ================= Magazine edition: full-bleed 3D renders + saturated colour fields =================
const R3 = __dirname + "/r3d/";
const jpg = (f) => "image/jpeg;base64," + fs.readFileSync(R3 + f).toString("base64");
async function edge(f, side) { // average colour of a 12px strip on one edge, so the colour field continues the render
  const im = sharp(R3 + f), m = await im.metadata(), s = 12;
  const r = { left: { left: 0, top: 0, width: s, height: m.height }, right: { left: m.width - s, top: 0, width: s, height: m.height }, top: { left: 0, top: 0, width: m.width, height: s } }[side];
  const st = await sharp(R3 + f).extract(r).stats();
  return st.channels.slice(0, 3).map(c => Math.round(c.mean).toString(16).padStart(2, "0")).join("").toUpperCase();
}
const WHITE = "FFFFFF", SOFTW = "E9F0DA";
const rule = (slide, x, y, w, color, wt = 1) => slide.addShape(pres.shapes.LINE, { x, y, w, h: 0, line: { color, width: wt } });
const serif = (t, o = {}) => ({ text: t, options: Object.assign({ fontFace: "Cambria", italic: true }, o) });

// ---------- native 3D models ----------
const M3 = __dirname + "/m3d/out2/";
const META = JSON.parse(fs.readFileSync(M3 + "meta.json", "utf8"));
function model(slide, key, x, y, w, h, alt) {
  slide.addImage({ path: M3 + key + ".png", x, y, w, h, objectName: "MODEL3D:" + key, altText: alt });
}

function defineLayouts() {
  const ph = (name, type, o) => ({ placeholder: { options: Object.assign({ name, type, margin: 0, color: C.background1, valign: "top", align: "left" }, o), text: "" } });
  const num = { x: 12.3, y: 7.0, w: 0.6, h: 0.3, fontSize: 10, color: "FFFFFF", align: "right" };
  pres.defineSlideMaster({ title: "Cover", background: { color: H.dk2 }, objects: [
    ph("kicker", "body", { x: 0.75, y: 0.7, w: 6, h: 0.3, fontSize: 12, bold: true, charSpacing: 4, color: C.accent3 }),
    ph("title", "title", { x: 0.75, y: 1.2, w: 6.2, h: 3.2, fontSize: 60, bold: true }),
  ] });
  pres.defineSlideMaster({ title: "Text left", background: { color: H.dk2 }, slideNumber: { x: 0.75, y: 7.0, w: 0.6, h: 0.3, fontSize: 10, color: "FFFFFF" }, objects: [
    ph("kicker", "body", { x: 0.75, y: 0.65, w: 5.4, h: 0.3, fontSize: 12, bold: true, charSpacing: 4, color: C.accent3 }),
    ph("title", "title", { x: 0.75, y: 1.05, w: 5.4, h: 1.9, fontSize: 38, bold: true }),
  ] });
  pres.defineSlideMaster({ title: "Text right", background: { color: H.dk2 }, slideNumber: num, objects: [
    ph("kicker", "body", { x: 7.25, y: 0.65, w: 5.4, h: 0.3, fontSize: 12, bold: true, charSpacing: 4, color: C.accent3 }),
    ph("title", "title", { x: 7.25, y: 1.05, w: 5.4, h: 1.9, fontSize: 38, bold: true }),
  ] });
  pres.defineSlideMaster({ title: "Text top", background: { color: H.dk2 }, slideNumber: num, objects: [
    ph("kicker", "body", { x: 0.75, y: 0.55, w: 9, h: 0.3, fontSize: 12, bold: true, charSpacing: 4, color: C.accent3 }),
    ph("title", "title", { x: 0.75, y: 0.9, w: 11.8, h: 0.95, fontSize: 38, bold: true }),
  ] });
}

async function build() {
  defineLayouts();
  const notes = NOTES;
  const GREEN = "1E3311", BLUE = "123E8C", TERRA = "D94A22", GOLD = "F2B705", SKY = "4FB3E0";
  const big = (s, t, o) => T(s, t, Object.assign({ bold: true, color: WHITE, fontFace: "Calibri" }, o));
  const panel = (s, x, y, w, h, color) => s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color }, line: { type: "none" }, objectName: "!!panel" });

  // ===== 1. Cover =====
  pres.addSection({ title: "Opening" });
  let s = pres.addSlide({ masterName: "Cover", sectionTitle: "Opening" });
  s.background = { color: GREEN };
  panel(s, 7.6, 0, W - 7.6, HH, TERRA);
  model(s, "branch", 5.2, 0.4, 8.1, 6.7, "3D olive branch with olives and drops of olive oil, gently swaying");
  s.addText("BA117IU · INTRODUCTION TO MICROECONOMICS", { placeholder: "kicker" });
  s.addText([{ text: "Why did the price of " }, serif("olive oil", { color: C.accent3 }), { text: " jump?" }], { placeholder: "title" });
  big(s, "+98%", { x: 0.75, y: 4.75, w: 3.0, h: 1.1, fontSize: 72, color: C.accent3, objectName: "!!stat" });
  T(s, [{ text: "World price of olive oil", options: { bold: true, breakLine: true } }, { text: "$4,470 → $8,860 per tonne, 2021/22 → 2023/24" }], { x: 3.85, y: 4.98, w: 2.6, h: 0.8, fontSize: 13, color: SOFTW });
  rule(s, 0.75, 6.35, 5.8, "6B8A3A");
  T(s, "TEAM 02   ·   CASE 9   ·   SPAIN 2019–2025", { x: 0.75, y: 6.5, w: 7, h: 0.3, fontSize: 12, bold: true, color: WHITE, charSpacing: 4 });
  s.addNotes(notes[0]);

  // ===== 2. Members =====
  s = pres.addSlide({ masterName: "Text left", sectionTitle: "Opening" });
  s.background = { color: GREEN };
  panel(s, W / 2, 0, W / 2, HH, GOLD);
  model(s, "olives", 6.9, 0.3, 6.2, 6.9, "3D pile of green and black olives, slowly turning");
  s.addText("TEAM 02 · CASE 9", { placeholder: "kicker" });
  s.addText([{ text: "Five of us, " }, serif("one case", { color: C.accent3 })], { placeholder: "title" });
  const mem = [["Hồ Thiên Tuấn", "BAEMIU26103"], ["Trần Diệp Khang", "BAMKIU26063"], ["Trần Mỹ Vân", "BABAMQ26020"], ["Mai Diệu Chi", "BABASY26006"], ["Phạm Băng Tâm", "BABASY26015"]];
  mem.forEach(([n, id], i) => {
    const yy = 2.55 + i * 0.84;
    T(s, String(i + 1).padStart(2, "0"), { x: 0.75, y: yy, w: 0.7, h: 0.6, fontSize: 24, fontFace: "Cambria", italic: true, color: C.accent3, valign: "middle" });
    T(s, n, { x: 1.5, y: yy, w: 3.2, h: 0.6, fontSize: 22, bold: true, color: WHITE, valign: "middle" });
    T(s, id, { x: 4.4, y: yy, w: 1.8, h: 0.6, fontSize: 12.5, fontFace: "Consolas", color: "B9C7A0", valign: "middle", align: "right" });
    rule(s, 0.75, yy + 0.72, 5.45, "3A5222");
  });
  s.addNotes("(Not presented: member list.)");

  // ===== 3. Background =====
  pres.addSection({ title: "Background" });
  s = pres.addSlide({ masterName: "Text right", sectionTitle: "Background" });
  s.background = { color: TERRA };
  panel(s, 0, 0, 6.75, HH, SKY);
  model(s, "drought", 0.2, 0.9, 6.3, 6.2, "3D bars growing one by one, Spain's olive oil production in thousand tonnes: 1,125; 1,389; 1,492; 666; 853; 1,380 from 2019/20 to 2024/25. 2022/23 and 2023/24 in yellow: drought years");
  s.addText("BACKGROUND", { placeholder: "kicker" });
  s.addText([{ text: "Two dry years " }, serif("halved", { color: "FFE08A" }), { text: " Spain’s harvest" }], { placeholder: "title" });
  big(s, "−55%", { x: 7.25, y: 3.05, w: 5.5, h: 1.6, fontSize: 110, objectName: "!!stat" });
  T(s, "1,491.5 → 665.8 thousand tonnes, 2021/22 to 2022/23. Yellow bars: the drought years.", { x: 7.25, y: 4.7, w: 5.3, h: 0.7, fontSize: 15, color: WHITE });
  rule(s, 7.25, 5.6, 5.4, "F7B39C");
  T(s, [{ text: "Spain makes more olive oil than any other country. ", options: { bold: true } }, { text: "Olive trees need rain at the right time to give a good crop." }], { x: 7.25, y: 5.75, w: 5.4, h: 0.9, fontSize: 14, color: WHITE });
  T(s, "Production, thousand tonnes · Source: case pack (IOC; Olive Oil Times)", { x: 0.4, y: 7.08, w: 6, h: 0.25, fontSize: 9.5, color: "0B3550" });
  s.addNotes(notes[2]);

  // ===== 4. Q1 =====
  pres.addSection({ title: "Analysis" });
  s = pres.addSlide({ masterName: "Text top", sectionTitle: "Analysis" });
  s.background = { color: GREEN };
  panel(s, 4.55, 1.95, W - 4.55, HH - 1.95, SKY);
  model(s, "combo", 4.5, 1.85, 8.6, 5.5, "3D chart that builds up: green bars show Spain's production; a gold line above shows the world price: $2,628, $4,185, $4,470, $7,710, $8,860, $5,465 per tonne");
  s.addText("QUESTION 1 · PRICE AND QUANTITY", { placeholder: "kicker" });
  s.addText([{ text: "Less oil from Spain, a " }, serif("higher", { color: C.accent3 }), { text: " world price" }], { placeholder: "title" });
  T(s, [{ text: "■ ", options: { color: "6FAE2A" } }, { text: "Spain’s production (thousand t)", options: { breakLine: true } }, { text: "● ", options: { color: GOLD } }, { text: "World price (USD per tonne)" }], { x: 0.75, y: 2.0, w: 3.6, h: 0.65, fontSize: 12, color: SOFTW });
  [["2022/23", "Production −55%", "Price +72%", "FFB49A"], ["2023/24", "Production +28%", "Price +15%", "FFE08A"], ["2024/25", "Production +62%", "Price −38%", "B8E07A"]].forEach((q, i) => {
    const yy = 2.95 + i * 1.35;
    rule(s, 0.75, yy, 3.5, "4A6230");
    T(s, q[0], { x: 0.75, y: yy + 0.1, w: 3.5, h: 0.35, fontSize: 15, fontFace: "Cambria", italic: true, color: C.accent3 });
    big(s, q[2], { x: 0.75, y: yy + 0.42, w: 3.5, h: 0.55, fontSize: 28, color: q[3] });
    T(s, q[1], { x: 0.75, y: yy + 0.95, w: 3.5, h: 0.3, fontSize: 12.5, color: SOFTW });
  });
  T(s, "Sources: IOC; Olive Oil Times; IMF via FRED (POLVOILUSDM).", { x: 0.75, y: 7.05, w: 4, h: 0.25, fontSize: 9.5, color: "9DB07E" });
  s.addNotes(notes[3] + "\n2023/24: world output fell again and stocks were low, so the price still rose.");

  // ===== 5. Q2 =====
  const steps2 = [["Fewer olives", "Less oil at every price: supply shifts left, S₁ → S₂."], ["Demand stays put", "Tastes, incomes and buyers barely changed."], ["E₁ → E₂", "Price up, quantity down. A demand rise would push both up, so this was a supply shock."]];
  s = pres.addSlide({ masterName: "Text right", sectionTitle: "Analysis" });
  s.background = { color: TERRA };
  model(s, "sd2", 0.15, 0.4, 6.8, 6.7, "3D supply and demand diagram, animated: supply shifts left from S1 to S2; equilibrium moves from E1 to E2, price up, quantity down");
  s.addText("QUESTION 2 · DEMAND OR SUPPLY", { placeholder: "kicker" });
  s.addText([{ text: "The drought moved " }, serif("supply", { color: "FFE08A" }), { text: ", not demand" }], { placeholder: "title" });
  steps2.forEach((c, i) => {
    const yy = 3.15 + i * 1.3;
    T(s, String(i + 1).padStart(2, "0"), { x: 8.0, y: yy, w: 0.7, h: 0.5, fontSize: 24, fontFace: "Cambria", italic: true, color: "FFE08A" });
    T(s, [{ text: c[0], options: { bold: true, fontSize: 19, breakLine: true } }, { text: c[1], options: { fontSize: 13.5 } }], { x: 8.75, y: yy + 0.02, w: 4.1, h: 1.15, color: WHITE });
  });
  s.addNotes(notes[4]);

  // ===== 6. Q3 =====
  s = pres.addSlide({ masterName: "Text left", sectionTitle: "Analysis" });
  s.background = { color: GREEN };
  panel(s, 6.65, 0, W - 6.65, HH, GOLD);
  model(s, "gauge", 6.9, 0.8, 6.2, 6.0, "3D gauge, the needle swings down to 0.30: price elasticity of demand in the inelastic zone below 1");
  s.addText("QUESTION 3 · ELASTICITY", { placeholder: "kicker" });
  s.addText([{ text: "Buyers barely cut back, so the price " }, serif("soared", { color: C.accent3 })], { placeholder: "title" });
  big(s, "0.30", { x: 0.75, y: 2.85, w: 3.4, h: 1.4, fontSize: 96, color: C.accent3, objectName: "!!stat" });
  T(s, "Price elasticity of demand (midpoint method): inelastic, less than 1.", { x: 4.05, y: 3.2, w: 2.3, h: 0.95, fontSize: 12.5, color: SOFTW });
  rule(s, 0.75, 4.35, 5.45, "3A5222");
  [["%ΔQ", "−16.1%", "consumption 3,329 → 2,834 thousand t", "9CC2FF"], ["%ΔP", "+53.2%", "price $4,470 → $7,710 per tonne", "FFB49A"]].forEach((r, i) => {
    const yy = 4.45 + i * 0.75;
    T(s, r[0], { x: 0.75, y: yy + 0.1, w: 0.8, h: 0.4, fontSize: 14, bold: true, color: SOFTW });
    big(s, r[1], { x: 1.55, y: yy, w: 1.9, h: 0.6, fontSize: 30, color: r[3] });
    T(s, r[2], { x: 3.5, y: yy + 0.12, w: 2.8, h: 0.4, fontSize: 12, color: SOFTW });
  });
  T(s, [{ text: "Why so little reaction? ", options: { bold: true, color: WHITE } }, { text: "Few substitutes in Mediterranean food, bought every week, a small share of the budget, and cooking habits change slowly." }], { x: 0.75, y: 6.0, w: 5.45, h: 0.85, fontSize: 13, color: SOFTW });
  s.addNotes(notes[5]);

  // ===== 7. Q4 =====
  s = pres.addSlide({ masterName: "Text left", sectionTitle: "Analysis" });
  s.background = { color: BLUE };
  model(s, "sd4", 6.6, 0.4, 6.6, 6.7, "3D supply and demand, animated: supply shifts right from 2023/24 to 2024/25; price falls, quantity rises");
  s.addText("QUESTION 4 · THE FALL IN 2024/25", { placeholder: "kicker" });
  s.addText([{ text: "Rain came back, supply moved " }, serif("right", { color: "9CC2FF" })], { placeholder: "title" });
  [["Production", "852.6 → 1,380 k t", "+62%", "B8E07A"], ["World price", "$8,860 → $5,465 / t", "−38%", "FFB49A"], ["Farm price, extra virgin", "€8.99 → €3.93 / kg", "−56%", "FFB49A"]].forEach((r, i) => {
    const yy = 3.05 + i * 0.95;
    rule(s, 0.75, yy, 5.0, "35589F");
    T(s, [{ text: r[0], options: { bold: true, breakLine: true, color: WHITE } }, { text: r[1] }], { x: 0.75, y: yy + 0.12, w: 3.2, h: 0.75, fontSize: 13.5, color: "D6E4FF" });
    big(s, r[2], { x: 3.9, y: yy + 0.1, w: 1.85, h: 0.7, fontSize: 32, color: r[3], align: "right" });
  });
  T(s, [{ text: "But in supermarkets, prices came down " }, { text: "much more slowly.", options: { bold: true, color: GOLD } }], { x: 0.75, y: 6.0, w: 5.0, h: 0.8, fontSize: 17, color: WHITE });
  s.addNotes(notes[6]);

  // ===== 8. Q5 =====
  s = pres.addSlide({ masterName: "Text right", sectionTitle: "Analysis" });
  s.background = { color: GREEN };
  panel(s, 0, 0, 6.75, HH, SKY);
  model(s, "farm", 0.2, 0.6, 6.3, 6.6, "3D bars: farm price of extra virgin olive oil €8.99 per kg in January 2024 falls to €3.93 in February 2025, down 56%");
  s.addText("QUESTION 5 · SHOP PRICES", { placeholder: "kicker" });
  s.addText([{ text: "Farm prices " }, serif("halved", { color: C.accent3 }), { text: ". Shops barely moved." }], { placeholder: "title" });
  big(s, "−€0.20", { x: 7.25, y: 2.95, w: 3.2, h: 0.95, fontSize: 54, color: "FFB49A", objectName: "!!stat" });
  T(s, "per litre: the cut some supermarket chains made in February 2025", { x: 10.35, y: 3.05, w: 2.5, h: 0.8, fontSize: 12, color: SOFTW });
  rule(s, 7.25, 4.05, 5.6, "3A5222");
  T(s, "WHY SO SLOW", { x: 7.25, y: 4.18, w: 3, h: 0.3, fontSize: 11, bold: true, color: C.accent3, charSpacing: 3 });
  const rs = [["Stocks", "bought at high prices"], ["Contracts", "fixed for months"], ["Other costs", "bottling, transport, wages"], ["Market power", "few big bottlers and chains"], ["Menu costs", "relabelling costs money"]];
  rs.forEach((r, i) => {
    const xx = 7.25 + (i % 2) * 2.85, yy = 4.55 + Math.floor(i / 2) * 0.62;
    T(s, [{ text: `${i + 1}  `, options: { fontFace: "Cambria", italic: true, color: C.accent3 } }, { text: r[0] + " ", options: { bold: true, color: WHITE } }, { text: r[1], options: { color: SOFTW } }], { x: xx, y: yy, w: 2.8, h: 0.55, fontSize: 12.5 });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 7.25, y: 6.35, w: 5.6, h: 0.7, rectRadius: 0.35, fill: { color: GOLD }, line: { type: "none" } });
  T(s, [{ text: "Government: ", options: { bold: true } }, { text: "VAT on olive oil 0% (Jul–Sep 2024), then 2% (Oct–Dec 2024)" }], { x: 7.5, y: 6.35, w: 5.2, h: 0.7, fontSize: 12, color: "2A1E00", valign: "middle" });
  s.addNotes(notes[7]);

  // ===== 9. Conclusion =====
  pres.addSection({ title: "Close" });
  s = pres.addSlide({ masterName: "Text right", sectionTitle: "Close" });
  s.background = { color: GREEN };
  panel(s, 0, 0, 6.75, HH, TERRA);
  model(s, "branch", 0, 0.9, 6.8, 5.6, "3D olive branch and drops of oil, gently swaying");
  s.addText("CONCLUSION", { placeholder: "kicker" });
  s.addText([{ text: "A supply shock, made bigger by " }, serif("inelastic demand", { color: C.accent3 })], { placeholder: "title" });
  [["THE SPIKE · 2022–2024", "FFB49A", "Drought → supply shifts left → inelastic demand (0.30) → price nearly doubles, $4,470 → $8,860."], ["THE WAY BACK · 2024/25", "B8E07A", "Rain → supply shifts right → farm price −56% → shops lag behind: stocks, contracts, costs, market power."]].forEach((r, i) => {
    const yy = 3.25 + i * 1.6;
    rule(s, 7.25, yy, 5.6, "6B8A3A");
    T(s, r[0], { x: 7.25, y: yy + 0.12, w: 5.6, h: 0.3, fontSize: 11.5, bold: true, color: r[1], charSpacing: 3 });
    T(s, r[2], { x: 7.25, y: yy + 0.45, w: 5.6, h: 1.0, fontSize: 16, color: WHITE });
  });
  T(s, "Thank you. Questions welcome.", { x: 7.25, y: 6.45, w: 5.6, h: 0.45, fontSize: 20, fontFace: "Cambria", italic: true, color: C.accent3 });
  s.addNotes(notes[8]);

  // ===== 10. References =====
  s = pres.addSlide({ masterName: "Text top", sectionTitle: "Close" });
  s.background = { color: GREEN };
  model(s, "drop", 11.1, 0.15, 1.9, 1.9, "3D drop of olive oil, slowly turning");
  s.addText("REFERENCES", { placeholder: "kicker" });
  s.addText("Sources", { placeholder: "title" });
  const refs = [
    ["International Olive Council (2022, December). World olive oil balance.", "internationaloliveoil.org", ""],
    ["International Olive Council (2023, December). World olive oil balance.", "internationaloliveoil.org", "added by our team"],
    ["Olive Oil Times (2025, February). Spanish olive oil prices fall as production recovers.", "oliveoiltimes.com", ""],
    ["International Monetary Fund. Global price of olive oil (POLVOILUSDM), via FRED, Federal Reserve Bank of St. Louis.", "fred.stlouisfed.org/series/POLVOILUSDM", ""],
    ["Government of Spain, La Moncloa (2024, June 25). Council of Ministers press conference.", "lamoncloa.gob.es", "added by our team"],
    ["BA117IU Case 9 case pack (2026). Olive oil – Spain, 2019–2025.", "course material", ""],
  ];
  refs.forEach((r, i) => {
    const yy = 2.1 + i * 0.8;
    rule(s, 0.75, yy, 11.85, "3A5222");
    T(s, String(i + 1).padStart(2, "0"), { x: 0.75, y: yy + 0.12, w: 0.7, h: 0.5, fontSize: 20, fontFace: "Cambria", italic: true, color: C.accent3 });
    T(s, [{ text: r[0], options: { color: WHITE, breakLine: true } }, { text: r[1] + (r[2] ? "   ·   " + r[2] : ""), options: { fontSize: 11, color: "9DB07E" } }], { x: 1.5, y: yy + 0.12, w: 11, h: 0.62, fontSize: 14 });
  });
  s.addNotes("(No need to present this slide. Keep it on screen during questions.)");

  // ===== 11. Backup =====
  pres.addSection({ title: "Backup" });
  s = pres.addSlide({ masterName: "Text top", sectionTitle: "Backup" });
  s.background = { color: GREEN };
  model(s, "drop", 11.1, 0.15, 1.9, 1.9, "3D drop of olive oil, slowly turning");
  s.addText("BACKUP · ONLY IF SOMEONE ASKS", { placeholder: "kicker" });
  s.addText([{ text: "Who " }, serif("gained", { color: "B8E07A" }), { text: " and who " }, serif("lost", { color: "FFB49A" }), { text: "?" }], { placeholder: "title" });
  const bk = [
    [TERRA, "▼ LOST", "Consumers", "+72%", "price paid in 2022/23. They bought less, so consumer surplus fell. Some switch to sunflower oil."],
    ["A8381A", "▼ LOST", "Spanish farmers, 2022/23", "$6.7bn → $5.1bn", "revenue (−23%): output fell 55%, more than the price rose."],
    ["3F7A12", "▲ GAINED", "Sellers with oil to sell", "$14.9bn → $21.8bn", "world spending (+47%): normal harvests and stocks sold at record prices."],
  ];
  bk.forEach((b, i) => {
    const xx = 0.75 + i * 4.0;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: xx, y: 2.15, w: 3.8, h: 4.15, rectRadius: 0.25, fill: { color: b[0] }, line: { type: "none" }, shadow: shadow() });
    T(s, b[1], { x: xx + 0.3, y: 2.4, w: 3.2, h: 0.3, fontSize: 11.5, bold: true, color: WHITE, charSpacing: 3 });
    T(s, b[2], { x: xx + 0.3, y: 2.75, w: 3.3, h: 0.5, fontSize: 19, bold: true, color: WHITE });
    big(s, b[3], { x: xx + 0.3, y: 3.5, w: 3.3, h: 0.85, fontSize: i ? 28 : 54 });
    T(s, b[4], { x: xx + 0.3, y: 4.5, w: 3.2, h: 1.5, fontSize: 13.5, color: WHITE });
  });
  T(s, "With inelastic demand, a fall in supply raises total spending (P × Q). Revenue figures are our estimates: tonnes × world price.", { x: 0.75, y: 6.55, w: 11.8, h: 0.4, fontSize: 13, color: SOFTW });
  s.addNotes("(Backup slide: show it only if someone asks who gained or lost.)");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  await post(OUT);
  console.log("wrote", OUT);
}

// ---------- post-processing: transitions, 3D models, auto-play ----------
const AM3D = "http://schemas.microsoft.com/office/drawing/2017/model3d";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const REL3D = "http://schemas.microsoft.com/office/2017/06/relationships/model3d";
const A3A = "http://schemas.microsoft.com/office/drawing/2018/animation/model3d";
const ONE = 1000000, EPM = 36000000;
const LIGHTS = [
  [[100000, 75000, 50000], 9765625, [21959998, 70920001, 16344003]],
  [[40000, 60000, 95000], 12250000, [-37964106, 51130435, 57631972]],
  [[86837, 72700, 100000], 3125000, [-37739122, 58056624, -34769649]],
];
const scrgb = ([r, g, b]) => `<a:scrgbClr r="${r}" g="${g}" b="${b}"/>`;
const esc = (t) => t.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

function model3dXml({ id, name, descr, x, y, cx, cy, glbRId, posterRId, key }) {
  const m = META[key], size = m.bounds.size, center = m.bounds.center;
  const maxE = Math.max(...size);
  const mpu = maxE >= 1 ? { n: ONE, d: Math.round(maxE * ONE) } : { n: Math.round(ONE / maxE), d: ONE };
  const [dx, dy, dz] = center.map(c => Math.round(-c / maxE * EPM));
  const camZ = Math.round(m.cameraZ * EPM);
  const [ax, ay, az] = m.rot.map(d => Math.round(d * 60000));
  const nm = `id="${id}" name="${esc(name)}" descr="${esc(descr)}"`;
  const mdl =
    `<am3d:model3d r:embed="${glbRId}">` +
    `<am3d:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></am3d:spPr>` +
    `<am3d:camera><am3d:pos x="0" y="0" z="${camZ}"/><am3d:up dx="0" dy="${EPM}" dz="0"/><am3d:lookAt x="0" y="0" z="0"/><am3d:perspective fov="2700000"/></am3d:camera>` +
    `<am3d:trans><am3d:meterPerModelUnit n="${mpu.n}" d="${mpu.d}"/><am3d:preTrans dx="${dx}" dy="${dy}" dz="${dz}"/>` +
    `<am3d:scale><am3d:sx n="${ONE}" d="${ONE}"/><am3d:sy n="${ONE}" d="${ONE}"/><am3d:sz n="${ONE}" d="${ONE}"/></am3d:scale>` +
    `<am3d:rot ax="${ax}" ay="${ay}" az="${az}"/><am3d:postTrans dx="0" dy="0" dz="0"/></am3d:trans>` +
    `<am3d:raster rName="Office3DRenderer" rVer="16.0.8326"><am3d:blip r:embed="${posterRId}"/></am3d:raster>` +
    `<am3d:extLst><a:ext uri="{9A65AA19-BECB-4387-8358-8AD5134E1D82}"><a3danim:embedAnim xmlns:a3danim="${A3A}" animId="0"><a3danim:animPr length="${m.length}" count="${m.loop ? "indefinite" : "1"}"/></a3danim:embedAnim></a:ext>` +
    `<a:ext uri="{E9DE012E-A134-456F-84FE-255F9AAD75C6}"><a3danim:posterFrame xmlns:a3danim="${A3A}" animId="0"/></a:ext></am3d:extLst>` +
    `<am3d:objViewport viewportSz="${Math.max(cx, cy)}"/>` +
    `<am3d:ambientLight><am3d:clr>${scrgb([50000, 50000, 50000])}</am3d:clr><am3d:illuminance n="500000" d="${ONE}"/></am3d:ambientLight>` +
    LIGHTS.map(([c, i, p]) => `<am3d:ptLight rad="0"><am3d:clr>${scrgb(c)}</am3d:clr><am3d:intensity n="${i}" d="${ONE}"/><am3d:pos x="${p[0]}" y="${p[1]}" z="${p[2]}"/></am3d:ptLight>`).join("") +
    `</am3d:model3d>`;
  return `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:am3d="${AM3D}" Requires="am3d">` +
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr ${nm}/><p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
    `<p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="${AM3D}">${mdl}</a:graphicData></a:graphic></p:graphicFrame></mc:Choice><mc:Fallback>` +
    `<p:pic><p:nvPicPr><p:cNvPr ${nm}/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="${posterRId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>` +
    `</mc:Fallback></mc:AlternateContent>`;
}

function timingXml(models) {
  let id = 5;
  const pars = models.map(({ spid, key }) => {
    const m = META[key], a = id++, b = id++;
    return `<p:par><p:cTn id="${a}" presetID="100" presetClass="emph" presetSubtype="1"${m.loop ? ' repeatCount="indefinite"' : ""} fill="hold" nodeType="withEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>` +
      `<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="${b}" dur="${m.length}" fill="hold"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>embedded1</p:attrName></p:attrNameLst></p:cBhvr>` +
      `<p:tavLst><p:tav tm="0"><p:val><p:fltVal val="0"/></p:val></p:tav><p:tav tm="100000"><p:val><p:fltVal val="1"/></p:val></p:tav></p:tavLst></p:anim></p:childTnLst></p:cTn></p:par>`;
  }).join("");
  return `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>` +
    `<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>` +
    `<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${pars}</p:childTnLst></p:cTn></p:par>` +
    `</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
}

async function post(file) {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const used = new Set();
  for (const n of Object.keys(zip.files).filter(n => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
    let x = await zip.file(n).async("string");
    const relN = n.replace("slides/", "slides/_rels/") + ".rels";
    let rels = await zip.file(relN).async("string");
    const models = [];
    let k = 0;
    x = x.replace(/<p:pic>(?:(?!<\/p:pic>)[\s\S])*?name="MODEL3D:(\w+)"[\s\S]*?<\/p:pic>/g, (pic, key) => {
      const id = pic.match(/<p:cNvPr id="(\d+)"/)[1];
      const descr = (pic.match(/descr="([^"]*)"/) || [, ""])[1].replace(/&quot;/g, '"').replace(/&lt;/g, "<").replace(/&amp;/g, "&");
      const posterRId = pic.match(/r:embed="(rId\d+)"/)[1];
      const [, ox, oy] = pic.match(/<a:off x="(\d+)" y="(\d+)"\/>/);
      const [, cx, cy] = pic.match(/<a:ext cx="(\d+)" cy="(\d+)"\/>/);
      const glbRId = "rIdM3d" + (++k);
      rels = rels.replace("</Relationships>", `<Relationship Id="${glbRId}" Type="${REL3D}" Target="../media/model3d_${key}.glb"/></Relationships>`);
      used.add(key);
      models.push({ spid: id, key });
      return model3dXml({ id, name: "3D model " + key, descr, x: +ox, y: +oy, cx: +cx, cy: +cy, glbRId, posterRId, key });
    });
    const trans = `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159"><p:transition xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="slow" p14:dur="1100"><p159:morph option="byObject"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>`;
    x = x.replace("</p:clrMapOvr>", "</p:clrMapOvr>" + trans + (models.length ? timingXml(models) : ""));
    zip.file(n, x); zip.file(relN, rels);
  }
  for (const key of used) zip.file(`ppt/media/model3d_${key}.glb`, fs.readFileSync(M3 + key + ".glb"));
  let ct = await zip.file("[Content_Types].xml").async("string");
  if (!ct.includes('Extension="glb"')) ct = ct.replace("<Default ", '<Default Extension="glb" ContentType="model/gltf.binary"/><Default ');
  zip.file("[Content_Types].xml", ct);
  fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}
build().catch(e => { console.error(e); process.exit(1); });
