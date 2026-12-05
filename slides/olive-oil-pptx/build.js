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

function defineLayouts() {
  const ph = (name, type, o) => ({ placeholder: { options: Object.assign({ name, type, margin: 0, color: C.background1, valign: "top", align: "left" }, o), text: "" } });
  const num = { x: 12.3, y: 7.0, w: 0.6, h: 0.3, fontSize: 10, color: "FFFFFF", align: "right" };
  pres.defineSlideMaster({ title: "Cover", background: { color: H.dk2 }, objects: [
    ph("kicker", "body", { x: 0.75, y: 0.7, w: 6, h: 0.3, fontSize: 12, bold: true, charSpacing: 4, color: C.accent3 }),
    ph("title", "title", { x: 0.75, y: 1.2, w: 6.4, h: 3.2, fontSize: 60, bold: true }),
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
  const GREEN = "1E3311", BLUE = "123E8C", TERRA = "D94A22", GOLD = "F2B705";
  const split = (t, k) => { const i = t.indexOf(k); return i < 0 ? [t, ""] : [t.slice(0, i).trim(), t.slice(i).trim()]; };
  const big = (s, t, o) => T(s, t, Object.assign({ bold: true, color: WHITE, fontFace: "Calibri" }, o));

  // ===== 1. Cover (full bleed) =====
  pres.addSection({ title: "Opening" });
  let s = pres.addSlide({ masterName: "Cover", sectionTitle: "Opening" });
  s.addImage({ data: jpg("m_cover.jpg"), x: 0, y: 0, w: W, h: HH, objectName: "!!scene", altText: "3D olive branch with olives and drops of olive oil" });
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
  s.addImage({ data: jpg("m_olives.jpg"), x: W / 2, y: 0, w: W / 2, h: HH, objectName: "!!scene", altText: "3D pile of green and black olives on a gold background" });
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
  const dRight = await edge("m_drought.jpg", "right");
  s = pres.addSlide({ masterName: "Text right", sectionTitle: "Background" });
  s.background = { color: dRight };
  s.addImage({ data: jpg("m_drought.jpg"), x: 0, y: 0, w: W / 2, h: HH, objectName: "!!scene", altText: "3D bars, Spain's olive oil production in thousand tonnes: 1,125; 1,389; 1,492; 666; 853; 1,380 from 2019/20 to 2024/25. 2022/23 and 2023/24 in yellow: drought years" });
  s.addText("BACKGROUND", { placeholder: "kicker" });
  s.addText([{ text: "Two dry years " }, serif("halved", { color: "FFE08A" }), { text: " Spain’s harvest" }], { placeholder: "title" });
  big(s, "−55%", { x: 7.25, y: 3.05, w: 5.5, h: 1.6, fontSize: 110, objectName: "!!stat" });
  T(s, "1,491.5 → 665.8 thousand tonnes, 2021/22 to 2022/23. Yellow bars: the drought years.", { x: 7.25, y: 4.7, w: 5.3, h: 0.7, fontSize: 15, color: WHITE });
  rule(s, 7.25, 5.6, 5.4, "F7B39C");
  T(s, [{ text: "Spain makes more olive oil than any other country. ", options: { bold: true } }, { text: "Olive trees need rain at the right time to give a good crop." }], { x: 7.25, y: 5.75, w: 5.4, h: 0.9, fontSize: 14, color: WHITE });
  T(s, "Production, thousand tonnes · Source: case pack (IOC; Olive Oil Times)", { x: 0.4, y: 7.08, w: 6, h: 0.25, fontSize: 9.5, color: "4A1505" });
  s.addNotes(notes[2]);

  // ===== 4. Q1 =====
  pres.addSection({ title: "Analysis" });
  const cTop = await edge("m_combo.jpg", "top");
  s = pres.addSlide({ masterName: "Text top", sectionTitle: "Analysis" });
  s.background = { color: cTop };
  s.addImage({ data: jpg("m_combo.jpg"), x: 4.6, y: HH - 5.69, w: 8.733, h: 5.69, objectName: "!!scene", altText: "3D chart: green bars show Spain's production; a gold line above shows the world price: $2,628, $4,185, $4,470, $7,710, $8,860, $5,465 per tonne" });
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

  // ===== 5–6. Q2 =====
  const [q2a, q2b] = split(notes[4], "The equilibrium");
  const steps2 = [["Fewer olives", "Less oil at every price: supply shifts left, S₁ → S₂."], ["Demand stays put", "Tastes, incomes and buyers barely changed."], ["E₁ → E₂", "Price up, quantity down. A demand rise would push both up, so this was a supply shock."]];
  for (const after of [false, true]) {
    s = pres.addSlide({ masterName: "Text right", sectionTitle: "Analysis" });
    s.background = { color: TERRA };
    s.addImage({ data: jpg(after ? "m_sd2b.jpg" : "m_sd2a.jpg"), x: 0, y: 0, w: 6.95, h: HH, sizing: { type: "cover", w: 6.95, h: HH }, objectName: "!!scene", altText: after ? "3D supply and demand: supply shifts left from S1 to S2; equilibrium moves from E1 to E2, price up, quantity down" : "3D supply and demand diagram at the first equilibrium E1" });
    s.addText("QUESTION 2 · DEMAND OR SUPPLY", { placeholder: "kicker" });
    s.addText([{ text: "The drought moved " }, serif("supply", { color: "FFE08A" }), { text: ", not demand" }], { placeholder: "title" });
    steps2.forEach((c, i) => {
      const yy = 3.15 + i * 1.3, on = after || i < 2;
      T(s, String(i + 1).padStart(2, "0"), { x: 8.0, y: yy, w: 0.7, h: 0.5, fontSize: 24, fontFace: "Cambria", italic: true, color: on ? "FFE08A" : "F0A38C" });
      T(s, [{ text: c[0], options: { bold: true, fontSize: 19, breakLine: true } }, { text: c[1], options: { fontSize: 13.5 } }], { x: 8.75, y: yy + 0.02, w: 4.1, h: 1.15, color: on ? WHITE : "F0A38C", objectName: "!!step" + i });
    });
    s.addNotes(after ? q2b : q2a);
  }

  // ===== 7. Q3 =====
  s = pres.addSlide({ masterName: "Text left", sectionTitle: "Analysis" });
  s.background = { color: GREEN };
  s.addImage({ data: jpg("m_gauge.jpg"), x: W / 2, y: 0, w: W / 2, h: HH, objectName: "!!scene", altText: "3D gauge: price elasticity of demand 0.30, in the inelastic zone below 1" });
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

  // ===== 8–9. Q4 =====
  const [q4a, q4b] = split(notes[6], "The world price");
  for (const after of [false, true]) {
    s = pres.addSlide({ masterName: "Text left", sectionTitle: "Analysis" });
    s.background = { color: BLUE };
    s.addImage({ data: jpg(after ? "m_sd4b.jpg" : "m_sd4a.jpg"), x: 6.55, y: 0, w: W - 6.55, h: HH, sizing: { type: "cover", w: W - 6.55, h: HH }, objectName: "!!scene", altText: after ? "3D supply and demand: supply shifts right from 2023/24 to 2024/25; price falls, quantity rises" : "3D supply and demand in 2023/24, before the rain returned" });
    s.addText("QUESTION 4 · THE FALL IN 2024/25", { placeholder: "kicker" });
    s.addText([{ text: "Rain came back, supply moved " }, serif("right", { color: "9CC2FF" })], { placeholder: "title" });
    if (!after) {
      big(s, "+62%", { x: 0.75, y: 3.05, w: 5, h: 1.5, fontSize: 100, objectName: "!!stat" });
      T(s, "Spain’s production in 2024/25: 852.6 → 1,380 thousand tonnes. More oil at every price.", { x: 0.75, y: 4.65, w: 4.9, h: 0.9, fontSize: 16, color: "D6E4FF" });
    } else {
      [["Production", "852.6 → 1,380 k t", "+62%", "B8E07A"], ["World price", "$8,860 → $5,465 / t", "−38%", "FFB49A"], ["Farm price, extra virgin", "€8.99 → €3.93 / kg", "−56%", "FFB49A"]].forEach((r, i) => {
        const yy = 3.05 + i * 0.95;
        rule(s, 0.75, yy, 5.0, "35589F");
        T(s, [{ text: r[0], options: { bold: true, breakLine: true, color: WHITE } }, { text: r[1] }], { x: 0.75, y: yy + 0.12, w: 3.2, h: 0.75, fontSize: 13.5, color: "D6E4FF" });
        big(s, r[2], { x: 3.9, y: yy + 0.1, w: 1.85, h: 0.7, fontSize: 32, color: r[3], align: "right" });
      });
      T(s, [{ text: "But in supermarkets, prices came down " }, { text: "much more slowly.", options: { bold: true, color: GOLD } }], { x: 0.75, y: 6.0, w: 5.0, h: 0.8, fontSize: 17, color: WHITE });
    }
    s.addNotes(after ? q4b : q4a);
  }

  // ===== 10. Q5 =====
  const fRight = await edge("m_farm.jpg", "right");
  s = pres.addSlide({ masterName: "Text right", sectionTitle: "Analysis" });
  s.background = { color: GREEN };
  s.addImage({ data: jpg("m_farm.jpg"), x: 0, y: 0, w: W / 2, h: HH, objectName: "!!scene", altText: "3D bars: farm price of extra virgin olive oil €8.99 per kg in January 2024 and €3.93 in February 2025, down 56%" });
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

  // ===== 11. Conclusion =====
  pres.addSection({ title: "Close" });
  s = pres.addSlide({ masterName: "Text right", sectionTitle: "Close" });
  s.addImage({ data: jpg("m_finale.jpg"), x: 0, y: 0, w: W, h: HH, objectName: "!!scene", altText: "3D olive branch and drops of oil" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.85, y: 0.35, w: 6.2, h: 6.85, rectRadius: 0.3, fill: { color: "13220A", transparency: 18 }, line: { type: "none" } });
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

  // ===== 12. References =====
  s = pres.addSlide({ masterName: "Text top", sectionTitle: "Close" });
  s.background = { color: GREEN };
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

  // ===== 13. Backup =====
  pres.addSection({ title: "Backup" });
  s = pres.addSlide({ masterName: "Text top", sectionTitle: "Backup" });
  s.background = { color: GREEN };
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
  await addTransitions(OUT);
  console.log("wrote", OUT);
}

async function addTransitions(file) {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  for (const n of Object.keys(zip.files).filter(n => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
    const num = +n.match(/(\d+)/)[1], dur = [6, 9].includes(num) ? 1600 : 1100;
    let x = await zip.file(n).async("string");
    if (x.includes("<p:transition")) continue;
    x = x.replace("</p:clrMapOvr>", `</p:clrMapOvr><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159"><p:transition xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="slow" p14:dur="${dur}"><p159:morph option="byObject"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>`);
    zip.file(n, x);
  }
  fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}
build().catch(e => { console.error(e); process.exit(1); });
