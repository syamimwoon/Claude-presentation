// Builds ops-catchup-2026-12-21.pptx
// Run: NODE_PATH=<dir with pptxgenjs, react-icons, react, react-dom, sharp> node build-pptx.js
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const Fi = require("react-icons/fi");
const { applyTheme } = require(path.join(__dirname, "../.claude/skills/pptx/scripts/apply_theme.js"));

// ---------- Theme (llaollao brand) ----------
const HEX = {
  ink: "1F2A1A",      // body text
  white: "FFFFFF",
  green: "2B5B14",    // headers
  cream: "F7F8F0",    // light background
  lime: "A9D230",     // accent
  red: "B42318",      // critical
  amber: "B76E00",    // moderate (text-safe amber)
  muted: "5E6B57",    // captions
  redTint: "FBEAE8",
  amberTint: "FDF3E1",
  greenTint: "EEF5DF",
  rowAlt: "F3F6EC",
  line: "D9E2C8",
};
const THEME = {
  name: "llaollao Ops",
  headFontFace: "Arial",
  bodyFontFace: "Calibri",
  colors: {
    dk1: HEX.ink, lt1: HEX.white, dk2: HEX.green, lt2: HEX.cream,
    accent1: HEX.lime, accent2: HEX.green, accent3: HEX.red, accent4: HEX.amber,
    accent5: HEX.muted, accent6: "3A7D1E", hlink: HEX.green, folHlink: HEX.muted,
  },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.title = "Operations Catchup Meeting";
pres.author = "Senior Area Manager";
pres.company = "llaollao Malaysia";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;
const W = 13.333, M = 0.6;

// ---------- Icons ----------
async function icon(Comp, color, px = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(
    React.createElement(Comp, { color: "#" + color, size: px, strokeWidth: 2 })
  );
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

// ---------- Layouts ----------
const FOOTER = "llaollao Malaysia  ·  Operations Catchup  ·  21 Dec 2026";
pres.defineSlideMaster({
  title: "TITLE_DARK",
  background: { color: C.text2 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: M + 0.2, y: 2.3, w: 10, h: 1.6,
        fontFace: THEME.headFontFace, fontSize: 54, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 },
        text: "Title" } },
    { placeholder: { options: { name: "body", type: "body", x: M + 0.2, y: 4.15, w: 10, h: 1.2,
        fontFace: THEME.bodyFontFace, fontSize: 24, color: C.accent1, valign: "top", align: "left", margin: 0 },
        text: "Subtitle" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: C.background1 },
  margin: [0.5, 0.6, 0.8, 0.6],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: M, y: 0.4, w: W - 2 * M, h: 0.85,
        fontFace: THEME.headFontFace, fontSize: 34, bold: true, color: C.text2, valign: "middle", align: "left", margin: 0 },
        text: "Title" } },
    { text: { text: FOOTER, options: { x: M, y: 6.95, w: 8, h: 0.3, fontFace: THEME.bodyFontFace,
        fontSize: 11, color: C.accent5, margin: 0 } } },
  ],
  slideNumber: { x: W - M - 0.6, y: 6.95, w: 0.6, h: 0.3, fontFace: THEME.bodyFontFace, fontSize: 11, color: C.accent5, align: "right" },
});

// ---------- Helpers ----------
const card = (s, name, x, y, w, h, fill) =>
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: name, x, y, w, h, rectRadius: 0.12,
    fill: { color: fill }, line: { color: fill } });
const txt = (s, name, text, o) => s.addText(text, { objectName: name, isTextBox: true, margin: 0, ...o });
const th = (t, o = {}) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text2 }, ...o } });

(async () => {
  const ic = {
    users: await icon(Fi.FiUsers, HEX.green),
    box: await icon(Fi.FiPackage, HEX.green),
    file: await icon(Fi.FiFileText, HEX.green),
    alert: await icon(Fi.FiAlertTriangle, HEX.red),
    minus: await icon(Fi.FiAlertCircle, HEX.amber),
    check: await icon(Fi.FiCheckCircle, HEX.green),
    award: await icon(Fi.FiAward, HEX.green),
    folder: await icon(Fi.FiFolder, HEX.green),
    arrow: await icon(Fi.FiArrowRight, HEX.muted),
  };

  // ===== 1. Title =====
  pres.addSection({ title: "Opening" });
  let s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Opening" });
  s.addText("Operations Catchup Meeting", { placeholder: "title" });
  s.addText("21 December 2026  ·  Senior Area Manager", { placeholder: "body" });
  txt(s, "Brand", "llaollao Malaysia", { x: M + 0.2, y: 1.55, w: 6, h: 0.5, fontSize: 20, bold: true, color: C.accent1, fontFace: THEME.bodyFontFace });
  s.addShape(pres.shapes.OVAL, { objectName: "Motif", x: 9.9, y: 1.2, w: 4.6, h: 4.6, fill: { color: C.accent1, transparency: 82 }, line: { color: C.accent1, transparency: 82 } });
  s.addShape(pres.shapes.OVAL, { objectName: "Motif small", x: 11.2, y: 4.8, w: 2.2, h: 2.2, fill: { color: C.accent1, transparency: 65 }, line: { color: C.accent1, transparency: 65 } });
  s.addNotes("Three items today: manpower, the One Utama inventory adjustment check, and the documents due before New Year.");

  // ===== 2. Agenda =====
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Opening" });
  s.addText("Agenda", { placeholder: "title" });
  const agenda = [
    ["Manpower status update", "36 heads short across 17 outlets", ic.users],
    ["One Utama high inventory adjustment", "Weekly count check, week 2", ic.box],
    ["Documentation preparation", "Halal certificate and OPS/SOP file", ic.file],
  ];
  const aw = (W - 2 * M - 2 * 0.4) / 3;
  agenda.forEach(([t, sub, img], i) => {
    const x = M + i * (aw + 0.4), y = 1.75;
    card(s, `Agenda card ${i + 1}`, x, y, aw, 4.4, HEX.cream);
    s.addShape(pres.shapes.OVAL, { objectName: `Agenda num bg ${i + 1}`, x: x + 0.45, y: y + 0.45, w: 0.95, h: 0.95, fill: { color: C.accent1 }, line: { color: C.accent1 } });
    txt(s, `Agenda num ${i + 1}`, String(i + 1), { x: x + 0.45, y: y + 0.45, w: 0.95, h: 0.95, fontSize: 30, bold: true, color: C.text2, align: "center", valign: "middle", fontFace: THEME.headFontFace });
    s.addImage({ data: img, x: x + aw - 1.15, y: y + 0.6, w: 0.65, h: 0.65, altText: "" });
    txt(s, `Agenda title ${i + 1}`, t, { x: x + 0.45, y: y + 1.8, w: aw - 0.9, h: 1.3, fontSize: 24, bold: true, color: C.text2, valign: "top", fontFace: THEME.headFontFace });
    txt(s, `Agenda sub ${i + 1}`, sub, { x: x + 0.45, y: y + 3.2, w: aw - 0.9, h: 0.8, fontSize: 16, color: C.accent5, valign: "top" });
  });
  s.addNotes("Manpower takes most of the time. One Utama and documents are quick updates.");

  // ===== 3. Manpower overview =====
  pres.addSection({ title: "Manpower" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Manpower" });
  s.addText("Manpower overview", { placeholder: "title" });
  card(s, "Total card", M, 1.6, 4.9, 4.9, HEX.green);
  txt(s, "Total number", "36", { x: M + 0.5, y: 2.0, w: 4, h: 1.9, fontSize: 120, bold: true, color: C.accent1, fontFace: THEME.headFontFace, valign: "middle" });
  txt(s, "Total label", "heads short", { x: M + 0.5, y: 3.95, w: 4, h: 0.6, fontSize: 28, bold: true, color: C.background1 });
  txt(s, "Total sub", "across 17 of 21 outlets", { x: M + 0.5, y: 4.6, w: 4, h: 0.5, fontSize: 18, color: C.background1 });
  txt(s, "Total insight", "5 critical outlets hold 15 of the 36 (42%)", { x: M + 0.5, y: 5.45, w: 4, h: 0.7, fontSize: 16, color: C.accent1, valign: "top" });
  const tiers = [
    ["5", "Critical", "3 or more short*", "15 heads", HEX.redTint, C.accent3, ic.alert],
    ["12", "Moderate", "1–2 short", "21 heads", HEX.amberTint, C.accent4, ic.minus],
    ["4", "Fully staffed", "0 short", "0 heads", HEX.greenTint, C.text2, ic.check],
  ];
  const tx = M + 4.9 + 0.4, tw = W - M - tx, thh = (4.9 - 2 * 0.3) / 3;
  tiers.forEach(([n, label, rule, heads, tint, col, img], i) => {
    const y = 1.6 + i * (thh + 0.3);
    card(s, `Tier card ${label}`, tx, y, tw, thh, tint);
    s.addImage({ data: img, x: tx + 0.4, y: y + thh / 2 - 0.3, w: 0.6, h: 0.6, altText: "" });
    txt(s, `Tier count ${label}`, n, { x: tx + 1.25, y, w: 1.3, h: thh, fontSize: 48, bold: true, color: col, valign: "middle", fontFace: THEME.headFontFace });
    txt(s, `Tier label ${label}`, [
      { text: label, options: { bold: true, fontSize: 22, color: C.text1, breakLine: true } },
      { text: rule, options: { fontSize: 15, color: C.accent5 } },
    ], { x: tx + 2.6, y, w: 2.9, h: thh, valign: "middle" });
    txt(s, `Tier heads ${label}`, heads, { x: tx + tw - 2.2, y, w: 1.8, h: thh, fontSize: 24, bold: true, color: col, align: "right", valign: "middle" });
  });
  txt(s, "Tier footnote", "*AEON Cheras Selatan sits in Critical at 2 short: 2 crew resign in early January.", { x: tx, y: 6.55, w: tw, h: 0.3, fontSize: 11, color: C.accent5 });
  s.addNotes("We are 36 heads short across 17 outlets. The 5 critical outlets carry 15 of those heads. Four outlets are at full strength. Cheras Selatan is only 2 short today, but it is listed as critical because 2 crew resign in early January.");

  // ===== 4. Critical outlets =====
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Manpower" });
  s.addText("Critical outlets: 3 or more short", { placeholder: "title" });
  const needCell = (t) => ({ text: t, options: { bold: true, color: C.accent3, align: "center", fontSize: 20 } });
  const crit = [
    ["The Gardens Mall", "5", "1 (SM only)", "4", "No crew at all"],
    ["Nu Sentral", "5", "2", "3", "1 senior crew + 2 FT crew"],
    ["IPC", "4", "1", "3", "1 staff running the outlet"],
    ["Main Place", "5", "2", "3", "—"],
    ["AEON Cheras Selatan", "4 FT", "3", "2", "2 resign early Jan; new SM joins 5 Jan"],
  ];
  const cRows = [[th("Outlet"), th("Manpower", { align: "center" }), th("Current", { align: "center" }), th("Need", { align: "center" }), th("Remark")]];
  crit.forEach((r, i) => {
    const fill = { color: i % 2 ? C.background2 : C.background1 };
    cRows.push([
      { text: r[0], options: { bold: true, fill } },
      { text: r[1], options: { align: "center", fill } },
      { text: r[2], options: { align: "center", fill } },
      { ...needCell(r[3]), options: { ...needCell(r[3]).options, fill: { color: HEX.redTint } } },
      { text: r[4], options: { fill, color: C.accent5 } },
    ]);
  });
  s.addTable(cRows, { objectName: "Critical table", x: M, y: 1.6, w: W - 2 * M, colW: [3.0, 1.6, 1.8, 1.3, 4.433],
    rowH: 0.78, fontFace: THEME.bodyFontFace, fontSize: 18, color: C.text1, valign: "middle", margin: [0, 0.15, 0, 0.15],
    border: { type: "solid", pt: 0.75, color: HEX.line } });
  txt(s, "Critical total", [
    { text: "15", options: { bold: true, color: C.accent3, fontSize: 22 } },
    { text: "  heads needed across 5 outlets", options: { color: C.text1, fontSize: 16 } },
  ], { x: M, y: 6.42, w: 8, h: 0.4, valign: "middle" });
  s.addNotes("Gardens Mall is the worst: the SM is running it alone. IPC also has one person running the outlet. Cheras Selatan is 2 short today, and 2 more crew resign in early January. The new SM starts on 5 January.");

  // ===== 5. Moderate outlets =====
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Manpower" });
  s.addText("Moderate shortage: 1–2 short", { placeholder: "title" });
  const mod = [
    ["Sungai Besi", "4", "3 FT", "1", ""],
    ["Mid Valley", "6", "4", "2 FT", ""],
    ["AEON KL Midtown", "4", "2", "2", ""],
    ["Pavilion Damansara", "4", "2", "2 FT", ""],
    ["One Utama", "6", "4", "2", "SM on leave"],
    ["IOI Damansara", "4", "2", "2", ""],
    ["Kiara Bay", "4", "2", "2", "1 leaving end of month"],
    ["Caltex Kepong", "3", "2", "2", "1 leaving next week"],
    ["AEON Shah Alam", "5 FT", "3 FT", "2 FT SC", ""],
    ["SS15", "5 FT", "4 FT", "1 FT SC", ""],
    ["Plaza Shah Alam", "4 FT SC", "3 FT SC", "1 FT SC", ""],
    ["AEON Rawang", "5 FT", "3 FT", "2 FT", "1 new hire, 22 Dec"],
  ];
  const mRows = [[th("Outlet"), th("Manpower", { align: "center" }), th("Current", { align: "center" }), th("Need", { align: "center" }), th("Watch")]];
  mod.forEach((r, i) => {
    const fill = { color: i % 2 ? C.background2 : C.background1 };
    mRows.push([
      { text: r[0], options: { bold: true, fill } },
      { text: r[1], options: { align: "center", fill } },
      { text: r[2], options: { align: "center", fill } },
      { text: r[3], options: { align: "center", bold: true, color: C.accent4, fill: { color: HEX.amberTint } } },
      { text: r[4], options: { fill, color: r[4] ? C.accent3 : C.accent5 } },
    ]);
  });
  s.addTable(mRows, { objectName: "Moderate table", x: M, y: 1.45, w: W - 2 * M, colW: [3.0, 1.8, 1.8, 1.8, 3.733],
    rowH: 0.395, fontFace: THEME.bodyFontFace, fontSize: 14, color: C.text1, valign: "middle", margin: [0, 0.15, 0, 0.15],
    border: { type: "solid", pt: 0.75, color: HEX.line } });
  s.addNotes("Twelve outlets, 21 heads in total. Watch the four with a note: One Utama has the SM on leave, Kiara Bay and Caltex Kepong each lose one person soon, and AEON Rawang has one new hire on 22 December. Caltex Kepong goes to only 1 person next week.");

  // ===== 6. Fully staffed =====
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Manpower" });
  s.addText("Fully staffed outlets", { placeholder: "title" });
  const full = [
    ["Taman Melawati", "6 / 6", "4 FT + 2 PT"],
    ["Wangsa Walk", "4 / 4", ""],
    ["168 Selayang", "4 / 4", ""],
    ["Eco Ardence", "4 / 4", "FT SC"],
  ];
  const fw = (W - 2 * M - 0.4) / 2, fh = 2.15;
  full.forEach(([n, ratio, note], i) => {
    const x = M + (i % 2) * (fw + 0.4), y = 1.6 + Math.floor(i / 2) * (fh + 0.4);
    card(s, `Full card ${n}`, x, y, fw, fh, HEX.greenTint);
    s.addImage({ data: ic.check, x: x + 0.45, y: y + 0.5, w: 0.6, h: 0.6, altText: "" });
    txt(s, `Full name ${n}`, n, { x: x + 1.3, y: y + 0.45, w: fw - 1.6, h: 0.7, fontSize: 26, bold: true, color: C.text2, valign: "middle", fontFace: THEME.headFontFace });
    txt(s, `Full ratio ${n}`, ratio, { x: x + 1.3, y: y + 1.2, w: 2.5, h: 0.6, fontSize: 30, bold: true, color: C.text1, valign: "middle" });
    if (note) txt(s, `Full note ${n}`, note, { x: x + 3.8, y: y + 1.2, w: fw - 4.2, h: 0.6, fontSize: 16, color: C.accent5, valign: "middle", align: "right" });
  });
  s.addNotes("Taman Melawati, Wangsa Walk, 168 Selayang and Eco Ardence are at full strength. Question for the room: can any of them lend crew to Gardens Mall or IPC for a few weeks?");

  // ===== 7. One Utama =====
  pres.addSection({ title: "Inventory" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Inventory" });
  s.addText("One Utama: high inventory adjustment", { placeholder: "title" });
  txt(s, "OU status", [
    { text: "Weekly check by Adni  ·  ", options: { color: C.text1 } },
    { text: "Week 2 of checking", options: { bold: true, color: C.text2 } },
  ], { x: M, y: 1.4, w: 10, h: 0.5, fontSize: 18, valign: "middle" });
  const steps = [
    ["1", "Outlet staff count stock"],
    ["2", "Adni counts the same stock"],
    ["3", "Variance keyed into PCA"],
    ["4", "PCA compared against BOM"],
  ];
  const sw = 2.55, gap = (W - 2 * M - 4 * sw) / 3;
  steps.forEach(([n, t], i) => {
    const x = M + i * (sw + gap), y = 2.2;
    card(s, `Step card ${n}`, x, y, sw, 2.2, HEX.cream);
    s.addShape(pres.shapes.OVAL, { objectName: `Step num bg ${n}`, x: x + 0.3, y: y + 0.3, w: 0.7, h: 0.7, fill: { color: C.accent1 }, line: { color: C.accent1 } });
    txt(s, `Step num ${n}`, n, { x: x + 0.3, y: y + 0.3, w: 0.7, h: 0.7, fontSize: 22, bold: true, color: C.text2, align: "center", valign: "middle" });
    txt(s, `Step text ${n}`, t, { x: x + 0.3, y: y + 1.15, w: sw - 0.6, h: 0.9, fontSize: 18, bold: true, color: C.text1, valign: "top" });
    if (i < 3) s.addImage({ data: ic.arrow, x: x + sw + gap / 2 - 0.2, y: y + 0.9, w: 0.4, h: 0.4, altText: "" });
  });
  card(s, "OU month end", M, 4.85, (W - 2 * M - 0.4) / 2, 1.7, HEX.greenTint);
  txt(s, "OU month end text", [
    { text: "End of month", options: { bold: true, fontSize: 20, color: C.text2, breakLine: true } },
    { text: "Full compilation of all weekly counts", options: { fontSize: 16, color: C.text1 } },
  ], { x: M + 0.4, y: 4.85, w: (W - 2 * M - 0.4) / 2 - 0.8, h: 1.7, valign: "middle" });
  const nx = M + (W - 2 * M - 0.4) / 2 + 0.4;
  card(s, "OU next", nx, 4.85, (W - 2 * M - 0.4) / 2, 1.7, HEX.amberTint);
  txt(s, "OU next text", [
    { text: "Next step", options: { bold: true, fontSize: 20, color: C.accent4, breakLine: true } },
    { text: "Build a weekly PCA vs BOM tracker. Scope and outcome still to define.", options: { fontSize: 16, color: C.text1 } },
  ], { x: nx + 0.4, y: 4.85, w: (W - 2 * M - 0.4) / 2 - 0.8, h: 1.7, valign: "middle" });
  s.addNotes("Adni started a weekly check, and we are in week 2. Outlet staff count first, then Adni counts the same stock and we compare. The variance goes into PCA and we check it against the BOM. At month end we compile everything. Next, we need to agree what the weekly PCA vs BOM tracker covers and what result we expect from it.");

  // ===== 8. Documentation =====
  pres.addSection({ title: "Documentation" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Documentation" });
  s.addText("Documentation preparation", { placeholder: "title" });
  const docs = [
    ["Halal certificate", "Collect from ACH", "During the Ops meeting", ic.award],
    ["OPS/SOP file", "Finalize the file", "Before 1 January 2027", ic.folder],
  ];
  const dw = (W - 2 * M - 0.4) / 2;
  docs.forEach(([t, act, when, img], i) => {
    const x = M + i * (dw + 0.4), y = 1.7;
    card(s, `Doc card ${i + 1}`, x, y, dw, 4.6, HEX.cream);
    s.addImage({ data: img, x: x + 0.5, y: y + 0.5, w: 0.9, h: 0.9, altText: "" });
    txt(s, `Doc title ${i + 1}`, t, { x: x + 0.5, y: y + 1.7, w: dw - 1, h: 0.8, fontSize: 30, bold: true, color: C.text2, fontFace: THEME.headFontFace, valign: "middle" });
    txt(s, `Doc action ${i + 1}`, act, { x: x + 0.5, y: y + 2.6, w: dw - 1, h: 0.6, fontSize: 20, color: C.text1, valign: "middle" });
    card(s, `Doc when bg ${i + 1}`, x + 0.5, y + 3.5, dw - 1, 0.7, C.accent1);
    txt(s, `Doc when ${i + 1}`, when, { x: x + 0.75, y: y + 3.5, w: dw - 1.5, h: 0.7, fontSize: 18, bold: true, color: C.text2, valign: "middle" });
  });
  s.addNotes("Two documents. We collect the halal certificate from ACH at the Ops meeting. The OPS/SOP file must be final before 1 January 2027.");

  // ===== 9. Action items =====
  pres.addSection({ title: "Actions" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Actions" });
  s.addText("Action items", { placeholder: "title" });
  const aRows = [[th("Action"), th("Owner"), th("Deadline")]];
  for (let i = 0; i < 7; i++) {
    const fill = { color: i % 2 ? C.background2 : C.background1 };
    aRows.push([{ text: "", options: { fill } }, { text: "", options: { fill } }, { text: "", options: { fill } }]);
  }
  s.addTable(aRows, { objectName: "Action table", x: M, y: 1.5, w: W - 2 * M, colW: [7.333, 2.4, 2.4],
    rowH: [0.6, 0.62, 0.62, 0.62, 0.62, 0.62, 0.62, 0.62], fontFace: THEME.bodyFontFace, fontSize: 18, color: C.text1, valign: "middle",
    margin: [0, 0.15, 0, 0.15], border: { type: "solid", pt: 0.75, color: HEX.line } });
  s.addNotes("Fill in during the meeting: one row per action, one owner, one date.");

  const out = path.join(__dirname, "ops-catchup-2026-12-21.pptx");
  await pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
  console.log("wrote", out);
})();
