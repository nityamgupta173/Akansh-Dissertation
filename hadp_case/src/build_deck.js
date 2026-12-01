// HADP one-pager: title slide + 1 content slide + end slide.
// Every figure comes from nums.json, exported from the recalculated Excel model (sheet Slide_Numbers).
const pptxgen = require("pptxgenjs");
const path = require("path");
const fs = require("fs");
const { applyTheme } = require(process.argv[3]);

const N = JSON.parse(fs.readFileSync(path.join(__dirname, "nums.json"), "utf8"));
const OUT = process.argv[2];
const XLSX_NAME = "HADP_Unit_Performance_Model.xlsx";

// ---------- number helpers ----------
const pct = (id, d = 0) => (N[id] * 100).toFixed(d) + "%";
const int = (id) => Math.round(N[id]).toLocaleString("en-IN");
const num = (id, d = 1) => Number(N[id]).toFixed(d);
const cr = (id, d = 0) => "₹" + Number(N[id]).toFixed(d) + " Cr";

const THEME = {
  name: "HADP Impact",
  headFontFace: "Arial",
  bodyFontFace: "Arial",
  colors: {
    dk1: "1F1F1F", lt1: "FFFFFF", dk2: "6D2E46", lt2: "F6EEF1",
    accent1: "B0416A", accent2: "E08A1E", accent3: "1F9A7A", accent4: "595959",
    accent5: "FCF3E4", accent6: "B23A3A", hlink: "6D2E46", folHlink: "6D2E46",
  },
};
const HEX = THEME.colors;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "HADP Unit Performance";
pres.subject = "Assessing HADP unit performance to maximise impact per subsidy rupee";
const C = pres.SchemeColor;

// ---------- layouts ----------
pres.defineSlideMaster({
  title: "TITLE_DARK",
  background: { color: C.text2 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.3, w: 11.7, h: 1.6, fontSize: 40, bold: true, color: C.background1, align: "left", valign: "bottom", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 4.05, w: 11.7, h: 1.1, fontSize: 18, color: C.background2, valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "ONE_PAGER",
  background: { color: C.background1 },
  margin: [0.25, 0.4, 0.3, 0.4],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.4, y: 0.22, w: 12.53, h: 0.88, fontSize: 18, bold: true, color: C.text2, align: "left", valign: "middle", margin: 0 }, text: "" } },
  ],
  slideNumber: { x: 12.45, y: 7.12, w: 0.5, h: 0.25, fontSize: 9, color: C.accent4, align: "right" },
});
pres.defineSlideMaster({
  title: "END_DARK",
  background: { color: C.text2 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.6, w: 11.7, h: 1.2, fontSize: 40, bold: true, color: C.background1, align: "left", valign: "bottom", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.95, w: 11.7, h: 1.4, fontSize: 16, color: C.background2, valign: "top", margin: 0 }, text: "" } },
  ],
});

// ---------- slide 1: title ----------
pres.addSection({ title: "Title" });
let s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Title" });
s.addText("HADP Unit Performance", { placeholder: "title" });
s.addText([
  { text: "Getting more impact from every subsidy rupee", options: { breakLine: true } },
  { text: "Holistic Agriculture Development Programme, Jammu & Kashmir  ·  FMS problem statement 2027", options: { fontSize: 14 } },
], { placeholder: "body" });

// ---------- slide 2: the one-pager ----------
pres.addSection({ title: "Answer" });
s = pres.addSlide({ masterName: "ONE_PAGER", sectionTitle: "Answer" });
s.addText(
  `What HADP funds matters far more than where: ${pct("27")} of subsidy sits in ${int("26")} activities that lag on both income and jobs – re-weighting them can lift income ~${pct("71")} and jobs ~${pct("72")} on the same budget`,
  { placeholder: "title" }
);

const COLX = [0.4, 4.64, 8.88];
const COLW = 4.05;
const BODY = 10;          // body text size
const NOTE = 9;           // footnote size
const txt = (o) => Object.assign({ fontSize: BODY, color: C.text1, margin: 0, valign: "top", isTextBox: true, paraSpaceAfter: 0 }, o);

// column headers: number disc + heading
const heads = ["What “performance” means", "Who performs – and why", "Redesign subsidy, fix laggards"];
heads.forEach((h, i) => {
  s.addShape(pres.shapes.OVAL, { x: COLX[i], y: 1.22, w: 0.36, h: 0.36, fill: { color: C.text2 }, line: { color: C.text2 }, objectName: `head-disc-${i + 1}` });
  s.addText(String(i + 1), txt({ x: COLX[i], y: 1.22, w: 0.36, h: 0.36, fontSize: 13, bold: true, color: C.background1, align: "center", valign: "middle", objectName: `head-num-${i + 1}` }));
  s.addText(h, txt({ x: COLX[i] + 0.48, y: 1.22, w: COLW - 0.48, h: 0.36, fontSize: 13, bold: true, color: C.text2, valign: "middle", objectName: `head-text-${i + 1}` }));
});

// ===== Column 1 – definition =====
let x = COLX[0];
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.72, w: COLW, h: 0.5, rectRadius: 0.06, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: "c1-def-card" });
s.addText("Performance = impact created per ₹ of subsidy, by units that are still alive", txt({ x: x + 0.12, y: 1.72, w: COLW - 0.24, h: 0.5, fontSize: 11, bold: true, color: C.text2, valign: "middle", objectName: "c1-def-text" }));

s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 2.3, w: COLW, h: 0.34, rectRadius: 0.05, fill: { color: C.background1 }, line: { color: C.text2, width: 1 }, objectName: "c1-gate-card" });
s.addText([
  { text: "Gate: is the unit functional?  ", options: { bold: true } },
  { text: `${pct("4")} of ${int("1")} units are not` },
], txt({ x: x + 0.12, y: 2.3, w: COLW - 0.24, h: 0.34, valign: "middle", objectName: "c1-gate-text" }));

const metrics = [
  ["50%", "Income return = annual profit ÷ subsidy", "Goal 1 (agri GSDP, farm income). Profit, not revenue: it shows whether the unit stands alone once subsidy ends"],
  ["30%", "Jobs intensity = person-days per ₹1 lakh", "Goal 2. Lower weight: self-reported and includes family labour"],
  ["20%", "Asset productivity = revenue ÷ unit cost", "Goal 3 (value chains): output per ₹ of total asset; partly overlaps income"],
];
metrics.forEach(([w, head, why], i) => {
  const y = 2.74 + i * 0.64;
  s.addShape(pres.shapes.OVAL, { x, y: y + 0.02, w: 0.5, h: 0.5, fill: { color: C.background2 }, line: { color: C.text2, width: 1 }, objectName: `c1-w-disc-${i}` });
  s.addText(w, txt({ x, y: y + 0.02, w: 0.5, h: 0.5, fontSize: 10, bold: true, color: C.text2, align: "center", valign: "middle", objectName: `c1-w-text-${i}` }));
  s.addText([
    { text: head, options: { bold: true, breakLine: true } },
    { text: why, options: { color: C.accent4 } },
  ], txt({ x: x + 0.6, y, w: COLW - 0.6, h: 0.6, objectName: `c1-metric-${i}` }));
});

s.addText([
  { text: "Unit Performance Index (UPI): ", options: { bold: true } },
  { text: "each metric scored 0–100 against units of the same activity, so a ₹500 seed kit is never ranked against a ₹20 lakh polyhouse. High ≥ 70, Low < 30." },
], txt({ x, y: 4.68, w: COLW, h: 0.52, objectName: "c1-upi" }));

s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 5.28, w: COLW, h: 0.66, rectRadius: 0.06, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: "c1-tradeoff-card" });
s.addText([
  { text: "Trade-off: ", options: { bold: true, color: C.text2 } },
  { text: `income and jobs barely move together (ρ = ${num("37", 2)}), so the weights matter. The ranking still holds: ${pct("38")} of High units stay High if jobs get 50% weight.` },
], txt({ x: x + 0.12, y: 5.28, w: COLW - 0.24, h: 0.66, valign: "middle", objectName: "c1-tradeoff-text" }));

s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 6.02, w: COLW, h: 0.68, rectRadius: 0.06, fill: { color: C.accent5 }, line: { color: C.accent5 }, objectName: "c1-data-card" });
s.addText([
  { text: "Data reality: ", options: { bold: true, color: C.accent6 } },
  { text: `only ${pct("6")} of functional OTA records pass basic logic checks, and ${cr("7")} is recorded above the benchmark unit cost. Metrics use the ${int("5")} clean units.` },
], txt({ x: x + 0.12, y: 6.02, w: COLW - 0.24, h: 0.68, valign: "middle", objectName: "c1-data-text" }));

// ===== Column 2 – patterns =====
x = COLX[1];
s.addText([
  { text: "Bigger tickets earn less per rupee", options: { bold: true, breakLine: true } },
  { text: "Share of portfolio by ticket size (sanctioned subsidy per unit)", options: { color: C.accent4 } },
], txt({ x, y: 1.72, w: COLW, h: 0.4, objectName: "c2-chart-title" }));

const bands = ["< ₹10k", "₹10k–1L", "₹1L–5L", "> ₹5L"];
const chartData = [
  { name: "Subsidy", labels: bands, values: ["23", "20", "17", "11"].map((k) => +(N[k] * 100).toFixed(0)) },
  { name: "Income (profit)", labels: bands, values: ["24", "21", "18", "12"].map((k) => +(N[k] * 100).toFixed(0)) },
  { name: "Jobs (person-days)", labels: bands, values: ["25", "22", "19", "13"].map((k) => +(N[k] * 100).toFixed(0)) },
];
s.addChart(pres.charts.BAR, chartData, {
  x: x - 0.05, y: 2.12, w: COLW + 0.1, h: 2.02, barDir: "col", barGrouping: "clustered", barGapWidthPct: 55, barOverlapPct: -8,
  chartColors: [HEX.accent1, HEX.accent2, HEX.accent3],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 9, dataLabelColor: HEX.dk1, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: '0"%"',
  catAxisLabelFontSize: 9.5, catAxisLabelColor: HEX.accent4, catAxisLabelFontFace: "+mn-lt", catAxisLineShow: true, catAxisLineColor: "BFBFBF",
  valAxisHidden: true, valAxisMaxVal: 52, valAxisMinVal: 0, valGridLine: { style: "none" }, catGridLine: { style: "none" },
  showLegend: true, legendPos: "t", legendFontSize: 9, legendColor: HEX.dk1, legendFontFace: "+mn-lt",
  showTitle: false, objectName: "c2-ticket-chart",
  altText: `Clustered columns: share of subsidy, income and jobs by ticket size. Above ₹5 lakh: ${pct("11")} of subsidy, ${pct("12")} of income, ${pct("13")} of jobs.`,
});

const bullets = [
  ["What, not where. ", `The activity funded explains ${pct("33")} of the variation in income return; district ${pct("35")}, LMS training ${pct("36")}.`],
  [`${pct("27")} of subsidy sits in ${int("26")} “Redesign” activities `, `below average on income AND jobs (commercial sheep/goat farms, heifer units, hi-tech polyhouses, fish units). They yield ${pct("28")} of income, ${pct("29")} of jobs.`],
  ["Each unit type fails differently. ", `Seasonal inputs: ${pct("54")} non-functional (quick-yield assets ${pct("55")}). Long-gestation assets: ${pct("56")} earn nothing yet (heifers ${pct("79")}, fish units ${pct("80")}).`],
  [`${int("45")} High and ${int("46")} Low units sit in every district; `, `district averages differ by only ${num("44", 0)} UPI points. Target units and activities, not districts.`],
];
const bRuns = [];
bullets.forEach(([lead, rest], i) => {
  bRuns.push({ text: lead, options: { bold: true, color: C.text2, bullet: { indent: 11 } } });
  bRuns.push({ text: rest, options: i < bullets.length - 1 ? { breakLine: true } : {} });
});
s.addText(bRuns, txt({ x, y: 4.24, w: COLW, h: 2.46, paraSpaceAfter: 5, objectName: "c2-bullets" }));

// ===== Column 3 – recommendations =====
x = COLX[2];
const secHead = (label, title, y, name) => {
  s.addText([
    { text: label + "  ", options: { bold: true, color: C.accent1 } },
    { text: title, options: { bold: true, color: C.text2 } },
  ], txt({ x, y, w: COLW, h: 0.22, fontSize: 10.5, objectName: name }));
};
secHead("A", "Re-weight the mix: swap within the same value chain", 1.72, "c3-a-head");
const th = { bold: true, color: "FFFFFF", fill: { color: HEX.dk2 }, fontSize: 9.5, valign: "middle" };
const td = { color: HEX.dk1, fontSize: 9.5, valign: "middle" };
const rows = [
  [{ text: "Shift budget from → to", options: th }, { text: "Profit / ₹", options: { ...th, align: "center" } }, { text: "Days / ₹1L", options: { ...th, align: "center" } }],
];
const R = JSON.parse(fs.readFileSync(path.join(__dirname, "swaps.json"), "utf8"));
R.forEach((r, i) => {
  const fill = i % 2 ? { color: "FFFFFF" } : { color: HEX.lt2 };
  rows.push([
    { text: r.label, options: { ...td, fill } },
    { text: `${r.fr_roi.toFixed(2)} → ${r.to_roi.toFixed(2)}`, options: { ...td, fill, align: "center" } },
    { text: `${Math.round(r.fr_pd)} → ${Math.round(r.to_pd)}`, options: { ...td, fill, align: "center" } },
  ]);
});
s.addTable(rows, { x, y: 1.98, w: COLW, colW: [2.37, 0.84, 0.84], rowH: 0.24, border: { type: "solid", pt: 0.5, color: "D9D9D9" }, fontFace: "Arial", margin: [0.02, 0.06, 0.02, 0.06], valign: "middle", objectName: "c3-swap-table" });
s.addText([
  { text: "No-regret swaps ", options: { bold: true } },
  { text: `(${cr("64")}, ${pct("65")} of budget): +${pct("67")} income, +${pct("69")} jobs. ` },
  { text: "Structural: ", options: { bold: true } },
  { text: `move 25% of “Redesign” money to asset-building “Scale” activities: +${pct("71")} income, +${pct("72")} jobs.` },
], txt({ x, y: 3.04, w: COLW, h: 0.54, objectName: "c3-a-impact" }));

secHead("B", "Pay big tickets on results", 3.66, "c3-b-head");
s.addText(
  `Units above ₹5L: ${pct("11")} of subsidy, ${num("16", 0)}-year payback, ${pct("15")} earn nothing. Release 50/25/25 (set-up, 12, 24 months) on OTA-verified revenue vs peers, plus an off-take tie-up at sanction; 70/30 for ₹1‑5L units.`,
  txt({ x, y: 3.9, w: COLW, h: 0.68, objectName: "c3-b-text" })
);

secHead("C", "Triage laggards by failure mode", 4.68, "c3-c-head");
const tri = [
  [`${int("49")} idle assets: `, "90-day CSP-led revival, else re-allot"],
  [`${int("51")} zero-revenue: `, "FPO aggregation, buy-back, RBSH"],
  [`${int("52")} low-UPI earners: `, "pair with a top-quartile peer nearby"],
  ["Training: ", `hands-on, mandatory only where it lifts survival: Sericulture +${num("41", 1)} pp, Animal Husb. +${num("42", 1)} pp`],
];
const tRuns = [];
tri.forEach(([lead, rest], i) => {
  tRuns.push({ text: lead, options: { bold: true, bullet: { indent: 11 } } });
  tRuns.push({ text: rest, options: i < tri.length - 1 ? { breakLine: true } : {} });
});
s.addText(tRuns, txt({ x, y: 4.92, w: COLW, h: 1.0, paraSpaceAfter: 3, objectName: "c3-c-bullets" }));

secHead("D", "Fix OTA before money depends on it", 6.06, "c3-d-head");
s.addText(`Hard checks (subsidy ≤ unit cost, profit ≤ revenue), baseline income at sanction; re-verify ${int("53")} records.`,
  txt({ x, y: 6.3, w: COLW, h: 0.42, objectName: "c3-d-text" }));

// footnote
s.addText([
  { text: `Base: ${int("5")} decision-grade units (functional and passing 5 OTA logic checks) of ${int("1")}; dummy data. Income return = annual profit ÷ sanctioned subsidy (ratio of sums). UPI = 50/30/20 weighted peer-percentile score. Scenarios keep the budget fixed and cut recipient returns by 25% for diminishing returns. Every figure is live-linked in ` },
  { text: XLSX_NAME, options: { hyperlink: { url: XLSX_NAME, tooltip: "Open the Excel model" }, color: C.text2, bold: true } },
  { text: " – company output sheet (Sheet1), section 16 “Slide figure index”, backed by the calculation sheets." },
], txt({ x: 0.4, y: 6.98, w: 11.95, h: 0.38, fontSize: NOTE, color: C.accent4, valign: "middle", objectName: "footnote" }));

s.addNotes(
  "Answer first: performance is impact per subsidy rupee for units that are alive (gate), scored on income return (50%), jobs intensity (30%) and asset productivity (20%) against peers in the same activity. " +
  "Diagnosis: what is funded explains most of the variance; big tickets and 13 Redesign activities absorb most money for least return; failure modes differ by unit type. " +
  "Recommendations: like-for-like swaps, performance-linked tranches for big tickets, failure-mode triage for laggards, and OTA validation as the prerequisite. All numbers trace to the Excel model, sheet Slide_Numbers."
);

// ---------- slide 3: end ----------
pres.addSection({ title: "End" });
s = pres.addSlide({ masterName: "END_DARK", sectionTitle: "End" });
s.addText("Thank you", { placeholder: "title" });
s.addText([
  { text: "Backup model: " + XLSX_NAME, options: { breakLine: true } },
  { text: "Inputs (weights, thresholds, haircut) are editable; every sheet recalculates from the raw OTA data.", options: { fontSize: 14 } },
], { placeholder: "body" });

(async () => {
  await pres.writeFile({ fileName: OUT });
  // pptxgenjs emits an <a:pPr> for every run of a multi-run paragraph; the trailing ones
  // reset bullets/indent. Legit pPr always follows <a:p> directly, so drop any that follow a run.
  const JSZip = require("jszip");
  const zip = await JSZip.loadAsync(fs.readFileSync(OUT));
  for (const f of Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
    const xml = await zip.file(f).async("string");
    zip.file(f, xml.replace(/(<\/a:r>)<a:pPr\b[^>]*?(?:\/>|>.*?<\/a:pPr>)/g, "$1"));
  }
  fs.writeFileSync(OUT, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})();
