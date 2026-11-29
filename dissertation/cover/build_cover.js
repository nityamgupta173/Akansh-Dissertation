// FMS cover page (layout copied from the FMS template cover). Usage: node build_cover.js [offsets.json]
const fs = require("fs");
const path = require("path");
const { Document, Packer, Paragraph, TextRun, ImageRun, AlignmentType, LineRuleType, BorderStyle,
  PageBorderDisplay, PageBorderOffsetFrom } = require("docx");

const FONT = "Times New Roman";
// [text, size in pt, target top of text in pt from page top]
const LINES = [
  ["Project Study(6303)", 20, 310],
  ["Mergers & Acquisitions by Reliance Industries Limited:", 18, 360],
  ["An Analysis of Strategic Intent and Financial Outcomes", 16, 390],
  ["Submitted in partial fulfilment for the award of the degree of", 16, 445.7],
  ["Master of Business Administration", 18, 465.7],
  ["By", 14, 526.1],
  ["AKANSH AGARWAL", 16, 551.5],
  ["FT-25-205", 16, 571.4],
  ["MBA FT 2025-27", 16, 591.2],
  ["Area Code: FIN", 16, 611.2],
  ["Under the Guidance of", 14, 650.8],
  ["Dr. Arnav Kumar", 16, 668.2],
  ["FACULTY OF MANAGEMENT STUDIES", 16, 724.0],
  ["UNIVERSITY OF DELHI", 16, 743.8],
  ["DELHI, INDIA", 16, 763.7],
];
const corr = process.argv[2] && fs.existsSync(process.argv[2]) ? JSON.parse(fs.readFileSync(process.argv[2])) : {};

const TOP = 72, LOGO_H = 173.2, LOGO_W = 357.8;   // pt, as in the template
const children = [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 },
  children: [new ImageRun({ type: "png", data: fs.readFileSync(path.join(__dirname, "fms_logo.png")),
    transformation: { width: Math.round(LOGO_W * 96 / 72), height: Math.round(LOGO_H * 96 / 72) },
    altText: { title: "FMS logo", description: "Faculty of Management Studies logo", name: "fms_logo" } })] })];
let cursor = TOP + LOGO_H + (corr.logo || 0);   // bottom of previous line box (pt)
LINES.forEach(([text, size, top], i) => {
  const lineH = size * 1.2;               // exact line height
  const before = Math.max(0, top - cursor - (lineH - size * 1.107) + (corr[i] || 0));
  children.push(new Paragraph({ alignment: AlignmentType.CENTER,
    spacing: { before: Math.round(before * 20), after: 0, line: Math.round(lineH * 20), lineRule: LineRuleType.EXACT },
    children: [new TextRun({ text, font: FONT, size: size * 2, bold: true })] }));
  cursor += before + lineH;
});

const border = { style: BorderStyle.SINGLE, size: 12, color: "000000", space: 24 };
const doc = new Document({
  creator: "Akansh Agarwal", title: "Dissertation cover",
  styles: { default: { document: { run: { font: FONT } } } },
  sections: [{ properties: { page: {
    size: { width: 11906, height: 16838 }, margin: { top: TOP * 20, bottom: 720, left: 1134, right: 1134 },
    borders: { pageBorders: { display: PageBorderDisplay.ALL_PAGES, offsetFrom: PageBorderOffsetFrom.PAGE },
      pageBorderTop: border, pageBorderBottom: border, pageBorderLeft: border, pageBorderRight: border } } },
    children }],
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(path.join(__dirname, "Akansh_Agarwal_Dissertation_Cover.docx"), b); console.log("ok"); });
