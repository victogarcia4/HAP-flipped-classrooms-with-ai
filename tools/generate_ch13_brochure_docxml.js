const fs = require("fs");
const path = require("path");

const root = "C:\\Users\\skint\\Desktop\\Flipping the AP Classroom";
const unit = path.join(root, "BIOL2402", "lecture_activities", "Unit_5");
const source = path.join(unit, "BIOL2402-CH13-fliiped_Activities.md");
const outXml = path.join(root, "tools", "ch13_brochure_document.xml");

const raw = fs.readFileSync(source, "utf8");
const lines = raw.split(/\r?\n/);

function clean(text = "") {
  return String(text)
    .replace(/\*\*(.*?)\*\*/g, "$1")
    .replace(/`([^`]*)`/g, "$1")
    .replace(/^\s*>\s?/, "")
    .trim();
}

function xml(text = "") {
  return String(text)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function parseActivities() {
  const activities = [];
  let current = null;
  let field = "";
  for (const line of lines) {
    const heading = line.match(/^#\s+(\d+)\.\s+(.+)$/);
    if (heading) {
      if (current) activities.push(current);
      current = {
        number: Number(heading[1]),
        title: clean(heading[2]),
        objective: "",
        bloom: "",
        format: "",
        duration: "",
        description: "",
        key: [],
        cases: [],
        concept: "",
      };
      field = "";
      continue;
    }
    if (!current) continue;
    let m;
    if ((m = line.match(/^\*\*Learning Objective\(s\):\*\*\s*(.+)$/))) {
      current.objective = clean(m[1]);
      field = "objective";
      continue;
    }
    if ((m = line.match(/^\*\*Bloom's Level\(s\):\*\*\s*(.+)$/))) {
      current.bloom = clean(m[1]);
      field = "bloom";
      continue;
    }
    if ((m = line.match(/^\*\*Format:\*\*\s*(.+)$/))) {
      current.format = clean(m[1]);
      field = "format";
      continue;
    }
    if ((m = line.match(/^\*\*Duration:\*\*\s*(.+)$/))) {
      current.duration = clean(m[1]);
      field = "duration";
      continue;
    }
    if ((m = line.match(/^\*\*Description:\*\*\s*(.+)$/))) {
      current.description = clean(m[1]);
      field = "description";
      continue;
    }
    if (/^\*\*Instructor Key/.test(line)) {
      field = "key";
      continue;
    }
    if (/^\*\*Cases:\*\*/.test(line)) {
      field = "cases";
      continue;
    }
    if (/^\*\*(Key Concept|Integration Point|Key Distinction|Common Error|Feedback Connection|Clinical Reasoning):\*\*/.test(line)) {
      field = "concept";
      continue;
    }
    if (/^---\s*$/.test(line)) {
      field = "";
      continue;
    }
    if (!line.trim()) continue;
    const value = clean(line);
    if (!value) continue;
    if (field === "description") current.description = `${current.description} ${value}`.trim();
    if (field === "key") current.key.push(value);
    if (field === "cases") current.cases.push(value);
    if (field === "concept") current.concept = `${current.concept} ${value}`.trim();
  }
  if (current) activities.push(current);
  return activities;
}

function section(startPattern, endPattern) {
  const start = lines.findIndex((line) => startPattern.test(line));
  if (start < 0) return "";
  let end = lines.length;
  for (let i = start + 1; i < lines.length; i++) {
    if (endPattern.test(lines[i])) {
      end = i;
      break;
    }
  }
  return lines
    .slice(start, end)
    .filter((line) => !/^##|^---$/.test(line) && line.trim())
    .map(clean)
    .join("\n\n");
}

const activities = parseActivities();
const summary = section(/^## Executive Summary/, /^## HAPS-Aligned/);

function p(text, opts = {}) {
  const style = opts.style ? `<w:pStyle w:val="${opts.style}"/>` : "";
  const jc = opts.jc ? `<w:jc w:val="${opts.jc}"/>` : "";
  const shade = opts.fill ? `<w:shd w:fill="${opts.fill}" w:val="clear"/>` : "";
  const spacing = `<w:spacing w:before="${opts.before ?? 80}" w:after="${opts.after ?? 80}" w:line="240" w:lineRule="auto"/>`;
  const border = opts.border
    ? `<w:pBdr><w:left w:val="single" w:sz="16" w:space="4" w:color="${opts.border}"/></w:pBdr>`
    : "";
  const size = opts.size ? `<w:sz w:val="${opts.size}"/><w:szCs w:val="${opts.size}"/>` : "";
  const color = opts.color ? `<w:color w:val="${opts.color}"/>` : "";
  const bold = opts.bold ? "<w:b/><w:bCs/>" : "";
  const ital = opts.ital ? "<w:i/><w:iCs/>" : "";
  const caps = opts.caps ? "<w:caps/>" : "";
  return `<w:p><w:pPr>${style}${jc}${shade}${border}${spacing}</w:pPr><w:r><w:rPr><w:rFonts w:ascii="Roboto" w:hAnsi="Roboto"/>${bold}${ital}${caps}${color}${size}</w:rPr><w:t xml:space="preserve">${xml(text)}</w:t></w:r></w:p>`;
}

function bullet(text) {
  return `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:before="0" w:after="60"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Roboto" w:hAnsi="Roboto"/><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">${xml(text)}</w:t></w:r></w:p>`;
}

function table(rows, widths = [1100, 4200, 1600, 2400]) {
  const xmlRows = rows
    .map((row, idx) => {
      const fill = idx === 0 ? "6D64E8" : "F7F6FF";
      const color = idx === 0 ? "FFFFFF" : "111111";
      const bold = idx === 0 ? "<w:b/><w:bCs/>" : "";
      return `<w:tr>${row
        .map(
          (cell, i) =>
            `<w:tc><w:tcPr><w:tcW w:w="${widths[i] || 2200}" w:type="dxa"/><w:shd w:fill="${fill}" w:val="clear"/><w:tcBorders><w:top w:val="single" w:sz="6" w:color="FFFFFF"/><w:left w:val="single" w:sz="6" w:color="FFFFFF"/><w:bottom w:val="single" w:sz="6" w:color="FFFFFF"/><w:right w:val="single" w:sz="6" w:color="FFFFFF"/></w:tcBorders></w:tcPr><w:p><w:r><w:rPr><w:rFonts w:ascii="Roboto" w:hAnsi="Roboto"/>${bold}<w:color w:val="${color}"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">${xml(cell)}</w:t></w:r></w:p></w:tc>`,
        )
        .join("")}</w:tr>`;
    })
    .join("");
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLook w:firstRow="1" w:noHBand="0"/></w:tblPr>${xmlRows}</w:tbl>`;
}

function pageBreak() {
  return `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
}

const body = [];

body.push(p("BIOL 2402", { size: 28, bold: true, color: "6D64E8", caps: true, after: 0 }));
body.push(p("Chapter 13", { size: 44, bold: true, color: "6D64E8", after: 0 }));
body.push(p("Endocrine System", { size: 34, bold: true, color: "111111", after: 120 }));
body.push(p("Flipped Lecture Activities", { size: 26, bold: true, color: "FFFFFF", fill: "6D64E8", jc: "center", before: 180, after: 180 }));
body.push(p("Instructor Guide", { size: 24, bold: true, color: "111111", jc: "center", after: 120 }));
body.push(p("Lone Star College | Human Anatomy & Physiology II", { size: 18, color: "555555", jc: "center", after: 240 }));
summary.split(/\n\n+/).slice(0, 3).forEach((para) => body.push(p(para, { size: 20, border: "6D64E8" })));

body.push(pageBreak());
body.push(p("Activity Quick Index", { style: "Heading1", size: 30, bold: true, color: "6D64E8", after: 160 }));
body.push(
  table(
    [
      ["#", "Activity", "Time", "Format"],
      ...activities.map((a) => [String(a.number), a.title, a.duration, a.format]),
    ],
    [700, 4700, 1200, 2600],
  ),
);

body.push(pageBreak());
body.push(p("Instructor Activity Guide", { style: "Heading1", size: 30, bold: true, color: "6D64E8", after: 160 }));

for (const a of activities) {
  body.push(p(`${a.number}. ${a.title}`, { style: "Heading2", size: 26, bold: true, color: "FFFFFF", fill: "6D64E8", before: 220, after: 120 }));
  body.push(p(`Learning Objective(s): ${a.objective}`, { size: 19, bold: true, border: "F28C28" }));
  body.push(p(`Bloom: ${a.bloom}    |    Format: ${a.format}    |    Duration: ${a.duration}`, { size: 18, color: "444444", fill: "F7F6FF" }));
  body.push(p("Activity Prompt", { style: "Heading3", size: 22, bold: true, color: "6D64E8", after: 40 }));
  body.push(p(a.description, { size: 20 }));
  if (a.cases.length) {
    body.push(p("Cases", { style: "Heading3", size: 22, bold: true, color: "6D64E8", after: 40 }));
    a.cases.forEach((item) => body.push(bullet(item)));
  }
  if (a.key.length) {
    body.push(p("Instructor Key", { style: "Heading3", size: 22, bold: true, color: "6D64E8", after: 40 }));
    a.key.slice(0, 18).forEach((item) => body.push(bullet(item)));
  }
  if (a.concept) {
    body.push(p("Teaching Emphasis", { style: "Heading3", size: 22, bold: true, color: "6D64E8", after: 40 }));
    body.push(p(a.concept, { size: 20, fill: "FFF2CC", border: "F28C28" }));
  }
}

body.push(pageBreak());
body.push(p("Implementation Notes", { style: "Heading1", size: 30, bold: true, color: "6D64E8", after: 160 }));
[
  "Use arrows and sequence numbers for endocrine pathways: stimulus -> gland/cell -> hormone -> target -> response -> feedback.",
  "Ask students to distinguish made by from released by for pituitary activities.",
  "Require receptor location before students predict response speed.",
  "For clinical cases, ask students to locate the disrupted level before naming a disease pattern.",
].forEach((item) => body.push(bullet(item)));

const sectPr = `<w:sectPr><w:headerReference r:id="rId7" w:type="first"/><w:headerReference r:id="rId8" w:type="default"/><w:footerReference r:id="rId9" w:type="first"/><w:footerReference r:id="rId10" w:type="default"/><w:pgSz w:h="15840" w:w="12240" w:orient="portrait"/><w:pgMar w:bottom="1080" w:top="1080" w:left="1440" w:right="1440" w:header="0" w:footer="720"/><w:pgNumType w:start="1"/><w:titlePg w:val="1"/></w:sectPr>`;

const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml" xmlns:sl="http://schemas.openxmlformats.org/schemaLibrary/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:lc="http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:w16="http://schemas.microsoft.com/office/word/2018/wordml" xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex" xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"><w:body>${body.join("")}${sectPr}</w:body></w:document>`;

fs.writeFileSync(outXml, doc, "utf8");
console.log(outXml);
