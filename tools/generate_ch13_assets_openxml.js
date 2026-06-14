const fs = require("fs");
const path = require("path");

const root = "C:\\Users\\skint\\Desktop\\Flipping the AP Classroom";
const unit = path.join(root, "BIOL2402", "lecture_activities", "Unit_5");
const source = path.join(unit, "BIOL2402-CH13-fliiped_Activities.md");
const docxOut = path.join(unit, "BIOL2402-CH13-Endocrine_System-Instructor_Guide.docx");
const pptxOut = path.join(unit, "BIOL2402-CH13-Endocrine_System-Student_Slides.pptx");
const htmlOut = path.join(unit, "BIOL2402-CH13-Endocrine_System-Student_Website.html");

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

function html(text = "") {
  return String(text)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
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

function crc32(buf) {
  let c = ~0;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
  }
  return ~c >>> 0;
}

function dosDateTime(date = new Date()) {
  const time =
    (date.getHours() << 11) | (date.getMinutes() << 5) | Math.floor(date.getSeconds() / 2);
  const dosDate =
    ((date.getFullYear() - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate();
  return { time, dosDate };
}

function zip(files) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  const { time, dosDate } = dosDateTime();
  for (const file of files) {
    const name = Buffer.from(file.name.replace(/\\/g, "/"), "utf8");
    const data = Buffer.isBuffer(file.data) ? file.data : Buffer.from(file.data, "utf8");
    const crc = crc32(data);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(0, 8);
    local.writeUInt16LE(time, 10);
    local.writeUInt16LE(dosDate, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(name.length, 26);
    local.writeUInt16LE(0, 28);
    localParts.push(local, name, data);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt16LE(0, 10);
    central.writeUInt16LE(time, 12);
    central.writeUInt16LE(dosDate, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt16LE(0, 30);
    central.writeUInt16LE(0, 32);
    central.writeUInt16LE(0, 34);
    central.writeUInt16LE(0, 36);
    central.writeUInt32LE(0, 38);
    central.writeUInt32LE(offset, 42);
    centralParts.push(central, name);
    offset += local.length + name.length + data.length;
  }
  const centralSize = centralParts.reduce((n, b) => n + b.length, 0);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(0, 4);
  end.writeUInt16LE(0, 6);
  end.writeUInt16LE(files.length, 8);
  end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(centralSize, 12);
  end.writeUInt32LE(offset, 16);
  end.writeUInt16LE(0, 20);
  return Buffer.concat([...localParts, ...centralParts, end]);
}

function wp(text, style = "Normal") {
  const styleXml = style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : "";
  return `<w:p>${styleXml}<w:r><w:t xml:space="preserve">${xml(text)}</w:t></w:r></w:p>`;
}

function wpBullet(text) {
  return `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">${xml(text)}</w:t></w:r></w:p>`;
}

function wTable(rows) {
  const cells = rows
    .map(
      (row) =>
        `<w:tr>${row
          .map(
            (cell) =>
              `<w:tc><w:tcPr><w:tcW w:w="2200" w:type="dxa"/></w:tcPr>${wp(cell, "")}</w:tc>`,
          )
          .join("")}</w:tr>`,
    )
    .join("");
  return `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="6"/><w:left w:val="single" w:sz="6"/><w:bottom w:val="single" w:sz="6"/><w:right w:val="single" w:sz="6"/><w:insideH w:val="single" w:sz="6"/><w:insideV w:val="single" w:sz="6"/></w:tblBorders></w:tblPr>${cells}</w:tbl>`;
}

function makeDocx() {
  const body = [];
  body.push(wp("BIOL 2402 - Chapter 13: Endocrine System", "Title"));
  body.push(wp("Flipped Lecture Activities | Instructor Guide", "Subtitle"));
  body.push(wp("Lone Star College | Human Anatomy & Physiology II", "Normal"));
  body.push(wp("Executive Summary", "Heading1"));
  summary.split(/\n\n+/).forEach((p) => body.push(wp(p)));
  body.push(wp("Activity Quick Index", "Heading1"));
  body.push(
    wTable([
      ["#", "Activity", "Duration", "Format", "Bloom"],
      ...activities.map((a) => [String(a.number), a.title, a.duration, a.format, a.bloom]),
    ]),
  );
  body.push(wp("Instructor Activity Guide", "Heading1"));
  for (const a of activities) {
    body.push(wp(`${a.number}. ${a.title}`, "Heading2"));
    body.push(wp(`Learning Objective(s): ${a.objective}`));
    body.push(wp(`Bloom's Level(s): ${a.bloom}`));
    body.push(wp(`Format: ${a.format}`));
    body.push(wp(`Duration: ${a.duration}`));
    body.push(wp("Description", "Heading3"));
    body.push(wp(a.description));
    if (a.cases.length) {
      body.push(wp("Cases", "Heading3"));
      a.cases.forEach((item) => body.push(wpBullet(item)));
    }
    if (a.key.length) {
      body.push(wp("Instructor Key", "Heading3"));
      a.key.forEach((item) => body.push(wpBullet(item)));
    }
    if (a.concept) {
      body.push(wp("Teaching Emphasis", "Heading3"));
      body.push(wp(a.concept));
    }
  }
  body.push(wp("Implementation Notes", "Heading1"));
  body.push(
    wp(
      "Use this instructor guide as the answer-key and facilitation copy. Student-facing products remove detailed keys and emphasize prompts, pathways, and discussion structure.",
    ),
  );
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body.join("")}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr></w:body></w:document>`;
  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Aptos" w:hAnsi="Aptos"/><w:sz w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:rPr><w:b/><w:sz w:val="48"/><w:color w:val="111111"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:rPr><w:i/><w:sz w:val="28"/><w:color w:val="444444"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="32"/><w:color w:val="111111"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:rPr><w:b/><w:sz w:val="27"/><w:color w:val="222222"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:rPr><w:b/><w:sz w:val="23"/><w:color w:val="555555"/></w:rPr></w:style><w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr></w:style></w:styles>`;
  const numberingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
  const files = [
    { name: "[Content_Types].xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>` },
    { name: "_rels/.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>` },
    { name: "word/_rels/document.xml.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>` },
    { name: "word/document.xml", data: documentXml },
    { name: "word/styles.xml", data: stylesXml },
    { name: "word/numbering.xml", data: numberingXml },
    { name: "docProps/core.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>BIOL 2402 CH13 Endocrine System Instructor Guide</dc:title><dc:creator>OpenAI Codex</dc:creator><cp:lastModifiedBy>OpenAI Codex</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">${new Date().toISOString()}</dcterms:created></cp:coreProperties>` },
    { name: "docProps/app.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Word</Application></Properties>` },
  ];
  fs.writeFileSync(docxOut, zip(files));
}

const pptNS = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
const colors = ["D6FF37", "FF4FD8", "23D8FF", "FF8B2B", "8A5CFF"];
const emu = (pt) => Math.round(pt * 12700);

function txShape(id, text, x, y, w, h, fontSize, fill = "FFFFFF", bold = false) {
  const runs = String(text)
    .split(/\n/)
    .map(
      (line) =>
        `<a:p><a:r><a:rPr lang="en-US" sz="${Math.round(fontSize * 100)}"${bold ? ' b="1"' : ""}><a:solidFill><a:srgbClr val="080808"/></a:solidFill></a:rPr><a:t>${xml(line)}</a:t></a:r></a:p>`,
    )
    .join("");
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill><a:ln w="25400"><a:solidFill><a:srgbClr val="080808"/></a:solidFill></a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="152400" tIns="101600" rIns="152400" bIns="101600"/><a:lstStyle/>${runs}</p:txBody></p:sp>`;
}

function slideXml(shapes) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${pptNS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFDF4"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
}

function makePptx() {
  const slides = [];
  slides.push(
    slideXml(
      [
        txShape(2, "BIOL 2402", 38, 28, 165, 45, 20, "D6FF37", true),
        txShape(3, "CH13", 735, 28, 130, 45, 20, "FF4FD8", true),
        txShape(4, "Endocrine\nSystem", 64, 112, 730, 126, 44, "FF8B2B", true),
        txShape(5, "Student Flipped Lecture Activities", 94, 272, 680, 58, 25, "23D8FF", true),
        txShape(6, "Slow signals. Big effects. Feedback loops everywhere.", 124, 362, 650, 52, 20, "FFFFFF", true),
      ].join(""),
    ),
  );
  for (const a of activities) {
    const accent = colors[(a.number - 1) % colors.length];
    const desc = a.description.length > 330 ? `${a.description.slice(0, 327)}...` : a.description;
    const focusBase = a.concept || a.cases.slice(0, 2).join(" ") || "Build the pathway, label the parts, and explain the feedback.";
    const focus = focusBase.length > 230 ? `${focusBase.slice(0, 227)}...` : focusBase;
    slides.push(
      slideXml(
        [
          txShape(2, `Activity ${a.number}`, 34, 24, 155, 42, 18, accent, true),
          txShape(3, `${a.duration} | ${a.format}`, 605, 24, 320, 42, 15, "23D8FF", true),
          txShape(4, a.title, 52, 80, 835, 72, 30, "FFFFFF", true),
          txShape(5, `Objective: ${a.objective}`, 58, 174, 820, 62, 15, "FFFFFF", false),
          txShape(6, desc, 58, 255, 540, 148, 16, "FFFFFF", false),
          txShape(7, `Focus: ${focus}`, 628, 255, 250, 148, 16, accent, true),
          txShape(8, `Bloom: ${a.bloom}`, 58, 435, 360, 42, 15, "FF4FD8", true),
          txShape(9, "Paper, pens, diagrams, discussion.", 435, 435, 442, 42, 15, "D6FF37", true),
        ].join(""),
      ),
    );
  }
  slides.push(
    slideXml(
      [
        txShape(2, "Synthesis Check", 58, 58, 760, 88, 40, "D6FF37", true),
        txShape(3, "Can you locate the disrupted level?", 92, 180, 710, 64, 26, "FF8B2B", true),
        txShape(4, "Hormone synthesis -> release -> transport -> receptor -> target-cell signaling -> feedback control", 92, 280, 720, 84, 22, "FFFFFF", true),
        txShape(5, "Use this sequence on every endocrine case.", 240, 404, 480, 50, 20, "23D8FF", true),
      ].join(""),
    ),
  );

  const overrides = slides
    .map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`)
    .join("");
  const sldIds = slides
    .map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`)
    .join("");
  const presRels = [
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`,
    ...slides.map((_, i) => `<Relationship Id="rId${i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`),
  ].join("");
  const files = [
    { name: "[Content_Types].xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>${overrides}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>` },
    { name: "_rels/.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>` },
    { name: "ppt/presentation.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation ${pptNS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${sldIds}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000" type="screen16x9"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr></p:defaultTextStyle></p:presentation>` },
    { name: "ppt/_rels/presentation.xml.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels}</Relationships>` },
    { name: "ppt/slideMasters/slideMaster1.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster ${pptNS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>` },
    { name: "ppt/slideMasters/_rels/slideMaster1.xml.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>` },
    { name: "ppt/slideLayouts/slideLayout1.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout ${pptNS} type="blank" preserve="1"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>` },
    { name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>` },
    { name: "ppt/theme/theme1.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Neo Brutalist"><a:themeElements><a:clrScheme name="Neo"><a:dk1><a:srgbClr val="080808"/></a:dk1><a:lt1><a:srgbClr val="FFFDF4"/></a:lt1><a:dk2><a:srgbClr val="222222"/></a:dk2><a:lt2><a:srgbClr val="FFFFFF"/></a:lt2><a:accent1><a:srgbClr val="D6FF37"/></a:accent1><a:accent2><a:srgbClr val="FF4FD8"/></a:accent2><a:accent3><a:srgbClr val="23D8FF"/></a:accent3><a:accent4><a:srgbClr val="FF8B2B"/></a:accent4><a:accent5><a:srgbClr val="8A5CFF"/></a:accent5><a:accent6><a:srgbClr val="FFFFFF"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme><a:fontScheme name="Aptos"><a:majorFont><a:latin typeface="Aptos Display"/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/></a:minorFont></a:fontScheme><a:fmtScheme name="Neo"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>` },
    { name: "docProps/core.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>BIOL 2402 CH13 Endocrine System Student Slides</dc:title><dc:creator>OpenAI Codex</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${new Date().toISOString()}</dcterms:created></cp:coreProperties>` },
    { name: "docProps/app.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft PowerPoint</Application><Slides>${slides.length}</Slides></Properties>` },
    ...slides.flatMap((s, i) => [
      { name: `ppt/slides/slide${i + 1}.xml`, data: s },
      { name: `ppt/slides/_rels/slide${i + 1}.xml.rels`, data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>` },
    ]),
  ];
  fs.writeFileSync(pptxOut, zip(files));
}

function makeHtml() {
  const cards = activities
    .map((a) => {
      const keyPreview = a.concept || a.cases.slice(0, 2).join(" ") || "Create a pathway, compare examples, and prepare to explain your reasoning.";
      return `<article class="activity-card" id="activity-${a.number}" data-bloom="${html(a.bloom)}" data-format="${html(a.format)}">
  <div class="card-top"><span class="stamp">Activity ${a.number}</span><span class="duration">${html(a.duration)}</span></div>
  <h3>${html(a.title)}</h3>
  <p class="objective">${html(a.objective)}</p>
  <p>${html(a.description)}</p>
  <div class="meta"><span>${html(a.format)}</span><span>${html(a.bloom)}</span></div>
  <details><summary>Student focus</summary><p>${html(keyPreview)}</p></details>
</article>`;
    })
    .join("\n");
  const nav = activities.map((a) => `<a href="#activity-${a.number}">${a.number}</a>`).join("");
  const out = `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>BIOL 2402 CH13 Endocrine System | Student Activities</title>
  <style>
    :root { --ink:#080808; --paper:#fffdf4; --hot:#ff4fd8; --acid:#d6ff37; --cyan:#23d8ff; --orange:#ff8b2b; --violet:#8a5cff; }
    * { box-sizing:border-box; }
    body { margin:0; font-family:Arial, Helvetica, sans-serif; background:linear-gradient(90deg,rgba(0,0,0,.06) 1px,transparent 1px),linear-gradient(rgba(0,0,0,.06) 1px,transparent 1px),var(--paper); background-size:28px 28px; color:var(--ink); }
    header { min-height:78vh; padding:34px clamp(18px,5vw,68px); display:grid; align-content:center; border-bottom:5px solid var(--ink); background:linear-gradient(135deg,var(--acid) 0 34%,var(--cyan) 34% 68%,var(--hot) 68%); }
    .label,.stamp,.duration,.meta span,nav a { display:inline-flex; align-items:center; border:3px solid var(--ink); box-shadow:5px 5px 0 var(--ink); background:white; padding:8px 12px; font-weight:900; text-transform:uppercase; }
    h1 { max-width:980px; margin:28px 0 18px; font-size:clamp(48px,10vw,112px); line-height:.9; letter-spacing:0; text-transform:uppercase; }
    .subtitle { max-width:780px; border:4px solid var(--ink); background:white; box-shadow:9px 9px 0 var(--ink); padding:20px; font-size:clamp(18px,2.2vw,26px); font-weight:800; }
    nav { position:sticky; top:0; z-index:10; display:flex; gap:10px; overflow-x:auto; padding:14px; border-bottom:4px solid var(--ink); background:var(--paper); }
    nav a { min-width:42px; justify-content:center; color:var(--ink); text-decoration:none; box-shadow:3px 3px 0 var(--ink); background:var(--acid); }
    main { padding:clamp(18px,4vw,52px); }
    .intro { display:grid; grid-template-columns:repeat(auto-fit,minmax(240px,1fr)); gap:18px; margin-bottom:28px; }
    .panel,.activity-card { border:4px solid var(--ink); background:white; box-shadow:8px 8px 0 var(--ink); padding:18px; }
    .panel h2 { margin:0 0 10px; font-size:28px; }
    .activity-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(290px,1fr)); gap:24px; }
    .activity-card { box-shadow:9px 9px 0 var(--ink); transition:transform .16s ease, box-shadow .16s ease; }
    .activity-card:nth-child(5n+2) { background:#fff5a8; } .activity-card:nth-child(5n+3) { background:#dffcff; } .activity-card:nth-child(5n+4) { background:#ffe1f6; } .activity-card:nth-child(5n) { background:#e8ddff; }
    .activity-card:hover { transform:translate(-3px,-3px); box-shadow:13px 13px 0 var(--ink); }
    .card-top,.meta { display:flex; flex-wrap:wrap; gap:10px; justify-content:space-between; align-items:center; }
    .stamp { background:var(--orange); box-shadow:3px 3px 0 var(--ink); } .duration { background:var(--cyan); box-shadow:3px 3px 0 var(--ink); }
    .activity-card h3 { font-size:28px; line-height:1; margin:18px 0 12px; text-transform:uppercase; }
    .objective { font-weight:900; border-left:8px solid var(--ink); padding-left:12px; }
    .meta { justify-content:flex-start; margin:14px 0; } .meta span { background:var(--acid); box-shadow:3px 3px 0 var(--ink); font-size:12px; }
    details { border-top:3px solid var(--ink); padding-top:12px; font-weight:700; } summary { cursor:pointer; font-weight:900; }
    footer { margin-top:48px; border-top:5px solid var(--ink); padding:24px clamp(18px,4vw,52px); background:var(--ink); color:white; font-weight:800; }
    @media print { nav { position:static; flex-wrap:wrap; } header { min-height:auto; } .activity-card { break-inside:avoid; box-shadow:none; } }
  </style>
</head>
<body>
  <header><span class="label">BIOL 2402 | Chapter 13</span><h1>Endocrine System</h1><p class="subtitle">Student flipped lecture activities for hormone pathways, target cells, feedback loops, pituitary control, stress physiology, and endocrine disruption.</p></header>
  <nav aria-label="Activity navigation">${nav}</nav>
  <main>
    <section class="intro">
      <div class="panel"><h2>Session Flow</h2><p>Start with endocrine language, then move into hormone classes, receptors, feedback, gland pathways, stress responses, and clinical prediction.</p></div>
      <div class="panel"><h2>Materials</h2><p>Paper, pen or pencil, index cards, optional colored pencils, and pathway diagrams. No devices needed during class.</p></div>
      <div class="panel"><h2>Student Goal</h2><p>For every case, locate the stimulus, gland, hormone, target, response, and feedback signal.</p></div>
    </section>
    <section class="activity-grid">${cards}</section>
  </main>
  <footer>BIOL 2402 - Human Anatomy & Physiology II | CH13 Endocrine System | Student Version</footer>
</body>
</html>`;
  fs.writeFileSync(htmlOut, out, "utf8");
}

makeDocx();
makePptx();
makeHtml();

console.log("Created:");
console.log(docxOut);
console.log(pptxOut);
console.log(htmlOut);
