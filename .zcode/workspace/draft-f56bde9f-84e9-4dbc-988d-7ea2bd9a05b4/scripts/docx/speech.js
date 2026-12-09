// Renders the speech for the defence of the business plan from the content JSON of scripts/speech_doc.py:
// A4 portrait, Times New Roman, two pages; the figures marked «⟦…⟧» in the text are set in bold.
// usage: node scripts/docx/speech.js <content.json> <out.docx>
"use strict";
const { Document, Packer, Paragraph, TextRun, Footer, PageNumber, AlignmentType, HeadingLevel } = require("docx");
const fs = require("fs");

const [src, out] = process.argv.slice(2);
if (!src || !out) {
  console.error("usage: node speech.js <content.json> <out.docx>");
  process.exit(2);
}
const doc = JSON.parse(fs.readFileSync(src, "utf8"));

const FONT = "Times New Roman";
const LINE = 312; // 1.3 lines: the same on every paragraph of the document
const BLACK = "000000";
const GREY = "666666";
const MARKED = new RegExp("(\u27e6[^\u27e7]*\u27e7)"); // ⟦17 775⟧: a figure to read out

const run = (text, size, opts = {}) => new TextRun({ text, font: FONT, size, color: opts.color || BLACK, bold: !!opts.bold });

// «… ⟦17 775⟧ тыс. руб. …» → runs with the figures in bold
function marked(text, size) {
  return text.split(MARKED).filter((part) => part !== "").map((part) => (part.startsWith("\u27e6")
    ? run(part.slice(1, -1), size, { bold: true }) : run(part, size)));
}

const para = (opts) => new Paragraph({
  alignment: opts.align, heading: opts.heading, keepNext: opts.keepNext,
  spacing: { line: LINE, before: opts.before || 0, after: opts.after || 0 },
  children: opts.children,
});

const children = [
  para({ align: AlignmentType.CENTER, after: 60, children: [run(doc.title, 32, { bold: true })] }),
  para({ align: AlignmentType.CENTER, after: 40, children: [run(doc.subtitle, 21, { color: GREY })] }),
  para({ align: AlignmentType.CENTER, after: 160, children: [run(doc.note, 21, { color: GREY })] }),
];
// compact gaps: the speech is written for two pages, a few free lines stay in reserve at the end
for (const block of doc.blocks) {
  children.push(para({ heading: HeadingLevel.HEADING_1, keepNext: true, before: 160, after: 60, children: [run(block.h, 26, { bold: true })] }));
  for (const part of block.parts) children.push(para({ after: 60, children: marked(part, 24) }));
}

const document = new Document({
  creator: "bp_build",
  title: doc.title,
  styles: {
    default: {
      document: { run: { font: FONT, size: 24, color: BLACK }, paragraph: { spacing: { line: LINE } } },
      heading1: { run: { font: FONT, size: 26, bold: true, color: BLACK }, paragraph: { spacing: { line: LINE } } },
    },
  },
  sections: [{
    properties: {
      page: { // A4 portrait; margins of 1.8–2.3 cm leave room for the two pages
        size: { width: 11906, height: 16838 },
        margin: { top: 1020, bottom: 1020, left: 1304, right: 1020 },
      },
    },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { line: LINE },
      children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 20, color: GREY })] })] }) },
    children,
  }],
});

Packer.toBuffer(document).then((buffer) => {
  fs.writeFileSync(out, buffer);
  console.log(`saved ${out}: ${doc.blocks.length} blocks, ${doc.words} words, about ${doc.minutes} minutes`);
});
