// Renders the Word document «Обоснование темпов роста показателей бизнес-плана на 2027 год» from the content JSON
// of scripts/doc_content.py: landscape A4, Times New Roman, a table per section, the registry as an appendix.
// usage: node scripts/docx/render.js <content.json> <out.docx>
"use strict";
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, Footer, PageNumber, AlignmentType, HeadingLevel,
  WidthType, BorderStyle, ShadingType, PageOrientation, TableLayoutType, VerticalAlign,
} = require("docx");
const fs = require("fs");

const [src, out] = process.argv.slice(2);
if (!src || !out) {
  console.error("usage: node render.js <content.json> <out.docx>");
  process.exit(2);
}
const doc = JSON.parse(fs.readFileSync(src, "utf8"));

const FONT = "Times New Roman";
const LINE = 312; // 1.3 lines: the same on every paragraph of the document
const TABLE_FONT = 20; // half-points: 10 pt in the tables
const safe = (value) => (value === undefined || value === null || String(value) === "NaN" ? "" : String(value));
const run = (text, size, bold = false) => new TextRun({ text: safe(text), font: FONT, size, color: "000000", bold });

const text = (value, opts = {}) => new Paragraph({
  alignment: opts.align, indent: opts.indent, keepNext: opts.keepNext,
  spacing: { line: LINE, before: opts.before || 0, after: opts.after || 0 },
  heading: opts.heading,
  children: [run(value, opts.size || 24, !!opts.bold)],
});

const BORDER = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
const BORDERS = { top: BORDER, bottom: BORDER, left: BORDER, right: BORDER, insideHorizontal: BORDER, insideVertical: BORDER };
const NO_BORDERS = Object.fromEntries(["top", "bottom", "left", "right", "insideHorizontal", "insideVertical"]
  .map((side) => [side, { style: BorderStyle.NONE, size: 0, color: "FFFFFF" }]));
const MARGIN = { top: 40, bottom: 40, left: 80, right: 80 };

// A table with a repeated header row; `center` and `right` are the sets of the columns with that alignment.
function table(cols, rows, widths, center, right) {
  const align = (i) => (right.has(i) ? AlignmentType.RIGHT : center.has(i) ? AlignmentType.CENTER : AlignmentType.LEFT);
  const cell = (value, i, extra = {}) => new TableCell({
    width: { size: widths[i], type: WidthType.PERCENTAGE }, margins: MARGIN, verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ alignment: align(i), spacing: { line: LINE }, children: [run(value, TABLE_FONT, extra.bold)] })],
    ...(extra.shading ? { shading: { type: ShadingType.CLEAR, fill: "E7E6E6", color: "auto" } } : {}),
  });
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE }, layout: TableLayoutType.FIXED, borders: BORDERS,
    rows: [
      new TableRow({ tableHeader: true, cantSplit: true, children: cols.map((c, i) => cell(c, i, { shading: true, bold: true })) }),
      ...rows.map((r) => new TableRow({
        cantSplit: true,
        children: r.cells.map((c, i) => (r.sub && i === 1 ? new TableCell({  // a sub-row: the label steps to the right
          width: { size: widths[i], type: WidthType.PERCENTAGE }, margins: MARGIN, verticalAlign: VerticalAlign.CENTER,
          children: [new Paragraph({ alignment: AlignmentType.LEFT, indent: { left: 227 }, spacing: { line: LINE },
            children: [run(c, TABLE_FONT, !!r.bold)] })],
        }) : cell(c, i, { bold: r.bold }))),
      })),
    ],
  });
}

const children = [
  text(doc.title, { align: AlignmentType.CENTER, size: 32, bold: true, after: 120 }),
  text(doc.subtitle, { align: AlignmentType.CENTER, after: 240 }),
];
const body = (value, opts = {}) => text(value, { align: AlignmentType.JUSTIFIED, indent: { firstLine: 720 }, ...opts });
for (const p of doc.intro) children.push(body(p, { after: 120 }));
for (const s of doc.sections) {
  children.push(text(s.title, { heading: HeadingLevel.HEADING_1, size: 26, bold: true, before: 360, after: 120, keepNext: true }));
  for (const p of s.parts) {
    // with the text column: 7 columns; a table explained by a paragraph after it: 6 columns
    const widths = p.table && p.table.cols.length === 6 ? [5, 40, 9, 16, 16, 14] : [4, 24, 7, 8, 8, 10, 39];
    children.push(p.table ? table(p.table.cols, p.table.rows, widths, new Set([0, 2]), new Set([3, 4, 5]))
      : body(p.paragraph, { before: 120, after: 120 }));
  }
}
children.push(text(doc.appendix.title, { heading: HeadingLevel.HEADING_1, size: 26, bold: true, before: 360, after: 120, keepNext: true }));
children.push(table(doc.appendix.cols, doc.appendix.rows, [3, 23, 8, 7, 7, 6, 6, 21, 19], new Set([0, 2, 6]), new Set([3, 4, 5])));
children.push(text(doc.notes.title, { heading: HeadingLevel.HEADING_1, size: 26, bold: true, before: 360, after: 120, keepNext: true }));
children.push(body(doc.notes.intro, { after: 120 }));
doc.notes.items.forEach((item, i) => children.push(body(`${i + 1}) ${item}`, { after: 120 })));
// signatures: a borderless table (no tab stops)
children.push(new Table({
  width: { size: 100, type: WidthType.PERCENTAGE }, layout: TableLayoutType.FIXED, borders: NO_BORDERS,
  rows: doc.signatures.map(([role, name]) => new TableRow({
    cantSplit: true,
    children: [["", 30], [role, 27], ["______________________", 22], [name, 21]].map(([value, width], i) => new TableCell({
      width: { size: width, type: WidthType.PERCENTAGE }, verticalAlign: VerticalAlign.BOTTOM,
      margins: { top: 0, bottom: 0, left: 80, right: 80 },
      children: [new Paragraph({ alignment: i === 2 ? AlignmentType.CENTER : AlignmentType.LEFT, spacing: { line: LINE, before: 360 },
        children: [run(value, 24)] })],
    })),
  })),
}));

const document = new Document({
  creator: "bp_build",
  title: doc.title,
  styles: {
    default: {
      document: { run: { font: FONT, size: 24, color: "000000" }, paragraph: { spacing: { line: LINE } } },
      heading1: { run: { font: FONT, size: 26, bold: true, color: "000000" }, paragraph: { spacing: { line: LINE } } },
    },
  },
  sections: [{
    properties: {
      page: { // A4 landscape: the library swaps width and height itself
        size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE },
        margin: { top: 1134, bottom: 1134, left: 1134, right: 850 },
      },
    },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { line: LINE },
      children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 20, color: "000000" })] })] }) },
    children,
  }],
});

Packer.toBuffer(document).then((buffer) => {
  fs.writeFileSync(out, buffer);
  console.log(`saved ${out}: ${doc.sections.length} sections, ${doc.appendix.rows.length} registry rows`);
});
