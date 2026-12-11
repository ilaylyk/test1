"use strict";

// Renders the plan model (plan_content.js) to a DOCX document with docx-js.
// Layout follows the Belarusian official style of the two reference plans:
// Times New Roman, single line spacing, four-column tables.

const {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  HeadingLevel,
  LineRuleType,
  PageNumber,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
} = require("docx");

const FONT = "Times New Roman";
const BODY_SIZE = 28; // 14 pt
const TABLE_SIZE = 24; // 12 pt
const BLACK = "000000";

// A4 with the margins usual for Belarusian organisational documents.
const PAGE = Object.freeze({ width: 11906, height: 16838 });
const MARGIN = Object.freeze({ top: 1134, bottom: 1134, left: 1701, right: 851 });
const TEXT_WIDTH = PAGE.width - MARGIN.left - MARGIN.right; // 9354 twips

// Table grid: No. | Name of the event | Due date | Responsible. The last column
// is wide enough for "Ведущий экономист" to stay on one line.
const COLUMNS = Object.freeze([567, 4535, 1701, 2551]);
const STAMP_COLUMNS = Object.freeze([3742, 5612]); // left slot for "agreed" stamp, right slot for "approved"

const LINE = Object.freeze({ style: BorderStyle.SINGLE, size: 4, color: BLACK });
const NO_LINE = Object.freeze({ style: BorderStyle.NONE, size: 0, color: "FFFFFF" });
const GRID_BORDERS = Object.freeze({
  top: LINE,
  bottom: LINE,
  left: LINE,
  right: LINE,
  insideHorizontal: LINE,
  insideVertical: LINE,
});
const NO_BORDERS = Object.freeze({
  top: NO_LINE,
  bottom: NO_LINE,
  left: NO_LINE,
  right: NO_LINE,
  insideHorizontal: NO_LINE,
  insideVertical: NO_LINE,
});
const CELL_MARGINS = Object.freeze({ top: 57, bottom: 57, left: 85, right: 85 });
const NO_MARGINS = Object.freeze({ top: 0, bottom: 0, left: 0, right: 0 });

const SINGLE = Object.freeze({ line: 240, lineRule: LineRuleType.AUTO, before: 0, after: 0 });

/** Guard against literal undefined/null/NaN reaching the document. */
function safeText(value, placeholder = "___") {
  if (value === undefined || value === null || String(value).trim() === "" || String(value) === "NaN") {
    return placeholder;
  }
  return String(value);
}

function run(text, { size = BODY_SIZE, bold = false, underline = false } = {}) {
  return new TextRun({
    text: safeText(text),
    font: FONT,
    size,
    bold,
    color: BLACK,
    ...(underline ? { underline: { type: UnderlineType.SINGLE } } : {}),
  });
}

/** Underlined blank used for a signature or a date. Built without safeText, which treats blanks as empty. */
function blank(length) {
  return new TextRun({
    text: " ".repeat(length),
    font: FONT,
    size: BODY_SIZE,
    color: BLACK,
    underline: { type: UnderlineType.SINGLE },
  });
}

function para(children, { align = AlignmentType.JUSTIFIED, indent = 709, before = 0, after = 0, keepNext = false } = {}) {
  return new Paragraph({
    alignment: align,
    indent: indent === 0 ? undefined : { firstLine: indent },
    keepNext,
    spacing: { ...SINGLE, before, after },
    children,
  });
}

function heading(text, level) {
  const centered = level === HeadingLevel.HEADING_1;
  return new Paragraph({
    heading: level,
    alignment: centered ? AlignmentType.CENTER : AlignmentType.LEFT,
    keepNext: true,
    spacing: { ...SINGLE, before: 240, after: 120 },
    children: [run(text, { bold: true })],
  });
}

function cell(lines, column, { centered = false } = {}) {
  const paragraphs = lines.map(
    (line, index) =>
      new Paragraph({
        alignment: centered ? AlignmentType.CENTER : AlignmentType.LEFT,
        spacing: { ...SINGLE, after: index === lines.length - 1 ? 0 : 40 },
        children: [run(line, { size: TABLE_SIZE })],
      }),
  );
  return new TableCell({
    children: paragraphs,
    width: { size: COLUMNS[column], type: WidthType.DXA },
    margins: CELL_MARGINS,
  });
}

function headerRow() {
  const titles = ["№ п/п", "Наименование мероприятия", "Срок исполнения", "Ответственный за исполнение"];
  return new TableRow({
    tableHeader: true,
    cantSplit: true,
    children: titles.map((title, column) => cell([title], column, { centered: true })),
  });
}

function eventRow({ number, name, term, responsible, split }) {
  // Tall rows are allowed to break across pages, otherwise a long row would
  // push a whole page worth of white space in front of it.
  return new TableRow({
    cantSplit: !split,
    children: [cell([String(number)], 0, { centered: true }), cell(name, 1), cell([term], 2), cell(responsible, 3)],
  });
}

function table(rows) {
  return new Table({
    width: { size: TEXT_WIDTH, type: WidthType.DXA },
    columnWidths: [...COLUMNS],
    layout: TableLayoutType.FIXED,
    borders: GRID_BORDERS,
    rows: [headerRow(), ...rows.map(eventRow)],
  });
}

/** "Approved" stamp in the right slot and, when given, "agreed" stamp in the left one. */
function stampTable({ approver, agreed }) {
  const stamp = (title, position, name) => [
    para([run(title)], { align: AlignmentType.LEFT, indent: 0, after: 40 }),
    para([run(position)], { align: AlignmentType.LEFT, indent: 0, after: 200 }),
    para([blank(16), run(` ${name}`)], { align: AlignmentType.LEFT, indent: 0 }),
    para([run("«"), blank(3), run("» "), blank(16), run(" 20"), blank(2), run(" г.")], { align: AlignmentType.LEFT, indent: 0 }),
  ];
  const slot = (lines, column) =>
    new TableCell({
      children: lines.length > 0 ? lines : [para([], { align: AlignmentType.LEFT, indent: 0 })],
      width: { size: STAMP_COLUMNS[column], type: WidthType.DXA },
      margins: NO_MARGINS,
    });

  return new Table({
    width: { size: TEXT_WIDTH, type: WidthType.DXA },
    columnWidths: [...STAMP_COLUMNS],
    layout: TableLayoutType.FIXED,
    borders: NO_BORDERS,
    rows: [
      new TableRow({
        cantSplit: true,
        children: [
          slot(agreed ? stamp("СОГЛАСОВАНО", agreed.position, agreed.name) : [], 0),
          slot(stamp("УТВЕРЖДАЮ", approver.position, approver.name), 1),
        ],
      }),
    ],
  });
}

/**
 * Assemble the document.
 *
 * @param {object} plan model returned by buildPlan()
 * @param {object} [options]
 * @param {{position: string, name: string}} [options.agreed] optional "agreed" stamp
 * @returns {Document}
 */
function renderPlan(plan, { agreed } = {}) {
  const children = [
    stampTable({ approver: plan.approver, agreed }),
    ...plan.titleLines.map((line, index, lines) =>
      para([run(line, { bold: true })], {
        align: AlignmentType.CENTER,
        indent: 0,
        before: index === 0 ? 360 : 0,
        after: index === lines.length - 1 ? 240 : 0,
      }),
    ),
    para([run("План разработан на основе:", { bold: true })], { indent: 0 }),
    ...plan.basis.map((item) => para([run(item)])),
  ];

  const [goals, ...rest] = plan.sections;
  children.push(
    heading(`${goals.number}. ${goals.title}`, HeadingLevel.HEADING_1),
    heading("ЦЕЛЬ", HeadingLevel.HEADING_2),
    ...plan.purpose.map((item) => para([run(item)])),
    heading("ОСНОВНЫЕ ЗАДАЧИ", HeadingLevel.HEADING_2),
    para([run("(подп. 2.3 п. 2 Директивы № 12 применительно к трудовому коллективу филиала)")], { indent: 0, after: 40, keepNext: true }),
    ...plan.tasks.map((item) => para([run(item)])),
    heading("ПРИНЦИПЫ ОРГАНИЗАЦИИ ИДЕОЛОГИЧЕСКОЙ РАБОТЫ", HeadingLevel.HEADING_2),
    para([run("(подп. 2.4 п. 2 Директивы № 12)")], { indent: 0, after: 40, keepNext: true }),
    ...plan.principles.map((item) => para([run(item)])),
  );

  for (const section of rest) {
    children.push(heading(`${section.number}. ${section.title}`, HeadingLevel.HEADING_1), table(section.rows));
  }

  children.push(
    para([run(plan.signer.position), blank(16), run(` ${plan.signer.name}`)], {
      align: AlignmentType.LEFT,
      indent: 0,
      before: 480,
    }),
  );

  // File properties: viewers and Word show them instead of guessing from the first heading.
  const doc = new Document({
    title: plan.title,
    subject: "План идеологической работы",
    creator: plan.branch,
    lastModifiedBy: plan.branch,
    description: "",
    keywords: "",
    styles: {
      default: {
        document: {
          run: { font: FONT, size: BODY_SIZE, color: BLACK },
          paragraph: { spacing: { ...SINGLE } },
        },
        heading1: {
          run: { font: FONT, size: BODY_SIZE, bold: true, color: BLACK },
          paragraph: { alignment: AlignmentType.CENTER, spacing: { ...SINGLE, before: 240, after: 120 } },
        },
        heading2: {
          run: { font: FONT, size: BODY_SIZE, bold: true, color: BLACK },
          paragraph: { alignment: AlignmentType.LEFT, spacing: { ...SINGLE, before: 240, after: 120 } },
        },
      },
    },
    sections: [
      {
        properties: { page: { size: { ...PAGE }, margin: { ...MARGIN } } },
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: TABLE_SIZE, color: BLACK })],
              }),
            ],
          }),
        },
        children,
      },
    ],
  });
  return doc;
}

/** Serialize the document to a Node buffer. */
async function planToBuffer(plan, options) {
  return Packer.toBuffer(renderPlan(plan, options));
}

module.exports = {
  COLUMNS,
  FONT,
  TEXT_WIDTH,
  renderPlan,
  planToBuffer,
  safeText,
};
