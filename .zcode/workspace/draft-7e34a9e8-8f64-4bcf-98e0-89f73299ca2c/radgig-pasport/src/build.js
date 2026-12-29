"use strict";

// Renders the filled passport: fixed form text + the value layer resolved against answers.
//
// Two modes:
//   draft – everything typed into the form is highlighted: yellow for the draft wording,
//           magenta for data taken from public sources, red [n] for data still to be provided;
//   final – no highlighting, and the build fails if any token is left unresolved.

const {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  LineRuleType,
  PageNumber,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
} = require("docx");

const { Resolver, STATUS } = require("./template");
const { ATTACHMENT_LINES, COLS, FORM_WIDTH_PT, HEADERS, HEADER_LINES, LABELS, ROW_LABELS, TITLE } = require("./form");
const { renderQuestions } = require("./questions");

const FONT = "Times New Roman";
const BODY = 24; // 12 pt, body text of the form
const SMALL = 20; // 10 pt, table text of the form
const INDENT = 709; // 1.25 cm first-line indent of the numbered items
const NUMBER_WIDTH = 400; // hanging indent under the "12. " number of a numbered value line
const PAGE = Object.freeze({ width: 11906, height: 16838 });
const MARGIN = Object.freeze({ top: 1134, bottom: 1134, left: 1417, right: 1134, footer: 567 }); // 20/20/25/20 mm
const TEXT_WIDTH = PAGE.width - MARGIN.left - MARGIN.right; // 9355 twips; the form table is 468.4 pt wide
const HEADER_BLOCK_WIDTH = 5000; // width of the right-aligned "Приложение 11" block
const FOOTNOTE_RULE_WIDTH = 3400; // width of the rule above the footnote to item 4
const AFTER_TABLE = 120; // 6 pt before the paragraph that follows a table
const KEEP_TOGETHER_ROWS = 7; // tables with at most this many rows are never split between pages

const LINE = Object.freeze({ style: BorderStyle.SINGLE, size: 4, color: "000000" });
const NO_LINE = Object.freeze({ style: BorderStyle.NONE, size: 0, color: "FFFFFF" });
const GRID = Object.freeze({ top: LINE, bottom: LINE, left: LINE, right: LINE });
const BLANK = Object.freeze({ top: NO_LINE, bottom: NO_LINE, left: NO_LINE, right: NO_LINE });
const TABLE_BORDERS = Object.freeze({ ...GRID, insideHorizontal: LINE, insideVertical: LINE });
const NO_BORDERS = Object.freeze({ ...BLANK, insideHorizontal: NO_LINE, insideVertical: NO_LINE });
// Side padding is as narrow as in the blank form: the header cells are only 55–78 pt wide,
// and a wider padding breaks words such as "Численность" and "Радионуклидный" in two.
const CELL_MARGINS = Object.freeze({ top: 40, bottom: 40, left: 34, right: 34 });
const TIGHT_MARGINS = Object.freeze({ top: 0, bottom: 0, left: 57, right: 57 });
const SIGNATURE_SPACE = 260; // 13 pt of free space above a signature rule

const MARK = Object.freeze({ DRAFT: "draft", FINAL: "final" });
const HIGHLIGHT = Object.freeze({
  [STATUS.TEXT]: "yellow",
  [STATUS.ANSWERED]: "yellow",
  [STATUS.ASSUMED]: "magenta",
  [STATUS.MISSING]: "red",
});

const ALIGN = Object.freeze({
  left: AlignmentType.LEFT,
  center: AlignmentType.CENTER,
  right: AlignmentType.RIGHT,
  justify: AlignmentType.JUSTIFIED,
});

const OPTIONAL_LINE = /^\{\{\s*([A-Za-z0-9_]+)\s*\}\}$/;

const sum = (values) => values.reduce((total, value) => total + value, 0);
const ptToTwips = (pt) => Math.round((pt * TEXT_WIDTH) / FORM_WIDTH_PT);

// Twips for the columns of a form table; the last one absorbs the rounding so the total is exact.
function columnWidths(cols) {
  const widths = cols.map(ptToTwips);
  widths[widths.length - 1] += TEXT_WIDTH - sum(widths);
  return widths;
}

function formRun(text, { size = BODY, bold = false } = {}) {
  return new TextRun({ text, font: FONT, size, bold, color: "000000" });
}

function valueRun(text, { size, highlight, bold = false }) {
  return new TextRun({ text, font: FONT, size, bold, color: "000000", highlight });
}

// Resolver segments -> runs honouring the current mode.
function runsFrom(segments, { size, mark, bold = false }) {
  const runs = [];
  for (const segment of segments || []) {
    if (segment.kind === STATUS.MISSING) {
      if (mark === MARK.DRAFT) {
        runs.push(valueRun(`[${segment.n}]`, { size, highlight: HIGHLIGHT[STATUS.MISSING] }));
      }
      continue;
    }
    const highlight = mark === MARK.DRAFT ? HIGHLIGHT[segment.kind] : undefined;
    runs.push(valueRun(segment.text, { size, highlight, bold }));
    if (segment.kind === STATUS.ASSUMED && mark === MARK.DRAFT) {
      runs.push(valueRun(` [${segment.n}]`, { size, highlight: HIGHLIGHT[STATUS.MISSING] }));
    }
  }
  return runs.length > 0 ? runs : [formRun("", { size })];
}

function paragraph(children, { align = ALIGN.justify, firstLine, left, right, hanging, before = 0, after = 0, line = 240, lineRule = LineRuleType.AUTO, keepNext, border } = {}) {
  const hasIndent = Boolean(firstLine || left || right || hanging);
  return new Paragraph({
    alignment: align,
    indent: hasIndent ? { firstLine, left, right, hanging } : undefined,
    spacing: { line, lineRule, before, after },
    // `undefined` (not `false`) lets a TableRow set keep-with-next on the cell paragraphs.
    keepNext: keepNext || undefined,
    border,
    children,
  });
}

// Builds one table row.
//
// Cell specs: a form cell ({form: true, text}), a value template (a string or {text, ...}),
// or a rule of the layout tables ({line: true, text?}). `resolved` holds the segments per cell.
function tableRow(specs, resolved, { widths, mark, isHeader = false, borders = GRID, margins = CELL_MARGINS, header = false, keepNext = false }) {
  let startCol = 0;
  const children = specs.map((spec, index) => {
    const options = typeof spec === "string" ? { text: spec } : spec;
    const isForm = options.form === true;
    const isRule = options.line === true;
    const span = options.span || 1;
    const size = options.size || SMALL;
    const content = isForm
      ? [formRun(options.text, { size, bold: Boolean(options.bold) })]
      : runsFrom(resolved && resolved[index], { size, mark });
    const align = options.align
      ? ALIGN[options.align]
      : isHeader || (isForm && options.align !== "left")
      ? ALIGN.center
      : ALIGN.left;
    const valign = options.valign === "bottom" ? VerticalAlign.BOTTOM : isHeader ? VerticalAlign.CENTER : VerticalAlign.TOP;
    const cell = new TableCell({
      width: { size: sum(widths.slice(startCol, startCol + span)), type: WidthType.DXA },
      columnSpan: span > 1 ? span : undefined,
      rowSpan: options.rowSpan,
      verticalAlign: valign,
      margins,
      borders: { top: borders.top, left: borders.left, right: borders.right, bottom: isRule ? LINE : borders.bottom },
      children: [paragraph(content, { align, before: isRule ? SIGNATURE_SPACE : 0 })],
    });
    startCol += span;
    return cell;
  });
  return new TableRow({ tableHeader: header || undefined, cantSplit: true, keepNext: keepNext || undefined, children });
}

// Borderless table used for the approval stamp and the signature block; its rows never split.
function layoutTable({ widths, rows, resolved, mark, align }) {
  return new Table({
    width: { size: sum(widths), type: WidthType.DXA },
    columnWidths: widths,
    layout: TableLayoutType.FIXED,
    alignment: align,
    borders: NO_BORDERS,
    rows: rows.map((specs, index) =>
      tableRow(specs, resolved[index], { widths, mark, borders: BLANK, margins: TIGHT_MARGINS, keepNext: index < rows.length - 1 }),
    ),
  });
}

async function buildDocument(data, { mark = MARK.DRAFT } = {}) {
  const values = data.values;
  const resolver = new Resolver(data.questions, data.answers, {
    numbering: (data.meta && data.meta.numbering) || [],
    final: mark === MARK.FINAL,
  });
  const body = [];
  const state = { afterTable: false, gap: 0 };

  // Only paragraphs and tables may enter the body: a stray value would be dropped silently.
  const add = (...elements) => {
    elements.forEach((element) => {
      if (!(element instanceof Paragraph) && !(element instanceof Table)) {
        throw new TypeError(`Only Paragraph and Table may be added to the body, got ${typeof element}`);
      }
    });
    body.push(...elements);
    state.afterTable = false;
  };
  const addTable = (table, gap = AFTER_TABLE) => {
    body.push(table);
    state.afterTable = true;
    state.gap = gap;
  };
  const gapBefore = () => (state.afterTable ? state.gap : 0);

  // Numbered item of the form: the verbatim label.
  const item = (label, { keepNext = false } = {}) => {
    add(paragraph([formRun(label)], { firstLine: INDENT, before: gapBefore(), keepNext }));
  };
  // Typed value on its own paragraph(s) under the label.
  //
  // A line that is a single token ("{{plan}}") is an optional line: it disappears from the
  // final document while the question is unanswered, and an answer given as a list expands
  // into one line per element.
  const value = (template, { numbered = false } = {}) => {
    const before = gapBefore();
    const lines = [];
    for (const line of Array.isArray(template) ? template : [template]) {
      const optional = typeof line === "string" ? line.match(OPTIONAL_LINE) : null;
      const answer = optional ? data.answers[optional[1]] : undefined;
      if (optional && mark === MARK.FINAL && answer === undefined) {
        continue;
      }
      if (optional && Array.isArray(answer)) {
        answer.forEach((element) => lines.push(String(element)));
      } else {
        lines.push(line);
      }
    }
    lines.forEach((line, index) => {
      // Numbered lines hang: the first one starts at the item indent, the rest under the text.
      const indent = numbered ? { left: INDENT + NUMBER_WIDTH, hanging: NUMBER_WIDTH } : { firstLine: INDENT };
      const prefix = numbered ? [formRun(`${index + 1}. `)] : [];
      const runs = runsFrom(resolver.segments(line), { size: BODY, mark });
      add(paragraph([...prefix, ...runs], { ...indent, before: index === 0 ? before : 0 }));
    });
  };
  // Typed value on the same line as the label; `tail` is the punctuation the form prints after the blank.
  const inline = (label, template, tail = "") => {
    const runs = runsFrom(resolver.segments(template || ""), { size: BODY, mark });
    add(paragraph([formRun(label), ...runs, ...(tail ? [formRun(tail)] : [])], { firstLine: INDENT, before: gapBefore() }));
  };
  const table = (name, bodyRows, gap = AFTER_TABLE) => {
    const widths = columnWidths(COLS[name]);
    const resolvedRows = (Array.isArray(bodyRows) ? bodyRows : [bodyRows]).flatMap((rowSpec) => {
      const specs = Array.isArray(rowSpec) ? rowSpec : rowSpec.cells;
      // Form cells carry fixed text, so only value cells are handed to the resolver.
      const templates = specs.map((spec) => (typeof spec === "string" ? spec : spec.form ? "" : spec.text || ""));
      return resolver.rowsFor(templates, Array.isArray(rowSpec) ? undefined : rowSpec.repeat).map((segments) => ({
        specs,
        segments,
      }));
    });
    // A short table is kept on one page: every row but the last stays with the next one.
    const keep = HEADERS[name].length + resolvedRows.length <= KEEP_TOGETHER_ROWS;
    const headerRows = HEADERS[name].map((specs) => tableRow(specs, null, { widths, mark, isHeader: true, header: true, keepNext: keep }));
    const rows = resolvedRows.map(({ specs, segments }, index) =>
      tableRow(specs, segments, { widths, mark, keepNext: keep && index < resolvedRows.length - 1 }),
    );
    addTable(
      new Table({
        width: { size: TEXT_WIDTH, type: WidthType.DXA },
        columnWidths: widths,
        layout: TableLayoutType.FIXED,
        alignment: AlignmentType.CENTER,
        borders: TABLE_BORDERS,
        rows: [...headerRows, ...rows],
      }),
      gap,
    );
  };
  // One merged data row carrying a sentence.
  const note = (name, template) => table(name, [[{ text: template, span: COLS[name].length }]]);
  // A table filled with real rows when answered with a list, otherwise a merged "nothing" row.
  const tableOrNote = (name, answer, rowTemplate, sentence) =>
    Array.isArray(answer) && answer.length > 0 ? table(name, [rowTemplate]) : note(name, sentence);

  // ---- Appendix reference and the approval stamp --------------------------------------
  HEADER_LINES.forEach((line) => add(paragraph([formRun(line)], { align: ALIGN.center, left: TEXT_WIDTH - HEADER_BLOCK_WIDTH })));
  add(paragraph([formRun("Форма")], { align: ALIGN.right, before: 240, after: 240 }));

  const stamp = values.stamp;
  addTable(
    layoutTable({
      widths: [2400, 3500],
      align: AlignmentType.RIGHT,
      mark,
      rows: [
        [{ form: true, text: "УТВЕРЖДЕНО", span: 2, bold: true, size: BODY }],
        [{ text: stamp.position, span: 2, align: "center", size: BODY }],
        [{ line: true }, { text: stamp.name, valign: "bottom", size: BODY }],
        [{ form: true, text: LABELS.sign }, { form: true, text: "" }],
        [{ line: true, text: stamp.date }, { form: true, text: "" }],
        [{ form: true, text: LABELS.date }, { form: true, text: "" }],
      ],
      resolved: [[], [resolver.segments(stamp.position)], [null, resolver.segments(stamp.name)], [null, null], [resolver.segments(stamp.date), null], [null, null]],
    }),
    240,
  );

  // ---- Title --------------------------------------------------------------------------
  add(paragraph([formRun(TITLE.main, { bold: true })], { align: ALIGN.center }));
  add(paragraph([formRun(TITLE.sub, { bold: true })], { align: ALIGN.center }));
  add(paragraph(runsFrom(resolver.segments(values.year_line), { size: BODY, mark }), { align: ALIGN.center }));

  // ---- Items --------------------------------------------------------------------------
  item(LABELS.p1);
  value(values.p1);
  item(LABELS.p2, { keepNext: true });
  inline(LABELS.p21, values.p21);
  inline(LABELS.p22, values.p22);

  item(LABELS.p3, { keepNext: true });
  table("documents", values.documents);

  item(LABELS.p4, { keepNext: true });
  table("works", values.works, 0);
  add(
    paragraph([formRun("")], {
      align: ALIGN.left,
      right: TEXT_WIDTH - FOOTNOTE_RULE_WIDTH,
      before: 100,
      after: 40,
      border: { top: { ...LINE, space: 1 } },
    }),
  );
  add(paragraph([formRun(LABELS.p4Note, { size: SMALL })], { align: ALIGN.left, after: 60 }));

  item(LABELS.p5, { keepNext: true });
  table(
    "land",
    ROW_LABELS.land.map((label, index) => [
      { form: true, text: label, align: "left" },
      values.land[index][0],
      values.land[index][1],
    ]),
  );

  item(LABELS.p6, { keepNext: true });
  table("staff", values.staff);

  item(LABELS.p7);
  value(values.p7);

  item(LABELS.p8, { keepNext: true });
  item(LABELS.p81, { keepNext: true });
  table("generators", values.generators);
  item(LABELS.p82, { keepNext: true });
  note("generators", values.open);
  item(LABELS.p83, { keepNext: true });
  note("generators", values.closed);
  item(LABELS.p84, { keepNext: true });
  item(LABELS.p841, { keepNext: true });
  note("rawStored", values.raw_stored);
  item(LABELS.p842, { keepNext: true });
  note("rawTransferred", values.raw_transferred);

  item(LABELS.p9, { keepNext: true });
  item(LABELS.p91, { keepNext: true });
  table(
    "exceedances",
    ROW_LABELS.exceedances.map((label, index) => [
      { form: true, text: label, align: "left" },
      values.exceedances[index][0],
      values.exceedances[index][1],
    ]),
  );
  inline(LABELS.p92, values.p92, ";");
  inline(LABELS.p93, values.p93, ";");
  inline(LABELS.p94, values.p94, ";");
  inline(LABELS.p95, values.p95);

  item(LABELS.p10, { keepNext: true });
  item(LABELS.p101, { keepNext: true });
  table("control", values.control);
  item(LABELS.p102, { keepNext: true });
  table("dosimetry", values.dosimetry);

  item(LABELS.p11, { keepNext: true });
  note("emissions", values.emissions);

  item(LABELS.p12, { keepNext: true });
  tableOrNote("contamination", data.answers.contamination, values.contamination_rows, values.contamination);

  inline(LABELS.p13, values.p13, ".");

  item(LABELS.p14);
  value(values.p14);
  item(LABELS.p15);
  value(values.p15);

  item(LABELS.p16, { keepNext: true });
  tableOrNote("violations", data.answers.violations, values.violation_rows, values.violations);

  item(LABELS.p17);
  value(values.p17);
  item(LABELS.p18);
  value(values.p18);
  item(LABELS.p19);
  value(values.p19, { numbered: true });

  item(LABELS.p20);
  const attachmentLines = values.attachments
    .map((template) => ({ template }))
    .concat(
      Array.from({ length: Math.max(0, ATTACHMENT_LINES - values.attachments.length) }, () => ({ template: "" })),
    );
  attachmentLines.forEach(({ template }, index) => {
    const runs = runsFrom(resolver.segments(template), { size: BODY, mark });
    add(paragraph([formRun(`${index + 1}. `), ...runs], { left: INDENT + NUMBER_WIDTH, hanging: NUMBER_WIDTH }));
  });

  addTable(
    layoutTable({
      widths: [1700, 2900, TEXT_WIDTH - 4600],
      mark,
      rows: [
        [{ form: true, text: "" }, { line: true }, { text: values.signature.name, valign: "bottom", size: BODY }],
        [{ line: true, text: values.signature.date }, { form: true, text: LABELS.sign }, { form: true, text: "" }],
        [{ form: true, text: LABELS.date }, { form: true, text: "" }, { form: true, text: "" }],
      ],
      resolved: [[null, null, resolver.segments(values.signature.name)], [resolver.segments(values.signature.date), null, null], [null, null, null]],
    }),
    0,
  );

  resolver.assertFinal();

  const doc = new Document({
    title: "Радиационно-гигиенический паспорт пользователя источника ионизирующего излучения",
    creator: data.meta.author,
    description: data.meta.description,
    styles: {
      default: {
        document: {
          run: { font: FONT, size: BODY, color: "000000", language: { value: "ru-RU" } },
          paragraph: { spacing: { line: 240, lineRule: LineRuleType.AUTO } },
        },
      },
    },
    sections: [
      {
        properties: { page: { size: PAGE, margin: MARGIN } },
        footers: {
          default: new Footer({
            children: [
              paragraph([new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: BODY, color: "000000" })], {
                align: ALIGN.center,
              }),
            ],
          }),
        },
        // A body must not end with a table. The paragraph that closes it is kept one point
        // high: a normal empty line after a table that ends at the page bottom makes a blank page.
        children: [...body, paragraph([formRun("", { size: 2 })], { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT })],
      },
    ],
  });

  return { doc, resolver, questions: renderQuestions(data, resolver.order) };
}

const pack = (doc) => Packer.toBuffer(doc);

module.exports = { buildDocument, pack, mark: MARK, columnWidths, TEXT_WIDTH };
