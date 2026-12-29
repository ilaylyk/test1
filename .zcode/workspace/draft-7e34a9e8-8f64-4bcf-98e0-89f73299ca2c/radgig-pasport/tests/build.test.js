"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { buildDocument, pack, mark, TEXT_WIDTH } = require("../src/build");
const { HEADERS, HEADER_LINES, LABELS, TITLE } = require("../src/form");
const { prepare } = require("../src/data");
const { readEntry } = require("./helpers/zip");

const root = path.join(__dirname, "..");
const load = (file) => JSON.parse(fs.readFileSync(path.join(root, file), "utf8"));
const BASE = load("data/pasport.json");
const EXAMPLE = load("data/clients/example.json"); // assumed requisites + a complete set of answers
const ANSWERS = EXAMPLE.answers;

// Form tables in document order; "generators" is shared by items 8.1–8.3.
const FORM_TABLE_ORDER = [
  "documents", "works", "land", "staff", "generators", "generators", "generators", "rawStored", "rawTransferred",
  "exceedances", "control", "dosimetry", "emissions", "contamination", "violations",
];
const FORM_TABLES = FORM_TABLE_ORDER.length;
const LAYOUT_TABLES = 2; // the approval stamp and the signature block

const sum = (values) => values.reduce((total, value) => total + value, 0);
const unescape = (text) =>
  text.replaceAll("&amp;", "&").replaceAll("&lt;", "<").replaceAll("&gt;", ">").replaceAll("&quot;", '"');

const draft = (answers = {}) => prepare(BASE, { ...EXAMPLE, answers });
const filled = (answers) => prepare(BASE, { ...EXAMPLE, answers: { ...ANSWERS, ...answers } });

async function render(data, mode) {
  const { doc, resolver, questions } = await buildDocument(data, { mark: mode });
  const buffer = await pack(doc);
  const xml = readEntry(buffer, "word/document.xml").toString("utf8");
  return {
    xml,
    text: unescape(xml.replace(/<[^>]+>/g, "")),
    tables: [...xml.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/g)].map((found) => found[0]),
    resolver,
    questions,
  };
}

const rowsOf = (table) => [...table.matchAll(/<w:tr[ >]/g)].length;
const gridOf = (table) =>
  [...table.match(/<w:tblGrid>[\s\S]*?<\/w:tblGrid>/)[0].matchAll(/w:w="(\d+)"/g)].map((found) => Number(found[1]));
const formTable = (tables, name) => tables[1 + FORM_TABLE_ORDER.indexOf(name)];

test("the draft keeps every verbatim string of the form", async () => {
  const { text } = await render(draft(), mark.DRAFT);
  for (const [key, label] of Object.entries(LABELS)) {
    assert.ok(text.includes(label), `label ${key} is missing or altered`);
  }
  for (const line of HEADER_LINES) {
    assert.ok(text.includes(line), `header line "${line}" is missing`);
  }
  assert.ok(text.includes(TITLE.main));
  assert.ok(text.includes(TITLE.sub));
});

test("the document consists of 15 form tables and 2 layout tables", async () => {
  const { tables } = await render(draft(), mark.DRAFT);
  assert.equal(tables.length, FORM_TABLES + LAYOUT_TABLES);
});

test("every form table spans exactly the text width", async () => {
  const { tables } = await render(draft(), mark.DRAFT);
  const formTables = tables.slice(1, 1 + FORM_TABLES);
  formTables.forEach((table, index) => {
    const grid = gridOf(table);
    assert.equal(sum(grid), TEXT_WIDTH, `table ${FORM_TABLE_ORDER[index]} is ${sum(grid)} twips wide`);
  });
  // The signature block spans the full width as well; the stamp is a narrow right-aligned block.
  assert.equal(sum(gridOf(tables[tables.length - 1])), TEXT_WIDTH);
  assert.ok(sum(gridOf(tables[0])) < TEXT_WIDTH);
});

test("header rows repeat on page breaks and short tables are kept on one page", async () => {
  const { xml, tables } = await render(draft(), mark.DRAFT);
  const expectedHeaderRows = FORM_TABLE_ORDER.reduce((total, name) => total + HEADERS[name].length, 0);
  assert.equal([...xml.matchAll(/<w:tblHeader\/>/g)].length, expectedHeaderRows);
  // No row of the form may be split across pages.
  assert.equal([...xml.matchAll(/<w:tr[ >]/g)].length, [...xml.matchAll(/<w:cantSplit\/>/g)].length);
  // In the two-row table of item 4 (one header, one data row) the header stays with the data row.
  const [headerRow, dataRow] = formTable(tables, "works").match(/<w:tr[\s\S]*?<\/w:tr>/g);
  assert.ok(headerRow.includes("<w:keepNext/>"));
  assert.ok(!dataRow.includes("<w:keepNext/>"));
});

test("the draft highlights what was typed and numbers the open questions", async () => {
  const { xml, resolver, questions } = await render(draft(), mark.DRAFT);
  assert.match(xml, /w:highlight w:val="yellow"/);
  assert.match(xml, /w:highlight w:val="magenta"/);
  assert.match(xml, /w:highlight w:val="red"/);
  assert.ok(!xml.includes("{{"), "a raw token leaked into the document");
  assert.equal(resolver.order.length, 20);
  assert.match(questions, /Открытых вопросов: 20\./);
});

test("the final build from full answers carries no marks and no highlighting", async () => {
  const { xml, text, resolver } = await render(filled(), mark.FINAL);
  assert.ok(!xml.includes("w:highlight"));
  assert.ok(!/\{\{|\[\d+\]/.test(text), "a placeholder leaked into the final document");
  assert.equal(resolver.order.length, 0);
});

test("the final build derives the signature names from the full names", async () => {
  const { text } = await render(filled(), mark.FINAL);
  assert.ok(text.includes("Т.Т.Тестовый"));
  assert.ok(text.includes("Д.Д.Дозиметрова"));
  assert.equal([...text.matchAll(/\(подпись\)/g)].length, 2);
  assert.equal([...text.matchAll(/\(дата\)/g)].length, 2);
});

test("a list answer produces one table row per element", async () => {
  const { tables, text } = await render(filled(), mark.FINAL);
  assert.equal(rowsOf(formTable(tables, "generators")), 1 + ANSWERS.devices.length);
  assert.ok(text.includes("зав. № 111"));
  assert.ok(text.includes("зав. № 222"));
});

test("violations: an empty list keeps the summary row, a list fills the table", async () => {
  const none = await render(filled({ violations: [] }), mark.FINAL);
  assert.equal(rowsOf(formTable(none.tables, "violations")), 2);
  assert.ok(none.text.includes("Нарушения требований нормативных правовых актов, в том числе технических"));

  const found = await render(
    filled({ violations: [{ requirement: "п. 12 Санитарных норм", found: "02.03.2026", measures: "устранено", fixed: "05.03.2026" }] }),
    mark.FINAL,
  );
  assert.equal(rowsOf(formTable(found.tables, "violations")), 2);
  assert.ok(found.text.includes("п. 12 Санитарных норм"));
  assert.ok(!found.text.includes("Нарушения требований нормативных правовых актов, в том числе"));
});

test("the final build refuses to leave a placeholder behind", async () => {
  await assert.rejects(render(draft(), mark.FINAL), /Unresolved placeholders[\s\S]*"org" is not answered/);
});

test("a partly filled final build names exactly the questions that are still open", async () => {
  const data = filled({ devices: undefined, staff: undefined });
  // The document reaches item 6 (staff) before item 8.1 (devices).
  await assert.rejects(render(data, mark.FINAL), /Unresolved placeholders[\s\S]*"staff"[\s\S]*"devices"/);
});

test("an unanswered plan line: numbered in the draft, dropped from the final document", async () => {
  const numbered = (xml, number) => xml.includes(`>${number}. </w:t>`);

  const draftDoc = await render(draft(), mark.DRAFT);
  assert.ok(numbered(draftDoc.xml, 6), "the draft shows the plan line as item 6");
  assert.match(draftDoc.text, /6\. \[19\]/);

  const unanswered = await render(filled({ plan: undefined }), mark.FINAL);
  assert.ok(!numbered(unanswered.xml, 6), "an unanswered plan line disappears");
  assert.ok(numbered(unanswered.xml, 5));
});

test("a plan answered with a list is the whole list of item 19", async () => {
  const own = await render(filled(), mark.FINAL);
  // Item 20 numbers its lines 1–5 as well, so only the text of item 19 is inspected.
  const item19 = own.text.slice(own.text.indexOf("19. Основные запланированные"), own.text.indexOf("20. Приложения"));
  assert.match(item19, /безопасности1\. Поверка дозиметра до 01\.07\.2027/);
  assert.match(item19, /2\. Актуализация инструкции по радиационной безопасности/);
  assert.doesNotMatch(item19, /3\. /);
  assert.ok(!own.text.includes("Ежегодные периодические медицинские осмотры"), "the model list gave way to the client's plan");
});

test("the body ends with a hair-thin paragraph, never with a table", async () => {
  const { xml } = await render(draft(), mark.DRAFT);
  // One point high and one point tall: an empty line of normal height here can make a blank page.
  const tail = xml.slice(xml.lastIndexOf("</w:tbl>"));
  assert.match(tail, /^<\/w:tbl><w:p><w:pPr><w:spacing w:after="0" w:before="0" w:line="20" w:lineRule="exact"\/>/);
  assert.match(tail, /<w:sz w:val="2"\/>/);
  assert.match(tail, /<\/w:p><w:sectPr/);
});

test("the page is A4 with the 20/20/25/20 mm margins of the form", async () => {
  const { xml } = await render(draft(), mark.DRAFT);
  const section = xml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/)[0];
  assert.match(section, /w:pgSz[^/]*w:w="11906"[^/]*w:h="16838"/);
  assert.match(section, /w:pgMar[^/]*w:top="1134"[^/]*w:right="1134"[^/]*w:bottom="1134"[^/]*w:left="1417"/);
});

test("assumed requisites never reach the final document unless confirmed by an answer", async () => {
  // Every other question is answered; the assumed name alone must still stop the final build.
  const { org, ...rest } = ANSWERS;
  await assert.rejects(
    render(prepare(BASE, { ...EXAMPLE, answers: rest }), mark.FINAL),
    /Unresolved placeholders[\s\S]*"org" is only assumed/,
  );
});
