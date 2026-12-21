"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { generate } = require("../generate");
const { deliverableNames } = require("../build");
const { parseArgs, prepare, REQUIRED_VALUES } = require("../src/data");
const { readEntry } = require("./helpers/zip");

const root = path.join(__dirname, "..");
const load = (file) => JSON.parse(fs.readFileSync(path.join(root, file), "utf8"));
const BASE = load("data/pasport.json");
const EXAMPLE = load("data/clients/example.json");
const ANSWERS = EXAMPLE.answers;
const DRAFT = { ...EXAMPLE, answers: {} };

test("prepare merges the client file and derives the year and the short names", () => {
  const snapshot = JSON.stringify([BASE, EXAMPLE]);
  const data = prepare(BASE, EXAMPLE);
  assert.equal(data.meta.report_year, 2026);
  assert.equal(data.answers.year, "2026");
  assert.equal(data.answers.head.short, "Т.Т.Тестовый");
  assert.equal(data.answers.rb.short, "Д.Д.Дозиметрова");
  assert.equal(data.questions.org.assumed.name_short, "ОДО «Тестдент»");
  assert.equal(JSON.stringify([BASE, EXAMPLE]), snapshot, "the input files were modified");
  assert.equal(data.meta.description, "Паспорт за 2026 год");
});

test("the base file carries no requisites of any organisation", () => {
  assert.equal(Object.values(BASE.questions).some((question) => "assumed" in question), false);
  assert.deepEqual(BASE.answers, {});
  assert.equal("report_year" in BASE.meta, false);
  assert.deepEqual(REQUIRED_VALUES.filter((key) => !(key in BASE.values)), []);
});

test("prepare refuses incomplete files with a clear message", () => {
  const values = { ...BASE.values };
  delete values.p7;
  assert.throws(() => prepare({ ...BASE, values }, DRAFT), /incomplete[\s\S]*p7/);
  assert.throws(() => prepare(BASE, { ...DRAFT, meta: { report_year: "2026" } }), /incomplete[\s\S]*meta\.report_year/);
  assert.throws(() => prepare(BASE, { ...DRAFT, meta: {} }), /incomplete[\s\S]*meta\.report_year/);
  assert.throws(() => prepare(BASE, { ...DRAFT, assumed: { nosuch: {} } }), /unknown question "nosuch"/);
});

test("a client answer overrides the assumed requisites field by field", () => {
  const data = prepare(BASE, { ...DRAFT, answers: { ...ANSWERS, org: { ...ANSWERS.org, unp: "100000009" } } });
  assert.equal(data.answers.org.unp, "100000009");
});

test("parseArgs understands the documented switches only", () => {
  assert.deepEqual(
    parseArgs(["--data", "a.json", "--client", "c.json", "--out", "b.docx", "--final", "--questions", "q.md"]),
    { data: "a.json", client: "c.json", out: "b.docx", questions: "q.md", final: true },
  );
  assert.throws(() => parseArgs(["--data", "a.json"]), /Usage/);
  assert.throws(() => parseArgs(["--data", "a.json", "--out", "b.docx", "--force"]), /Unknown argument/);
});

test("generate() numbers the open questions in the order of the question list", async () => {
  const result = await generate(BASE, DRAFT);
  assert.equal(result.open, 16);
  const numbers = [...result.questions.matchAll(/^## (\d+)\. /gm)].map((found) => Number(found[1]));
  assert.deepEqual(numbers, Array.from({ length: 16 }, (_, index) => index + 1));
  assert.match(result.questions, /## 1\. Реквизиты организации/);
  assert.match(result.questions, /## Подтвердить или поправить/);
});

test("the first question of the list is the first red mark of the draft", async () => {
  const { buffer } = await generate(BASE, DRAFT);
  const xml = readEntry(buffer, "word/document.xml").toString("utf8");
  const firstMark = xml.match(/<w:highlight w:val="red"\/><\/w:rPr><w:t[^>]*>(\[\d+\])/);
  // The approval stamp names the head of the organisation before the organisation itself.
  assert.equal(firstMark[1], "[2]");
});

test("deliverable names carry the client, the year and the draft mark", () => {
  const client = { meta: { report_year: 2026 } };
  assert.deepEqual(deliverableNames("livsident", client, { final: false }), {
    docx: "РГП_livsident_2026_черновик.docx",
    questions: "Вопросы_к_руководству_livsident_2026.md",
  });
  assert.deepEqual(deliverableNames("livsident", client, { final: true }), { docx: "РГП_livsident_2026.docx" });
});

test("generate() refuses the final mode while questions are open", async () => {
  await assert.rejects(generate(BASE, DRAFT, { final: true }), /Unresolved placeholders/);
  const result = await generate(BASE, EXAMPLE, { final: true });
  assert.equal(result.open, 0);
  assert.match(result.questions, /Открытых вопросов нет/);
});
