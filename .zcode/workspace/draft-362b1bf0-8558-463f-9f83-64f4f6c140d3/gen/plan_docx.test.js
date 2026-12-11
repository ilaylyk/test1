"use strict";

const assert = require("node:assert/strict");
const test = require("node:test");
const { strFromU8, unzipSync } = require("fflate");
const { buildPlan } = require("./plan_content");
const { COLUMNS, TEXT_WIDTH, planToBuffer } = require("./plan_docx");

/** document.xml taken out of the packed file, i.e. exactly what is written to disk. */
async function documentXml(plan, options) {
  const files = unzipSync(new Uint8Array(await planToBuffer(plan, options)));
  return strFromU8(files["word/document.xml"]);
}

/** The same XML reduced to visible text, so the reading order can be asserted. */
async function documentText(plan, options) {
  return (await documentXml(plan, options)).replace(/<[^>]+>/g, "");
}

test("table columns fill the text width exactly", () => {
  assert.equal(COLUMNS.reduce((sum, width) => sum + width, 0), TEXT_WIDTH);
});

test("signature and date lines are underlined blanks, not placeholders", async () => {
  const xml = await documentXml(buildPlan(2027));
  const underlinedBlank = /<w:u w:val="single"\/><\/w:rPr><w:t xml:space="preserve"> {16}<\/w:t>/;
  assert.match(xml, underlinedBlank, "16-character signature line is missing");
  assert.doesNotMatch(xml, /___|\[object|undefined|NaN/, "a placeholder leaked into the document");
});

test("the approved stamp names the branch director, the signature names the leading economist", async () => {
  const text = await documentText(buildPlan(2027));
  assert.match(text, /УТВЕРЖДАЮДиректор филиала «Бубны» УП «МИНГАЗ» +А\.В\. Дюрдь/);
  assert.match(text, /Ведущий экономист +А\.С\. Подберезский$/);
  assert.doesNotMatch(text, /СОГЛАСОВАНО/);
});

test("the agreed stamp is optional and lands before the approved one", async () => {
  const agreedWith = { agreed: { position: "Должность", name: "И.О. Фамилия" } };
  const text = await documentText(buildPlan(2027), agreedWith);
  assert.match(text, /СОГЛАСОВАНОДолжность +И\.О\. Фамилия/);
  assert.ok(text.indexOf("СОГЛАСОВАНО") < text.indexOf("УТВЕРЖДАЮ"));
  assert.match(text, /УТВЕРЖДАЮДиректор филиала/);
});

test("every section with rows is rendered as a table with a repeating header", async () => {
  const plan = buildPlan(2026);
  const xml = await documentXml(plan);
  const tables = plan.sections.filter((section) => section.rows.length > 0).length;
  assert.equal((xml.match(/<w:tbl>/g) || []).length, tables + 1, "one table per section plus the stamp table");
  assert.equal((xml.match(/<w:tblHeader\/>/g) || []).length, tables);
});
