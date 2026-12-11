"use strict";

const assert = require("node:assert/strict");
const test = require("node:test");
const { buildPlan, floatingHolidays, nthWeekday, PEOPLE } = require("./plan_content");
const { parseArgs } = require("./generate");
const { safeText } = require("./plan_docx");

const KNOWN_PEOPLE = new Set(Object.values(PEOPLE));

/** Every string of the model, whatever nesting it sits at. */
function stringsOf(value) {
  if (typeof value === "string") return [value];
  if (Array.isArray(value)) return value.flatMap(stringsOf);
  if (value && typeof value === "object") return Object.values(value).flatMap(stringsOf);
  return [];
}

test("nthWeekday counts from the start and from the end of the month", () => {
  assert.equal(nthWeekday(2026, 5, 0, 2), 10); // second Sunday of May 2026
  assert.equal(nthWeekday(2027, 5, 0, 2), 9);
  assert.equal(nthWeekday(2025, 5, 0, 2), 11);
  assert.equal(nthWeekday(2024, 5, 0, 2), 12);
  assert.equal(nthWeekday(2026, 6, 0, -1), 28); // last Sunday of June 2026
  assert.equal(nthWeekday(2027, 6, 0, -1), 27);
  assert.equal(nthWeekday(2026, 1, 1, 1), 5); // first Monday of January 2026
});

test("floating holidays follow the weekday rules of Decree No. 157", () => {
  assert.deepEqual(floatingHolidays(2026), { flag: "10 мая", youth: "28 июня", fuel: "6 сентября", agro: "15 ноября" });
  assert.deepEqual(floatingHolidays(2027), { flag: "9 мая", youth: "27 июня", fuel: "5 сентября", agro: "21 ноября" });
  assert.deepEqual(floatingHolidays(2025), { flag: "11 мая", youth: "29 июня", fuel: "7 сентября", agro: "16 ноября" });
});

test("the plan is bound to its year", () => {
  const plan = buildPlan(2027);
  assert.match(plan.title, /^ПЛАН идеологической работы филиала «Бубны» УП «МИНГАЗ» на 2027 год$/);
  assert.deepEqual(plan.titleLines, ["ПЛАН идеологической работы филиала «Бубны» УП «МИНГАЗ»", "на 2027 год"]);
  assert.equal(plan.approver.position, "Директор филиала «Бубны» УП «МИНГАЗ»");
  assert.equal(plan.signer.position, "Ведущий экономист");
  assert.equal(plan.signer.name, "А.С. Подберезский");
  assert.match(plan.basis[1], / на 2027 год;$/);
  const texts = stringsOf(plan);
  assert.ok(texts.some((text) => text.includes("за 2026 год")));
  assert.ok(texts.some((text) => text.includes("на 2028 год")));
  assert.ok(texts.some((text) => text.includes("До 31 декабря 2027 г.")));
  assert.ok(texts.some((text) => text.includes("(9 мая)")), "flag day is printed with its date");
  assert.ok(texts.some((text) => text.includes("(21 ноября)")), "agro day is printed with its date");
});

test("the thematic year section exists only for the announced years", () => {
  assert.equal(buildPlan(2026).sections.at(-1).title, "МЕРОПРИЯТИЯ, ПРИУРОЧЕННЫЕ К ГОДУ БЕЛОРУССКОЙ ЖЕНЩИНЫ");
  assert.equal(buildPlan(2027).sections.at(-1).title.startsWith("УКРЕПЛЕНИЕ СТАБИЛЬНОСТИ"), true);
  assert.throws(() => buildPlan("2027"), TypeError);
});

test("sections and rows are numbered without gaps and completely filled", () => {
  for (const year of [2026, 2027]) {
    const plan = buildPlan(year);
    plan.sections.forEach((section, index) => {
      assert.equal(section.number, index + 1);
      section.rows.forEach((row, rowIndex) => {
        assert.equal(row.number, rowIndex + 1);
        assert.ok(row.name.length > 0 && row.name.every((line) => line.trim().length > 0), `empty name in ${section.title}`);
        assert.ok(row.term.trim().length > 0, `empty term in ${section.title}`);
        assert.ok(row.responsible.length > 0, `empty responsible in ${section.title}`);
        row.responsible.forEach((person) => assert.ok(KNOWN_PEOPLE.has(person), `unknown person ${person}`));
      });
    });
  }
});

test("no broken values, latin words or dirty spacing reach the document", () => {
  for (const year of [2026, 2027]) {
    for (const text of stringsOf(buildPlan(year))) {
      assert.doesNotMatch(text, /undefined|NaN|null|\[object/);
      // Roman numerals are typed with latin capitals; any other latin word is a defect.
      assert.doesNotMatch(text.replace(/\b[IVXLC]+\b/g, ""), /[A-Za-z]/, `latin letters in ${text}`);
      assert.doesNotMatch(text, / {2,}| [,.»;:]|\( |[«(]\)|…$/, `dirty spacing in ${text}`);
      assert.doesNotMatch(text, /^-|[*#>|]/, `stray markdown marker in ${text}`);
    }
  }
  // The district executive committee is only ever named in an oblique case,
  // and so is the branch whenever the grammar requires it.
  for (const text of stringsOf(buildPlan(2027))) {
    assert.ok(!text.includes("Вилейский районный"), `nominative district in ${text}`);
    assert.doesNotMatch(text, /работы филиал «Бубны»|Директор филиал «Бубны»/, `nominative branch in ${text}`);
  }
});

test("fixed dates of the holiday rows are the ones of Decree No. 157", () => {
  const plan = buildPlan(2027);
  const holidays = plan.sections.find((section) => section.title.startsWith("МЕРОПРИЯТИЯ, ПОСВЯЩЕННЫЕ")).rows[0].name.join("\n");
  for (const expected of ["(23 февраля)", "(8 Марта)", "(15 марта)", "(2 апреля)", "(1 мая)", "(9 мая)", "(3 июля)", "(1 сентября)", "(17 сентября)", "(7 ноября)", "(14 октября)", "(10 декабря)"]) {
    assert.ok(holidays.includes(expected), expected);
  }
});

test("safeText replaces empty values with a placeholder", () => {
  assert.equal(safeText("текст"), "текст");
  assert.equal(safeText(undefined), "___");
  assert.equal(safeText("  "), "___");
  assert.equal(safeText(NaN), "___");
});

test("parseArgs validates the command line", () => {
  assert.deepEqual(parseArgs(["--year", "2027", "--out", "plan.docx"]), { year: "2027", out: "plan.docx" });
  assert.throws(() => parseArgs(["--out", "plan.docx"]), /--year/);
  assert.throws(() => parseArgs(["--year", "27", "--out", "plan.docx"]), /--year/);
  assert.throws(() => parseArgs(["--year", "2027"]), /--out/);
  assert.throws(() => parseArgs(["--year", "2027", "--out", "a.docx", "--agree", "Должность"]), /together/);
  assert.deepEqual(parseArgs(["--year", "2027", "--out", "a.docx", "--agree", "Должность", "--agree-name", "И.О. Фамилия"]), {
    year: "2027",
    out: "a.docx",
    agree: "Должность",
    "agree-name": "И.О. Фамилия",
  });
});
