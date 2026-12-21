"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const { Resolver, STATUS, initialsAndSurname } = require("../src/template");

const QUESTIONS = {
  org: { title: "Org", assumed: { name: "ОДО «Пример»" } },
  head: { title: "Head" },
  staff: { title: "Staff" },
  devices: { title: "Devices" },
};

function plain(segments) {
  return segments
    .map((segment) => (segment.kind === STATUS.MISSING ? `[${segment.n}]` : segment.text))
    .join("");
}

test("plain wording is a single TEXT segment", () => {
  const resolver = new Resolver(QUESTIONS, {});
  assert.deepEqual(resolver.segments("Нарушения не выявлены."), [{ kind: STATUS.TEXT, text: "Нарушения не выявлены." }]);
});

test("an answered root renders its value for the whole answer and for object fields", () => {
  const resolver = new Resolver(QUESTIONS, { head: { name: "Иванов Иван Иванович", phone: "+375" }, staff: 14 });
  assert.deepEqual(resolver.segments("{{head.name}}, {{head.phone}}"), [
    { kind: STATUS.ANSWERED, text: "Иванов Иван Иванович" },
    { kind: STATUS.TEXT, text: ", " },
    { kind: STATUS.ANSWERED, text: "+375" },
  ]);
  assert.deepEqual(resolver.segments("всего {{staff}}"), [
    { kind: STATUS.TEXT, text: "всего " },
    { kind: STATUS.ANSWERED, text: "14" },
  ]);
});

test("a missing root becomes a numbered MISSING segment in order of first appearance", () => {
  const resolver = new Resolver(QUESTIONS, {});
  assert.equal(plain(resolver.segments("{{head.position}} / {{staff.total}} / {{head.phone}}")), "[1] / [2] / [1]");
  assert.deepEqual(resolver.order, ["head", "staff"]);
});

test("an assumed field is returned as ASSUMED, an unknown field of the same root as MISSING", () => {
  const resolver = new Resolver(QUESTIONS, {});
  assert.deepEqual(resolver.segments("{{org.name}} {{org.phone}}"), [
    { kind: STATUS.ASSUMED, text: "ОДО «Пример»", n: 1 },
    { kind: STATUS.TEXT, text: " " },
    { kind: STATUS.MISSING, n: 1 },
  ]);
  assert.deepEqual(resolver.order, ["org"]);
});

test("an answer wins over the assumed draft, and an empty field counts as missing", () => {
  const resolver = new Resolver(QUESTIONS, { org: { name: "ООО «Ответ»", phone: "" } });
  assert.deepEqual(resolver.segments("{{org.name}} {{org.phone}}"), [
    { kind: STATUS.ANSWERED, text: "ООО «Ответ»" },
    { kind: STATUS.TEXT, text: " " },
    { kind: STATUS.MISSING, n: 1 },
  ]);
});

test("a preferred numbering overrides the order of appearance", () => {
  const resolver = new Resolver(QUESTIONS, {}, { numbering: ["staff", "head", "devices"] });
  assert.equal(plain(resolver.segments("{{head.position}} {{staff.total}}")), "[2] [1]");
});

test("rows repeat per element of a list answer and bind the element to the root", () => {
  const resolver = new Resolver(
    QUESTIONS,
    { devices: [{ item: "A", limits: "x" }, { item: "B", limits: "y" }] },
  );
  const rows = resolver.rowsFor(["{{devices.item}}", "{{devices.limits}}", "static"], "devices");
  assert.deepEqual(
    rows.map((row) => row.map(plain)),
    [["A", "x", "static"], ["B", "y", "static"]],
  );
  // Outside of the bound row the list itself has no `item`.
  assert.equal(plain(resolver.segments("{{devices.item}}")), "[1]");
});

test("without a list answer a repeating row template yields one unresolved row", () => {
  const resolver = new Resolver(QUESTIONS, {});
  const rows = resolver.rowsFor(["{{devices.item}}"], "devices");
  assert.deepEqual(rows.map((row) => row.map(plain)), [["[1]"]]);
});

test("the draft mode tolerates unresolved tokens, the final mode does not", () => {
  const draft = new Resolver(QUESTIONS, {});
  draft.segments("{{head.position}}");
  draft.assertFinal();

  const final = new Resolver(QUESTIONS, {}, { final: true });
  final.segments("{{head.position}} {{staff.total}} {{head.phone}}");
  assert.throws(() => final.assertFinal(), /Unresolved placeholders[\s\S]*"head" is not answered[\s\S]*"staff" is not answered/);
});

test("a repeating row needs a list answer in the final mode", () => {
  const final = new Resolver(QUESTIONS, { devices: "одно значение" }, { final: true });
  final.rowsFor(["{{devices.item}}"], "devices");
  assert.throws(() => final.assertFinal(), /"devices" must be answered with a list/);
});

test("non-text values are refused instead of printing [object Object]", () => {
  const resolver = new Resolver(QUESTIONS, { head: { phone: { a: 1 } } });
  assert.throws(() => resolver.segments("{{head.phone}}"), /must be a string or a finite number/);
});

test("initials and surname are derived from a three-word name only", () => {
  assert.equal(initialsAndSurname("Иванов Иван Иванович"), "И.И.Иванов");
  assert.equal(initialsAndSurname("  Петрова   Анна   Сергеевна "), "А.С.Петрова");
  assert.equal(initialsAndSurname("Иванов"), "Иванов");
  assert.equal(initialsAndSurname(""), "");
});
