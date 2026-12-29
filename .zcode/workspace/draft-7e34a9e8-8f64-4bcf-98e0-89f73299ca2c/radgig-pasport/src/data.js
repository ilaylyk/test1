"use strict";

// Validates the data files, merges the client file into the base one and derives
// the answers that follow from others.

const { initialsAndSurname } = require("./template");

const REQUIRED_VALUES = [
  "year_line", "stamp", "signature", "p1", "p21", "p22", "documents", "works", "land", "staff", "p7",
  "generators", "open", "closed", "raw_stored", "raw_transferred", "exceedances", "p92", "p93", "p94",
  "p95", "control", "dosimetry", "emissions", "contamination", "contamination_rows", "p13", "p14", "p15",
  "violations", "violation_rows", "p17", "p18", "p19", "attachments",
];

const isObject = (value) => value !== null && typeof value === "object" && !Array.isArray(value);

// `client` is optional and carries what must stay out of a repository: the report year,
// the assumed requisites and the answers, and may also hold what is specific to one
// organisation – `overrides` (whole value blocks), `notes` (what exactly is still missing
// for a question) and `confirmations`. Returns a deep copy; the inputs are not modified.
function prepare(base, client = {}) {
  const data = structuredClone(base);
  const meta = { ...base.meta, ...client.meta };
  // A deep copy: the derived fields below must not leak into the caller's answers.
  const answers = structuredClone({ ...(base.answers || {}), ...(client.answers || {}) });
  const values = structuredClone(base.values || {});

  const missing = REQUIRED_VALUES.filter((key) => !(key in values));
  const problems = [...missing];
  if (!Number.isInteger(meta.report_year)) {
    problems.push("meta.report_year");
  }
  if (!isObject(base.questions)) {
    problems.push("questions");
  }
  if (problems.length > 0) {
    throw new Error(`The data files are incomplete. Missing: ${problems.join(", ")}`);
  }
  for (const [key, assumed] of Object.entries(client.assumed || {})) {
    if (!isObject(base.questions[key])) {
      throw new Error(`The client file assumes an unknown question "${key}"`);
    }
    data.questions[key].assumed = structuredClone(assumed);
  }
  for (const [key, note] of Object.entries(client.notes || {})) {
    if (!isObject(base.questions[key])) {
      throw new Error(`The client file notes an unknown question "${key}"`);
    }
    data.questions[key].need = note;
  }
  for (const [key, block] of Object.entries(client.overrides || {})) {
    if (!(key in base.values)) {
      throw new Error(`The client file overrides an unknown value block "${key}"`);
    }
    values[key] = structuredClone(block);
  }
  // A plan answered with a list is the whole list of item 19, not an addition to the model one.
  if (Array.isArray(answers.plan) && !("p19" in (client.overrides || {}))) {
    values.p19 = answers.plan.map(String);
  }
  if (Array.isArray(client.confirmations)) {
    data.confirmations = [...client.confirmations];
  }

  answers.year = String(meta.report_year);
  // "И.О.Фамилия" is derived from the full name so the signature blocks never disagree with item 2.
  if (answers.head && answers.head.name) {
    answers.head.short = initialsAndSurname(answers.head.name);
  }
  if (answers.rb && answers.rb.name) {
    answers.rb.short = initialsAndSurname(answers.rb.name);
  }

  data.answers = answers;
  data.values = values;
  data.meta = { ...meta, numbering: meta.numbering || base.question_order || [] };
  data.meta.description = meta.description || `Паспорт за ${meta.report_year} год`;
  return data;
}

function parseArgs(argv) {
  const args = { final: false };
  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];
    if (arg === "--final") {
      args.final = true;
    } else if (arg === "--data" || arg === "--client" || arg === "--out" || arg === "--questions") {
      args[arg.slice(2)] = argv[index + 1];
      index += 1;
    } else {
      throw new Error(`Unknown argument: ${arg}`);
    }
  }
  if (!args.data || !args.out) {
    throw new Error(
      "Usage: node generate.js --data <base.json> [--client <client.json>] --out <file.docx> [--questions <file.md>] [--final]",
    );
  }
  return args;
}

module.exports = { prepare, parseArgs, REQUIRED_VALUES };
