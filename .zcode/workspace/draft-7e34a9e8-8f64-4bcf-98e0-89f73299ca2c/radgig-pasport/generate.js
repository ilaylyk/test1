#!/usr/bin/env node
"use strict";

// Builds the radiation and hygiene passport as a .docx file.
//
//   node generate.js --data <base.json> [--client <client.json>] --out <file.docx> [--questions <file.md>] [--final]
//
// The base file holds the form wording and the questions; the client file holds the report
// year, the assumed requisites and the answers and is not meant for a repository.
//
// The draft mode (default) highlights everything typed into the form. The final mode
// removes the highlighting and refuses to build while any placeholder is unresolved.

const fs = require("node:fs/promises");
const path = require("node:path");
const { buildDocument, pack, mark } = require("./src/build");
const { parseArgs, prepare } = require("./src/data");
const { preferredOrder } = require("./src/questions");

async function readJson(file) {
  return JSON.parse(await fs.readFile(file, "utf8"));
}

async function generate(base, client = {}, { final = false } = {}) {
  // The first pass is always a draft: it only finds out which questions are still open,
  // so the second pass can number them in the order of the question list.
  const probe = await buildDocument(prepare(base, client), { mark: mark.DRAFT });
  const data = prepare(base, client);
  data.meta.numbering = preferredOrder(data, probe.resolver.order);

  const { doc, resolver, questions } = await buildDocument(data, { mark: final ? mark.FINAL : mark.DRAFT });
  return { buffer: await pack(doc), open: resolver.order.length, questions };
}

async function main(argv) {
  const args = parseArgs(argv);
  const client = args.client ? await readJson(args.client) : {};
  const result = await generate(await readJson(args.data), client, { final: args.final });

  const out = path.resolve(args.out);
  await fs.mkdir(path.dirname(out), { recursive: true });
  await fs.writeFile(out, result.buffer);
  if (args.questions) {
    await fs.mkdir(path.dirname(path.resolve(args.questions)), { recursive: true });
    await fs.writeFile(args.questions, result.questions, "utf8");
  }

  console.log(
    `${args.final ? "final" : "draft"}: ${args.out} (${(result.buffer.length / 1024).toFixed(1)} KB), ` +
      `open questions: ${result.open}${args.questions ? `, list: ${args.questions}` : ""}`,
  );
}

if (require.main === module) {
  main(process.argv.slice(2)).catch((error) => {
    console.error(process.env.STACK ? error.stack : error.message);
    process.exit(1);
  });
}

module.exports = { generate };
