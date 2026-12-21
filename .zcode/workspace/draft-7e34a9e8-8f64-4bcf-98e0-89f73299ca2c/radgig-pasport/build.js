"use strict";

// Builds the deliverables of one client under the names a reader expects.
//
//   node build.js                  draft with highlighting, plus the list of questions
//   node build.js --final          final copy; fails while a question is still open
//   node build.js --client <key>   data/clients/<key>.json (default: livsident)

const fs = require("node:fs/promises");
const path = require("node:path");
const { generate } = require("./generate");

const readJson = async (file) => JSON.parse(await fs.readFile(file, "utf8"));

// Names of the files written for a client; the final copy has no list of questions.
function deliverableNames(clientKey, client, { final }) {
  const year = client.meta.report_year;
  const suffix = final ? "" : "_черновик";
  return final
    ? { docx: `РГП_${clientKey}_${year}.docx` }
    : { docx: `РГП_${clientKey}_${year}${suffix}.docx`, questions: `Вопросы_к_руководству_${clientKey}_${year}.md` };
}

async function main(argv) {
  const clientIndex = argv.indexOf("--client");
  const clientKey = clientIndex === -1 ? "livsident" : argv[clientIndex + 1];
  const final = argv.includes("--final");
  const root = path.join(__dirname, "data");
  const client = await readJson(path.join(root, "clients", `${clientKey}.json`));

  const result = await generate(await readJson(path.join(root, "pasport.json")), client, { final });
  const outDir = path.join(__dirname, "out");
  const names = deliverableNames(clientKey, client, { final });
  await fs.mkdir(outDir, { recursive: true });
  await fs.writeFile(path.join(outDir, names.docx), result.buffer);
  if (names.questions) {
    await fs.writeFile(path.join(outDir, names.questions), result.questions, "utf8");
  }
  console.log(
    `${final ? "final" : "draft"}: ${path.join("out", names.docx)} (${(result.buffer.length / 1024).toFixed(1)} KB), ` +
      `open questions: ${result.open}`,
  );
}

if (require.main === module) {
  main(process.argv.slice(2)).catch((error) => {
    console.error(process.env.STACK ? error.stack : error.message);
    process.exit(1);
  });
}

module.exports = { deliverableNames };
