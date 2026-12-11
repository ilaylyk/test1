"use strict";

// Command line: build the ideological work plan for one year.
//   node generate.js --year 2027 --out <file.docx> [--agree "<position>" --agree-name "<I.O. Surname>"]

const fs = require("node:fs/promises");
const path = require("node:path");
const { buildPlan } = require("./plan_content");
const { planToBuffer } = require("./plan_docx");

const USAGE = "usage: node generate.js --year <yyyy> --out <file.docx> [--agree <position> --agree-name <I.O. Surname>]";

function parseArgs(argv) {
  const options = {};
  for (let i = 0; i < argv.length; i += 2) {
    const key = argv[i];
    const value = argv[i + 1];
    if (!key || value === undefined) {
      throw new Error(`unpaired argument ${JSON.stringify(key)}\n${USAGE}`);
    }
    options[key.replace(/^--/, "")] = value;
  }
  if (!/^\d{4}$/.test(options.year ?? "")) {
    throw new Error(`--year must be a four-digit number\n${USAGE}`);
  }
  if (!options.out) {
    throw new Error(`--out is required\n${USAGE}`);
  }
  if (Boolean(options.agree) !== Boolean(options["agree-name"])) {
    throw new Error(`--agree and --agree-name must be used together\n${USAGE}`);
  }
  return options;
}

async function main(argv) {
  const options = parseArgs(argv);
  const plan = buildPlan(Number(options.year));
  const agreed = options.agree ? { position: options.agree, name: options["agree-name"] } : undefined;

  const out = path.resolve(options.out);
  await fs.mkdir(path.dirname(out), { recursive: true });
  await fs.writeFile(out, await planToBuffer(plan, { agreed }));

  const rows = plan.sections.reduce((sum, section) => sum + section.rows.length, 0);
  const name = plan.sections
    .filter((section) => section.rows.length > 0)
    .map((section) => `${section.number}. ${section.rows.length}`)
    .join(", ");
  console.log(`${out}\nyear ${plan.year}: ${rows} events in sections ${name}${agreed ? ", with the agreed stamp" : ""}`);
}

if (require.main === module) {
  main(process.argv.slice(2)).catch((error) => {
    console.error(error.message);
    process.exit(1);
  });
}

module.exports = { parseArgs };
