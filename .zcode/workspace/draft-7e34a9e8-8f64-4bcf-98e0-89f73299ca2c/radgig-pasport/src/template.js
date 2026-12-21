"use strict";

// Resolves {{key}} and {{key.path}} tokens of the value layer against the answers.
//
// A token's root names one question. An answered root is looked up in `answers`,
// otherwise the question's `assumed` draft is used, otherwise the token is missing.
// Every root that is not fully answered gets a number, so the red [n] marks in the
// draft and the question list cannot drift apart.

const TOKEN = /\{\{\s*([A-Za-z0-9_]+)(?:\.([A-Za-z0-9_]+))?\s*\}\}/g;

const STATUS = Object.freeze({
  TEXT: "text", // draft wording typed by the author, no data behind it
  ANSWERED: "answered",
  ASSUMED: "assumed",
  MISSING: "missing",
});

const isFilled = (value) => value !== undefined && value !== null && String(value) !== "";
const has = (obj, key) => Object.prototype.hasOwnProperty.call(obj, key);

function getMember(value, path) {
  if (value === undefined || value === null || path === undefined) {
    return value;
  }
  if (Array.isArray(value)) {
    const index = Number(path);
    return Number.isInteger(index) ? value[index] : undefined;
  }
  if (typeof value === "object") {
    return value[path];
  }
  return undefined;
}

function toText(value) {
  if (typeof value === "string") {
    return value;
  }
  if (typeof value === "number" && Number.isFinite(value)) {
    return String(value);
  }
  throw new Error(`A value used inside text must be a string or a finite number, got ${JSON.stringify(value)}`);
}

class Resolver {
  // `numbering` is the preferred order of the roots; `final` makes unresolved tokens an error.
  constructor(questions, answers, { numbering = [], final = false } = {}) {
    this.questions = questions || {};
    this.answers = answers || {};
    this.numbering = new Map(numbering.filter((key) => key in (questions || {})).map((key, index) => [key, index + 1]));
    this.final = Boolean(final);
    this.order = []; // roots in order of first appearance
    this.errors = [];
    this.scope = null;
  }

  // Binds `root` to one element of a list answer for the duration of `fn`.
  withElement(root, element, fn) {
    const previous = this.scope;
    this.scope = { root, element };
    try {
      return fn();
    } finally {
      this.scope = previous;
    }
  }

  lookup(root, path) {
    const bound = this.scope && this.scope.root === root;
    const source = bound ? this.scope.element : has(this.answers, root) ? this.answers[root] : undefined;
    if (source !== undefined) {
      const value = getMember(source, path);
      return isFilled(value) ? { status: STATUS.ANSWERED, value } : { status: STATUS.MISSING };
    }
    const question = has(this.questions, root) ? this.questions[root] : undefined;
    if (question && has(question, "assumed")) {
      const value = getMember(question.assumed, path);
      if (isFilled(value)) {
        return { status: STATUS.ASSUMED, value };
      }
    }
    return { status: STATUS.MISSING };
  }

  number(root) {
    if (!this.order.includes(root)) {
      this.order.push(root);
    }
    return this.numbering.get(root) || this.order.indexOf(root) + 1;
  }

  // Splits a template string into ordered segments:
  //   { kind: TEXT | ANSWERED | ASSUMED, text } and { kind: ASSUMED | MISSING, n }
  segments(template) {
    const out = [];
    if (template === undefined || template === null) {
      return out;
    }
    const text = toText(template);
    let cursor = 0;
    TOKEN.lastIndex = 0;
    for (let match = TOKEN.exec(text); match !== null; match = TOKEN.exec(text)) {
      if (match.index > cursor) {
        out.push({ kind: STATUS.TEXT, text: text.slice(cursor, match.index) });
      }
      const found = this.lookup(match[1], match[2]);
      if (found.status === STATUS.ANSWERED) {
        out.push({ kind: STATUS.ANSWERED, text: toText(found.value) });
      } else {
        // An assumed draft is a placeholder too: it never reaches the final document unconfirmed.
        const n = this.number(match[1]);
        if (found.status === STATUS.ASSUMED) {
          out.push({ kind: STATUS.ASSUMED, text: toText(found.value), n });
        } else {
          out.push({ kind: STATUS.MISSING, n });
        }
        if (this.final) {
          const reason = found.status === STATUS.ASSUMED ? "is only assumed, not confirmed by an answer" : "is not answered";
          this.errors.push(`"${match[1]}" ${reason}`);
        }
      }
      cursor = match.index + match[0].length;
    }
    if (cursor < text.length) {
      out.push({ kind: STATUS.TEXT, text: text.slice(cursor) });
    }
    return out;
  }

  // Resolves row templates. Without `repeat` a template yields one row; with it,
  // one row per element of the list answered or assumed for that root.
  rowsFor(templates, repeat) {
    if (!repeat) {
      return [templates.map((cell) => this.segments(cell))];
    }
    const source = has(this.answers, repeat)
      ? this.answers[repeat]
      : has(this.questions, repeat) && has(this.questions[repeat], "assumed")
        ? this.questions[repeat].assumed
        : undefined;
    if (!Array.isArray(source)) {
      if (this.final) {
        this.errors.push(`"${repeat}" must be answered with a list`);
      }
      return [templates.map((cell) => this.segments(cell))];
    }
    return source.map((element) =>
      this.withElement(repeat, element, () => templates.map((cell) => this.segments(cell))),
    );
  }

  // Fails the final build when anything is left unresolved.
  assertFinal() {
    if (!this.final || this.errors.length === 0) {
      return;
    }
    throw new Error(`Unresolved placeholders in the final build:\n  - ${[...new Set(this.errors)].join("\n  - ")}`);
  }
}

// "Иванов Иван Иванович" -> "И.И.Иванов"; anything that is not three words is returned as is.
function initialsAndSurname(name) {
  const parts = String(name || "")
    .trim()
    .split(/\s+/);
  if (parts.length !== 3) {
    return String(name || "").trim();
  }
  return `${parts[1][0]}.${parts[2][0]}.${parts[0]}`;
}

module.exports = { Resolver, STATUS, initialsAndSurname };
