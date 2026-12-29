"use strict";

// Renders the open questions as Markdown. Numbers match the red [n] marks of the draft.

const preferredOrder = (data, order) => {
  const preferred = (data.meta && data.meta.numbering) || [];
  return [...preferred.filter((key) => order.includes(key)), ...order.filter((key) => !preferred.includes(key))];
};

function renderQuestions(data, order) {
  const roots = preferredOrder(data, order);
  const year = data.meta.report_year;
  const legend =
    "В черновике паспорта красная отметка [n] означает, что на этом месте нужны данные (вопрос n ниже). " +
    (roots.some((key) => data.questions[key] && data.questions[key].assumed)
      ? "Розовым выделены данные из открытого источника, которые нужно подтвердить, жёлтым – предварительные формулировки."
      : "Жёлтым выделено всё, что добавлено в форму: данные из документов организации и предварительные формулировки.");
  const lines = [
    `# Вопросы к руководству: радиационно-гигиенический паспорт за ${year} год`,
    "",
    legend,
    "",
  ];
  if (roots.length === 0) {
    lines.push("Открытых вопросов нет: все данные предоставлены.");
    return lines.join("\n");
  }
  lines.push(`Открытых вопросов: ${roots.length}.`, "");
  roots.forEach((root, index) => {
    const question = data.questions[root];
    lines.push(`## ${index + 1}. ${question.title}`, "", question.need);
    if (question.assumed) {
      const assumed = typeof question.assumed === "object" ? Object.values(question.assumed).join("; ") : question.assumed;
      lines.push("", `Предварительно (${question.source || "нужно подтвердить"}): ${assumed}.`);
    }
    lines.push("");
  });
  if (Array.isArray(data.confirmations) && data.confirmations.length > 0) {
    lines.push("## Подтвердить или поправить (жёлтые формулировки в черновике)", "");
    data.confirmations.forEach((text) => lines.push(`- ${text}`));
    lines.push("");
  }
  return lines.join("\n");
}

module.exports = { renderQuestions, preferredOrder };
