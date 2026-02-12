const fs = require("fs");
const path = require("path");
const pdf = require("pdf-parse-fork");
const { ollamaClassify } = require("./ollamaClient");

function keywordFallback(textSnippet) {
  const t = textSnippet.toLowerCase();

  const looksLikeInvoice =
    t.includes("tax invoice") ||
    (t.includes("invoice") &&
      (t.includes("vat") || t.includes("invoice no") || t.includes("inv no")));

  const looksLikeQuote =
    t.includes("quotation") ||
    t.includes("quote") ||
    t.includes("estimate") ||
    t.includes("valid until");

  if (looksLikeInvoice && !looksLikeQuote) return "INVOICE";
  if (looksLikeQuote && !looksLikeInvoice) return "QUOTE";
  return "OTHER";
}

async function classifyPdf({
  filePath,
  ollama,
  model,
  timeoutMs,
  log,
  snippetChars = 5000,
}) {
  const base = path.basename(filePath);
  const label = `CLASSIFY │ ${base}`;

  log("DEBUG", `${label} │ start`);

  try {
    const dataBuffer = fs.readFileSync(filePath);
    log("DEBUG", `${label} │ buffer size = ${dataBuffer.length} bytes`);

    const pdfData = await pdf(dataBuffer);
    const rawText = pdfData.text || "";
    log("DEBUG", `${label} │ extracted text length = ${rawText.length}`);

    const textSnippet = rawText
      .substring(0, snippetChars)
      .replace(/\s+/g, " ")
      .trim();
    if (!textSnippet) {
      log("WARN", `${label} │ EMPTY_PDF (no text extracted)`);
      return "EMPTY_PDF";
    }

    // Ollama primary
    try {
      const raw = await ollamaClassify({
        ollama,
        model,
        timeoutMs,
        log,
        label,
        prompt: `Classify the following text as INVOICE or QUOTE. Respond with ONLY the word.\n\nText:\n${textSnippet}`,
      });

      const category = raw.toUpperCase();
      log("INFO", `${label} │ ollama raw="${raw}"`);

      if (category.includes("INVOICE")) return "INVOICE";
      if (category.includes("QUOTE")) return "QUOTE";
      return "OTHER";
    } catch (aiErr) {
      log("WARN", `${label} │ Ollama failed: ${aiErr.message}`);
      log("WARN", `${label} │ fallback keyword rules`);
      return keywordFallback(textSnippet);
    }
  } catch (err) {
    log("ERROR", `${label} │ PDF parse failed: ${err.message}`);
    return "ERROR_PARSING";
  } finally {
    log("DEBUG", `${label} │ end`);
  }
}

module.exports = { classifyPdf };
