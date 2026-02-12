const { Ollama } = require("ollama");

function createOllamaClient({ host }) {
  return new Ollama({ host });
}

async function ollamaClassify({
  ollama,
  model,
  timeoutMs,
  prompt,
  log,
  label,
}) {
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), timeoutMs);

  try {
    log("INFO", `${label} │ Ollama -> model=${model} timeout=${timeoutMs}ms`);

    const response = await ollama.generate({
      model,
      prompt,
      stream: false,
      signal: controller.signal,
    });

    const raw = (response?.response || "").trim();
    return raw;
  } finally {
    clearTimeout(timeout);
  }
}

module.exports = { createOllamaClient, ollamaClassify };
