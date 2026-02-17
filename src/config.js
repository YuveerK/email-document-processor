const path = require("path");

function parseYears(raw) {
  const cleaned = String(raw || "2025,2026")
    .trim()
    .toUpperCase();
  if (cleaned === "ALL") return null;

  const years = cleaned
    .split(",")
    .map((x) => Number(x.trim()))
    .filter((n) => Number.isFinite(n));

  return new Set(years);
}

const RUN_ID = new Date().toISOString().replace(/[:.]/g, "-");

module.exports = {
  RUN_ID,

  SENDER_EMAIL: process.env.SENDER_EMAIL || "jackie.krog@gmail.com",

  YEARS_TO_INCLUDE_RAW: process.env.YEARS_TO_INCLUDE || "2025,2026",
  YEARS_TO_INCLUDE: parseYears(process.env.YEARS_TO_INCLUDE),

  DOWNLOAD_DIR:
    process.env.DOWNLOAD_DIR ||
    path.join(__dirname, "..", "downloaded_attachments"),

  LOG_LEVEL: (process.env.LOG_LEVEL || "DEBUG").toUpperCase(),
  LOG_DIR: process.env.LOG_DIR || path.join(__dirname, "..", "logs"),
  LOG_FILE_PATH:
    process.env.LOG_FILE_PATH ||
    path.join(
      process.env.LOG_DIR || path.join(__dirname, "..", "logs"),
      `fetch_emails_${RUN_ID}.log`,
    ),

  CACHE_PATH:
    process.env.CACHE_PATH || path.join(__dirname, "..", "cache.json"),

  CLIENT_ID: process.env.CLIENT_ID,
  AUTHORITY:
    process.env.AUTHORITY || "https://login.microsoftonline.com/common",

  // Graph tuning
  GRAPH_PAGE_SIZE: Number(process.env.GRAPH_PAGE_SIZE || 50), // much safer than 999
  ATTACH_CONCURRENCY: Number(process.env.ATTACH_CONCURRENCY || 3),
  CLASSIFY_CONCURRENCY: Number(process.env.CLASSIFY_CONCURRENCY || 2),

  // Ollama
  OLLAMA_HOST: process.env.OLLAMA_HOST || "http://127.0.0.1:11434",
  OLLAMA_MODEL: process.env.OLLAMA_MODEL || "llama3",
  OLLAMA_TIMEOUT_MS: Number(process.env.OLLAMA_TIMEOUT_MS || 15_000),

  DATABASE_URL: process.env.DATABASE_URL || "",
  DB_LOGGING_ENABLED:
    (process.env.DB_LOGGING_ENABLED || "true").toLowerCase() === "true",
};
