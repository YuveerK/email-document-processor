/**
 * fetch_emails.js
 * - Detailed logging to BOTH console + a log file (pretty + timestamped)
 * - OPTION B: YEARS_TO_INCLUDE=ALL or "2025,2026"
 * - Graph pagination supported
 */

const msal = require("@azure/msal-node");
const { Client } = require("@microsoft/microsoft-graph-client");
require("isomorphic-fetch");
const dotenv = require("dotenv");
const fs = require("fs");
const path = require("path");
const pdf = require("pdf-parse-fork");
const { Ollama } = require("ollama");

dotenv.config();

// -------------------- Config --------------------
const SENDER_EMAIL = process.env.SENDER_EMAIL || "jackie.krog@gmail.com";

// OPTION B: YEARS_TO_INCLUDE=ALL to process all years, otherwise "2025,2026"
const YEARS_TO_INCLUDE_RAW = (process.env.YEARS_TO_INCLUDE || "2025,2026")
  .trim()
  .toUpperCase();

const YEARS_TO_INCLUDE =
  YEARS_TO_INCLUDE_RAW === "ALL"
    ? null
    : new Set(
        YEARS_TO_INCLUDE_RAW.split(",")
          .map((x) => Number(x.trim()))
          .filter((n) => Number.isFinite(n)),
      );

const CACHE_PATH = path.join(__dirname, "cache.json");
const DOWNLOAD_DIR =
  process.env.DOWNLOAD_DIR || path.join(__dirname, "downloaded_attachments");

const OLLAMA_HOST = process.env.OLLAMA_HOST || "http://127.0.0.1:11434";
const OLLAMA_MODEL = process.env.OLLAMA_MODEL || "llama3";
const OLLAMA_TIMEOUT_MS = Number(process.env.OLLAMA_TIMEOUT_MS || 15_000);

// Log controls
const LOG_LEVEL = (process.env.LOG_LEVEL || "DEBUG").toUpperCase();
const LEVELS = { DEBUG: 10, INFO: 20, WARN: 30, ERROR: 40 };
const MIN_LEVEL = LEVELS[LOG_LEVEL] ?? LEVELS.DEBUG;

// Log file path (auto-created)
const LOG_DIR = process.env.LOG_DIR || path.join(__dirname, "logs");
const RUN_ID = new Date().toISOString().replace(/[:.]/g, "-");
const LOG_FILE_PATH =
  process.env.LOG_FILE_PATH || path.join(LOG_DIR, `fetch_emails_${RUN_ID}.log`);

// -------------------- Logger (console + file) --------------------
function ensureDir(dir) {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
}

ensureDir(DOWNLOAD_DIR);
ensureDir(LOG_DIR);

function ts() {
  // ISO is clean + sortable
  return new Date().toISOString();
}

function padRight(str, len) {
  const s = String(str);
  return s.length >= len ? s : s + " ".repeat(len - s.length);
}

function line(char = "─", width = 86) {
  return char.repeat(width);
}

function writeToFile(text) {
  fs.appendFileSync(LOG_FILE_PATH, text + "\n", "utf8");
}

function formatLog(level, msg) {
  // Pretty single-line format for file + console
  // Example:
  // 2026-02-12T12:34:56.789Z  INFO  GRAPH   │ Requesting page 2...
  const time = ts();
  const lvl = padRight(level, 5);
  return `${time}  ${lvl}  ${msg}`;
}

function log(level, msg) {
  const lvlValue = LEVELS[level] ?? 999;
  if (lvlValue < MIN_LEVEL) return;

  const formatted = formatLog(level, msg);

  // Console
  console.log(formatted);

  // File
  writeToFile(formatted);
}

function logStep(step, msg) {
  log("INFO", `${padRight(step, 6)} │ ${msg}`);
}

function banner(title) {
  log("INFO", line("═"));
  log("INFO", `║ ${title}`);
  log("INFO", line("═"));
}

function section(title) {
  log("INFO", "");
  log("INFO", line("─"));
  log("INFO", `▶ ${title}`);
  log("INFO", line("─"));
}

function kv(key, value) {
  log("INFO", `• ${padRight(key, 24)} : ${value}`);
}

// -------------------- Boot banner --------------------
banner("FETCH EMAILS RUN START");
kv("Log file", LOG_FILE_PATH);
kv("Sender email", SENDER_EMAIL);
kv(
  "Years included",
  YEARS_TO_INCLUDE ? Array.from(YEARS_TO_INCLUDE).sort().join(", ") : "ALL",
);
kv("Download dir", DOWNLOAD_DIR);
kv("Ollama host", OLLAMA_HOST);
kv("Ollama model", OLLAMA_MODEL);
kv("Log level", LOG_LEVEL);
log("INFO", line("═"));

// -------------------- Ollama --------------------
const ollama = new Ollama({ host: OLLAMA_HOST });

// -------------------- MSAL Cache Plugin --------------------
const cachePlugin = {
  beforeCacheAccess: async (cacheContext) => {
    log("DEBUG", `MSAL     │ beforeCacheAccess`);
    if (fs.existsSync(CACHE_PATH)) {
      const raw = fs.readFileSync(CACHE_PATH, "utf-8");
      cacheContext.tokenCache.deserialize(raw);
      log(
        "DEBUG",
        `MSAL     │ cache loaded (${raw.length} chars) from ${CACHE_PATH}`,
      );
    } else {
      log("DEBUG", `MSAL     │ cache not found at ${CACHE_PATH} (first run?)`);
    }
  },
  afterCacheAccess: async (cacheContext) => {
    log("DEBUG", `MSAL     │ afterCacheAccess`);
    if (cacheContext.cacheHasChanged) {
      const serialized = cacheContext.tokenCache.serialize();
      fs.writeFileSync(CACHE_PATH, serialized);
      log(
        "INFO",
        `MSAL     │ cache updated (${serialized.length} chars) at ${CACHE_PATH}`,
      );
    } else {
      log("DEBUG", `MSAL     │ cache unchanged`);
    }
  },
};

const pca = new msal.PublicClientApplication({
  auth: {
    clientId: process.env.CLIENT_ID,
    authority: "https://login.microsoftonline.com/common",
  },
  cache: { cachePlugin },
});

// -------------------- Auth --------------------
async function getAuthenticatedClient() {
  section("AUTH");

  logStep("AUTH", "Preparing authenticated Microsoft Graph client...");

  const tokenCache = pca.getTokenCache();
  const accounts = await tokenCache.getAllAccounts();
  log("INFO", `AUTH     │ accounts in cache: ${accounts.length}`);

  if (accounts.length > 0) {
    log(
      "INFO",
      `AUTH     │ trying silent token for: ${
        accounts[0].username || "cached account"
      }`,
    );
    try {
      const response = await pca.acquireTokenSilent({
        account: accounts[0],
        scopes: ["User.Read", "Mail.Read"],
      });

      log("INFO", "AUTH     │ silent token acquisition succeeded");
      return Client.init({
        authProvider: (done) => done(null, response.accessToken),
      });
    } catch (e) {
      log("WARN", `AUTH     │ silent token failed: ${e.message}`);
    }
  }

  log("INFO", "AUTH     │ using Device Code flow...");
  const response = await pca.acquireTokenByDeviceCode({
    deviceCodeCallback: (res) => log("INFO", `AUTH     │ ${res.message}`),
    scopes: ["User.Read", "Mail.Read"],
  });

  log("INFO", "AUTH     │ Device Code flow succeeded");
  return Client.init({
    authProvider: (done) => done(null, response.accessToken),
  });
}

// -------------------- Helpers --------------------
function safeYear(receivedDateTime) {
  const d = new Date(receivedDateTime);
  if (Number.isNaN(d.getTime())) return null;
  return d.getFullYear();
}

function safeDatePrefix(receivedDateTime) {
  const d = new Date(receivedDateTime);
  if (Number.isNaN(d.getTime())) return "unknown-date";
  return d.toISOString().split("T")[0];
}

function sanitizeFileName(name) {
  return name.replace(/[<>:"/\\|?*\x00-\x1F]/g, "_").trim();
}

// Graph pagination for /me/messages
async function fetchAllMessagesFromSender(client, senderEmail) {
  section("GRAPH: FETCH MESSAGES");

  logStep("GRAPH", `Fetching messages from sender: ${senderEmail}`);
  const messages = [];

  let request = client
    .api("/me/messages")
    .filter(`from/emailAddress/address eq '${senderEmail}'`)
    .select("id,subject,receivedDateTime,hasAttachments")
    .top(999);

  let page = 1;

  while (true) {
    log("INFO", `GRAPH    │ requesting page ${page}...`);
    const res = await request.get();

    const count = res?.value?.length || 0;
    log("INFO", `GRAPH    │ page ${page} returned ${count} messages`);

    if (count > 0) messages.push(...res.value);

    const nextLink = res["@odata.nextLink"];
    if (!nextLink) {
      log("INFO", "GRAPH    │ no @odata.nextLink — pagination finished");
      break;
    }

    log("DEBUG", "GRAPH    │ nextLink found (continuing pagination)");
    request = client.api(nextLink);
    page++;
  }

  log("INFO", `GRAPH    │ total messages fetched: ${messages.length}`);
  return messages;
}

// -------------------- Classification --------------------
async function classifyFile(filePath) {
  const base = path.basename(filePath);

  log("DEBUG", `CLASSIFY │ start: ${base}`);

  try {
    const dataBuffer = fs.readFileSync(filePath);
    log(
      "DEBUG",
      `CLASSIFY │ buffer size = ${dataBuffer.length} bytes (${base})`,
    );

    const pdfData = await pdf(dataBuffer);
    const rawText = pdfData.text || "";
    log(
      "DEBUG",
      `CLASSIFY │ extracted text length = ${rawText.length} chars (${base})`,
    );

    const textSnippet = rawText.substring(0, 5000).replace(/\s+/g, " ").trim();
    if (!textSnippet) {
      log("WARN", `CLASSIFY │ EMPTY_PDF (no text extracted) (${base})`);
      return "EMPTY_PDF";
    }

    log(
      "DEBUG",
      `CLASSIFY │ snippet preview: "${textSnippet.slice(0, 120)}..." (${base})`,
    );

    // Ollama call with timeout + fallback
    try {
      log(
        "INFO",
        `CLASSIFY │ Ollama -> model=${OLLAMA_MODEL} timeout=${OLLAMA_TIMEOUT_MS}ms (${base})`,
      );

      const controller = new AbortController();
      const timeout = setTimeout(() => controller.abort(), OLLAMA_TIMEOUT_MS);

      const response = await ollama.generate({
        model: OLLAMA_MODEL,
        prompt: `Classify the following text as INVOICE or QUOTE. Respond with ONLY the word.\n\nText:\n${textSnippet}`,
        stream: false,
        signal: controller.signal,
      });

      clearTimeout(timeout);

      const raw = (response?.response || "").trim();
      const category = raw.toUpperCase();

      log("INFO", `CLASSIFY │ ollama raw="${raw}" (${base})`);

      if (category.includes("INVOICE")) return "INVOICE";
      if (category.includes("QUOTE")) return "QUOTE";
      return "OTHER";
    } catch (aiErr) {
      log("WARN", `CLASSIFY │ Ollama failed: ${aiErr.message} (${base})`);
      log("WARN", `CLASSIFY │ fallback keyword rules (${base})`);

      const t = textSnippet.toLowerCase();

      const looksLikeInvoice =
        t.includes("tax invoice") ||
        (t.includes("invoice") &&
          (t.includes("vat") ||
            t.includes("invoice no") ||
            t.includes("inv no")));

      const looksLikeQuote =
        t.includes("quotation") ||
        t.includes("quote") ||
        t.includes("estimate") ||
        t.includes("valid until");

      if (looksLikeInvoice && !looksLikeQuote) return "INVOICE";
      if (looksLikeQuote && !looksLikeInvoice) return "QUOTE";

      return "OTHER";
    }
  } catch (err) {
    log("ERROR", `CLASSIFY │ PDF parse failed: ${err.message} (${base})`);
    return "ERROR_PARSING";
  } finally {
    log("DEBUG", `CLASSIFY │ end: ${base}`);
  }
}

// -------------------- Main --------------------
async function fetchAndDownloadEmails() {
  const startTime = Date.now();

  const stats = {
    emailsTotalFromSender: 0,
    emailsAfterYearFilter: 0,
    emailsWithAttachments: 0,
    attachmentsTotal: 0,
    pdfs: 0,
    invoices: 0,
    quotes: 0,
    otherPdfs: 0,
    emptyPdfs: 0,
    nonPdfFiles: 0,
    errors: 0,
  };

  try {
    section("START");
    logStep("1/5", "Authenticating...");
    const client = await getAuthenticatedClient();

    logStep("2/5", `Fetching all messages from ${SENDER_EMAIL}...`);
    const allMessages = await fetchAllMessagesFromSender(client, SENDER_EMAIL);
    stats.emailsTotalFromSender = allMessages.length;

    section("FILTERING");

    let filtered = allMessages.filter(
      (msg) => safeYear(msg.receivedDateTime) !== null,
    );

    if (YEARS_TO_INCLUDE) {
      filtered = filtered.filter((msg) =>
        YEARS_TO_INCLUDE.has(safeYear(msg.receivedDateTime)),
      );
      log(
        "INFO",
        `FILTER   │ keeping years: ${Array.from(YEARS_TO_INCLUDE).sort().join(", ")}`,
      );
    } else {
      log("INFO", "FILTER   │ keeping ALL years");
    }

    stats.emailsAfterYearFilter = filtered.length;
    log(
      "INFO",
      `FILTER   │ emails after year filter: ${stats.emailsAfterYearFilter}/${stats.emailsTotalFromSender}`,
    );

    const emailsWithAttachments = filtered.filter(
      (msg) => msg.hasAttachments === true,
    );
    stats.emailsWithAttachments = emailsWithAttachments.length;

    log(
      "INFO",
      `FILTER   │ emails with attachments: ${stats.emailsWithAttachments}/${stats.emailsAfterYearFilter}`,
    );

    if (emailsWithAttachments.length === 0) {
      log(
        "WARN",
        "FILTER   │ No emails with attachments found. Task finished.",
      );
      return;
    }

    section("DOWNLOAD + CLASSIFY");
    logStep("3/5", `Processing ${emailsWithAttachments.length} emails...`);

    let emailIndex = 0;

    for (const msg of emailsWithAttachments) {
      emailIndex++;

      const year = safeYear(msg.receivedDateTime);
      const datePrefix = safeDatePrefix(msg.receivedDateTime);
      const subject = msg.subject || "(no subject)";

      log(
        "INFO",
        `EMAIL    │ ${emailIndex}/${emailsWithAttachments.length} | ${datePrefix} | ${year} | "${subject}"`,
      );
      log(
        "DEBUG",
        `EMAIL    │ id=${msg.id} hasAttachments=${msg.hasAttachments}`,
      );

      log("DEBUG", `EMAIL    │ fetching attachments...`);
      const attachmentsRes = await client
        .api(`/me/messages/${msg.id}/attachments`)
        .get();

      const attachmentCount = attachmentsRes?.value?.length || 0;
      log("INFO", `EMAIL    │ attachments found: ${attachmentCount}`);

      if (attachmentCount === 0) continue;

      let attachmentIndex = 0;

      for (const attachment of attachmentsRes.value) {
        attachmentIndex++;

        const odataType = attachment["@odata.type"];
        const name = attachment.name || `attachment_${attachmentIndex}`;
        const safeName = sanitizeFileName(name);

        log(
          "DEBUG",
          `ATTACH   │ ${emailIndex}.${attachmentIndex} name="${safeName}" type="${odataType}"`,
        );

        if (odataType !== "#microsoft.graph.fileAttachment") {
          log(
            "WARN",
            `ATTACH   │ ${emailIndex}.${attachmentIndex} skipping non-file attachment type: ${odataType}`,
          );
          continue;
        }

        stats.attachmentsTotal++;

        const fileName = `${datePrefix}_${safeName}`;
        const isPdf = fileName.toLowerCase().endsWith(".pdf");
        const tempPath = path.join(DOWNLOAD_DIR, fileName);

        log(
          "INFO",
          `ATTACH   │ ${emailIndex}.${attachmentIndex} saving -> ${tempPath}`,
        );

        const contentBytesLen = (attachment.contentBytes || "").length;
        log(
          "DEBUG",
          `ATTACH   │ ${emailIndex}.${attachmentIndex} contentBytes length=${contentBytesLen}`,
        );

        const buffer = Buffer.from(attachment.contentBytes, "base64");
        fs.writeFileSync(tempPath, buffer);

        log(
          "INFO",
          `ATTACH   │ ${emailIndex}.${attachmentIndex} saved (${buffer.length} bytes)`,
        );

        if (isPdf) {
          stats.pdfs++;
          log(
            "INFO",
            `PDF      │ ${emailIndex}.${attachmentIndex} classify -> ${fileName}`,
          );

          const category = await classifyFile(tempPath);

          const categoryDir = path.join(DOWNLOAD_DIR, category);
          ensureDir(categoryDir);

          const finalPath = path.join(categoryDir, fileName);
          log(
            "INFO",
            `PDF      │ ${emailIndex}.${attachmentIndex} move -> ${finalPath}`,
          );
          fs.renameSync(tempPath, finalPath);

          if (category === "INVOICE") stats.invoices++;
          else if (category === "QUOTE") stats.quotes++;
          else if (category === "EMPTY_PDF") stats.emptyPdfs++;
          else if (category === "ERROR_PARSING") stats.errors++;
          else stats.otherPdfs++;

          log(
            "INFO",
            `PDF      │ ${emailIndex}.${attachmentIndex} done category=${category}`,
          );
        } else {
          stats.nonPdfFiles++;
          log(
            "INFO",
            `FILE     │ ${emailIndex}.${attachmentIndex} non-PDF saved: ${fileName}`,
          );
        }
      }
    }

    section("SUMMARY");
    logStep("4/5", "Generating summary...");

    const duration = ((Date.now() - startTime) / 1000).toFixed(1);

    log("INFO", line("═"));
    log("INFO", "SUMMARY  │ RESULTS");
    log("INFO", line("═"));
    log("INFO", `SUMMARY  │ Duration                 : ${duration}s`);
    log("INFO", `SUMMARY  │ Sender                   : ${SENDER_EMAIL}`);
    log(
      "INFO",
      `SUMMARY  │ Years included           : ${
        YEARS_TO_INCLUDE
          ? Array.from(YEARS_TO_INCLUDE).sort().join(", ")
          : "ALL"
      }`,
    );
    log("INFO", line("─"));
    log(
      "INFO",
      `SUMMARY  │ Emails fetched (sender)  : ${stats.emailsTotalFromSender}`,
    );
    log(
      "INFO",
      `SUMMARY  │ Emails after year filter : ${stats.emailsAfterYearFilter}`,
    );
    log(
      "INFO",
      `SUMMARY  │ Emails w/ attachments    : ${stats.emailsWithAttachments}`,
    );
    log("INFO", line("─"));
    log(
      "INFO",
      `SUMMARY  │ Attachments downloaded   : ${stats.attachmentsTotal}`,
    );
    log("INFO", `SUMMARY  │ PDFs processed           : ${stats.pdfs}`);
    log("INFO", `SUMMARY  │   - Invoices             : ${stats.invoices}`);
    log("INFO", `SUMMARY  │   - Quotes               : ${stats.quotes}`);
    log("INFO", `SUMMARY  │   - Other PDFs           : ${stats.otherPdfs}`);
    log("INFO", `SUMMARY  │   - Empty PDFs           : ${stats.emptyPdfs}`);
    log("INFO", `SUMMARY  │ Non-PDF files            : ${stats.nonPdfFiles}`);
    log("INFO", `SUMMARY  │ PDF parse errors         : ${stats.errors}`);
    log("INFO", line("─"));
    log("INFO", `SUMMARY  │ Output folder            : ${DOWNLOAD_DIR}`);
    log("INFO", `SUMMARY  │ Log file                 : ${LOG_FILE_PATH}`);
    log("INFO", line("═"));

    logStep("5/5", "Done ✅");
    log("INFO", "RUN      │ Finished successfully");
    log("INFO", line("═"));
  } catch (error) {
    log("ERROR", `RUN      │ [CRITICAL ERROR] ${error.message}`);
    log("ERROR", error.stack || String(error));
    log("ERROR", `RUN      │ Log file: ${LOG_FILE_PATH}`);
  }
}

fetchAndDownloadEmails();
