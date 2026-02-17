const path = require("path");
require("dotenv").config({ path: path.resolve(__dirname, "..", ".env") });

const fs = require("fs");

const config = require("./config");
const { createLogger } = require("./logger");
const { ensureDir } = require("./utils/fs");
const { safeYear, safeDatePrefix } = require("./utils/date");
const { sanitizeFileName } = require("./utils/filename");
const { promisePool } = require("./utils/promisePool");

const { createMsalClient } = require("./auth/msalClient");
const { getAuthenticatedGraphClient } = require("./auth/getGraphClient");

const { fetchAllMessagesFromSender } = require("./graph/fetchMessages");
const {
  fetchAttachmentMetas,
  fetchFileAttachmentContent,
} = require("./graph/fetchAttachments");

const { createOllamaClient } = require("./classify/ollamaClient");
const { classifyPdf } = require("./classify/classifyPdf");
const { createPrismaClient } = require("./db/prismaClient");
const { createDbLogWriter } = require("./db/logWriter");

function getFileExt(fileName) {
  if (!fileName || !fileName.includes(".")) return null;
  return fileName.split(".").pop().toLowerCase();
}

async function run() {
  const prisma =
    config.DB_LOGGING_ENABLED && config.DATABASE_URL
      ? createPrismaClient({ databaseUrl: config.DATABASE_URL })
      : null;
  const dbLogWriter = createDbLogWriter({
    prisma,
    runId: config.RUN_ID,
    minLevel: config.LOG_LEVEL,
  });

  const logger = createLogger({
    level: config.LOG_LEVEL,
    logDir: config.LOG_DIR,
    logFilePath: config.LOG_FILE_PATH,
    onLog: dbLogWriter
      ? ({ level, message, formatted, loggedAt, meta }) =>
          dbLogWriter.write({ level, message, formatted, loggedAt, meta })
      : null,
  });
  const { log, banner, section, step, kv, line } = logger;

  ensureDir(config.DOWNLOAD_DIR);
  ensureDir(config.LOG_DIR);

  banner("FETCH EMAILS RUN START");
  kv("Log file", config.LOG_FILE_PATH);
  kv("Sender email", config.SENDER_EMAIL);
  kv(
    "Years included",
    config.YEARS_TO_INCLUDE
      ? Array.from(config.YEARS_TO_INCLUDE).sort().join(", ")
      : "ALL",
  );
  kv("Download dir", config.DOWNLOAD_DIR);
  kv("Ollama host", config.OLLAMA_HOST);
  kv("Ollama model", config.OLLAMA_MODEL);
  kv("Log level", config.LOG_LEVEL);
  kv(
    "DB logging",
    dbLogWriter ? "ENABLED (Prisma + MySQL)" : "DISABLED (no DATABASE_URL)",
  );
  log("INFO", line("â•"));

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

  const startTime = Date.now();

  try {
    section("AUTH");
    step("1/5", "Authenticating...");
    const pca = createMsalClient({
      clientId: config.CLIENT_ID,
      authority: config.AUTHORITY,
      cachePath: config.CACHE_PATH,
      log,
    });

    const client = await getAuthenticatedGraphClient({ pca, log });

    section("GRAPH: FETCH MESSAGES");
    step("2/5", `Fetching messages from ${config.SENDER_EMAIL}...`);
    const allMessages = await fetchAllMessagesFromSender({
      client,
      senderEmail: config.SENDER_EMAIL,
      pageSize: config.GRAPH_PAGE_SIZE,
      log,
    });
    stats.emailsTotalFromSender = allMessages.length;

    section("FILTERING");
    let filtered = allMessages.filter(
      (m) => safeYear(m.receivedDateTime) !== null,
    );

    if (config.YEARS_TO_INCLUDE) {
      filtered = filtered.filter((m) =>
        config.YEARS_TO_INCLUDE.has(safeYear(m.receivedDateTime)),
      );
      log(
        "INFO",
        `FILTER   â”‚ keeping years: ${Array.from(config.YEARS_TO_INCLUDE).sort().join(", ")}`,
      );
    } else {
      log("INFO", "FILTER   â”‚ keeping ALL years");
    }

    stats.emailsAfterYearFilter = filtered.length;
    log(
      "INFO",
      `FILTER   â”‚ emails after year filter: ${stats.emailsAfterYearFilter}/${stats.emailsTotalFromSender}`,
    );

    const emailsWithAttachments = filtered.filter(
      (m) => m.hasAttachments === true,
    );
    stats.emailsWithAttachments = emailsWithAttachments.length;

    log(
      "INFO",
      `FILTER   â”‚ emails with attachments: ${stats.emailsWithAttachments}/${stats.emailsAfterYearFilter}`,
    );

    if (emailsWithAttachments.length === 0) {
      log(
        "WARN",
        "FILTER   â”‚ No emails with attachments found. Task finished.",
      );
      return;
    }

    const ollama = createOllamaClient({ host: config.OLLAMA_HOST });

    section("DOWNLOAD + CLASSIFY");
    step("3/5", `Processing ${emailsWithAttachments.length} emails...`);

    // Process emails sequentially (stable logs), but attachments within an email concurrently
    let emailIndex = 0;

    for (const msg of emailsWithAttachments) {
      emailIndex++;

      const year = safeYear(msg.receivedDateTime);
      const datePrefix = safeDatePrefix(msg.receivedDateTime);
      const subject = msg.subject || "(no subject)";
      log("DEBUG", `EMAIL_META | messageId=${msg.id}`, {
        eventType: "email_meta",
        messageId: msg.id,
        emailSubject: subject,
        emailDate: msg.receivedDateTime,
        details: {
          emailIndex,
          totalEmails: emailsWithAttachments.length,
          hasAttachments: msg.hasAttachments,
          year,
          datePrefix,
        },
      });

      log(
        "INFO",
        `EMAIL    â”‚ ${emailIndex}/${emailsWithAttachments.length} | ${datePrefix} | ${year} | "${subject}"`,
      );
      log(
        "DEBUG",
        `EMAIL    â”‚ id=${msg.id} hasAttachments=${msg.hasAttachments}`,
      );

      const metasRes = await fetchAttachmentMetas({
        client,
        messageId: msg.id,
      });
      const metas = metasRes?.value || [];
      log("INFO", `EMAIL    â”‚ attachments found: ${metas.length}`);
      if (metas.length === 0) continue;

      // Only file attachments
      const fileMetas = metas.filter((a) => {
        if (a["@odata.type"])
          return a["@odata.type"] === "#microsoft.graph.fileAttachment";
        return typeof a.contentType === "string" && a.contentType.length > 0;
      });

      // Download + classify with concurrency
      await promisePool(
        fileMetas,
        config.ATTACH_CONCURRENCY,
        async (meta, i) => {
          const attachmentIndex = i + 1;

          const name = meta.name || `attachment_${attachmentIndex}`;
          const safeName = sanitizeFileName(name);
          const fileName = `${datePrefix}_${safeName}`;
          const isPdf = fileName.toLowerCase().endsWith(".pdf");
          const fileExt = getFileExt(fileName);

          log(
            "DEBUG",
            `ATTACH_META | messageId=${msg.id} attachmentId=${meta.id || "unknown"} file=${fileName}`,
            {
              eventType: "attachment_meta",
              messageId: msg.id,
              attachmentId: meta.id || null,
              emailSubject: subject,
              emailDate: msg.receivedDateTime,
              fileName,
              fileExt,
              mimeType: meta.contentType || null,
              fileSize: typeof meta.size === "number" ? meta.size : null,
              details: {
                emailIndex,
                attachmentIndex,
                graphMetaSize: meta.size ?? null,
                isPdf,
              },
            },
          );

          log(
            "DEBUG",
            `ATTACH   â”‚ ${emailIndex}.${attachmentIndex} meta name="${safeName}"`,
          );

          // Fetch contentBytes only now
          const attachment = await fetchFileAttachmentContent({
            client,
            messageId: msg.id,
            attachmentId: meta.id,
          });

          stats.attachmentsTotal++;

          const tempPath = path.join(config.DOWNLOAD_DIR, fileName);
          const buffer = Buffer.from(attachment.contentBytes || "", "base64");
          fs.writeFileSync(tempPath, buffer);

          log(
            "INFO",
            `ATTACH   â”‚ ${emailIndex}.${attachmentIndex} saved (${buffer.length} bytes) -> ${tempPath}`,
          );

          log(
            "INFO",
            `FILE_SAVED_META | messageId=${msg.id} attachmentId=${meta.id || "unknown"} file=${fileName}`,
            {
              eventType: "file_saved",
              messageId: msg.id,
              attachmentId: meta.id || null,
              emailSubject: subject,
              emailDate: msg.receivedDateTime,
              fileName,
              filePath: tempPath,
              fileExt,
              mimeType: meta.contentType || null,
              fileSize: buffer.length,
              fileCategory: isPdf ? "PDF" : "NON_PDF",
              details: {
                emailIndex,
                attachmentIndex,
                isPdf,
              },
            },
          );

          if (!isPdf) {
            stats.nonPdfFiles++;
            log(
              "INFO",
              `FILE     | ${emailIndex}.${attachmentIndex} non-PDF saved: ${fileName}`,
            );
            log(
              "INFO",
              `FILE_CLASS_META | messageId=${msg.id} attachmentId=${meta.id || "unknown"} category=NON_PDF`,
              {
                eventType: "file_categorized",
                messageId: msg.id,
                attachmentId: meta.id || null,
                emailSubject: subject,
                emailDate: msg.receivedDateTime,
                fileName,
                filePath: tempPath,
                fileExt,
                mimeType: meta.contentType || null,
                fileSize: buffer.length,
                fileCategory: "NON_PDF",
                details: {
                  emailIndex,
                  attachmentIndex,
                },
              },
            );
            return;
          }

          stats.pdfs++;

          // Classify PDFs with a separate concurrency limiter if you want:
          // (simple approach: reuse same pool concurrency; or do nested pool)
          const category = await classifyPdf({
            filePath: tempPath,
            ollama,
            model: config.OLLAMA_MODEL,
            timeoutMs: config.OLLAMA_TIMEOUT_MS,
            log,
          });

          const categoryDir = path.join(config.DOWNLOAD_DIR, category);
          ensureDir(categoryDir);

          const finalPath = path.join(categoryDir, fileName);
          fs.renameSync(tempPath, finalPath);
          log(
            "INFO",
            `FILE_CLASS_META | messageId=${msg.id} attachmentId=${meta.id || "unknown"} category=${category}`,
            {
              eventType: "file_categorized",
              messageId: msg.id,
              attachmentId: meta.id || null,
              emailSubject: subject,
              emailDate: msg.receivedDateTime,
              fileName,
              filePath: finalPath,
              fileExt,
              mimeType: meta.contentType || null,
              fileSize: buffer.length,
              fileCategory: category,
              details: {
                emailIndex,
                attachmentIndex,
                tempPath,
                finalPath,
              },
            },
          );

          if (category === "INVOICE") stats.invoices++;
          else if (category === "QUOTE") stats.quotes++;
          else if (category === "EMPTY_PDF") stats.emptyPdfs++;
          else if (category === "ERROR_PARSING") stats.errors++;
          else stats.otherPdfs++;

          log(
            "INFO",
            `PDF      â”‚ ${emailIndex}.${attachmentIndex} done category=${category}`,
          );
        },
      );
    }

    section("SUMMARY");
    step("4/5", "Generating summary...");

    const duration = ((Date.now() - startTime) / 1000).toFixed(1);

    log("INFO", line("â•"));
    log("INFO", "SUMMARY  â”‚ RESULTS");
    log("INFO", line("â•"));
    log("INFO", `SUMMARY  â”‚ Duration                 : ${duration}s`);
    log("INFO", `SUMMARY  â”‚ Sender                   : ${config.SENDER_EMAIL}`);
    log(
      "INFO",
      `SUMMARY  â”‚ Years included           : ${
        config.YEARS_TO_INCLUDE
          ? Array.from(config.YEARS_TO_INCLUDE).sort().join(", ")
          : "ALL"
      }`,
    );
    log("INFO", line("â”€"));
    log(
      "INFO",
      `SUMMARY  â”‚ Emails fetched (sender)  : ${stats.emailsTotalFromSender}`,
    );
    log(
      "INFO",
      `SUMMARY  â”‚ Emails after year filter : ${stats.emailsAfterYearFilter}`,
    );
    log(
      "INFO",
      `SUMMARY  â”‚ Emails w/ attachments    : ${stats.emailsWithAttachments}`,
    );
    log("INFO", line("â”€"));
    log(
      "INFO",
      `SUMMARY  â”‚ Attachments downloaded   : ${stats.attachmentsTotal}`,
    );
    log("INFO", `SUMMARY  â”‚ PDFs processed           : ${stats.pdfs}`);
    log("INFO", `SUMMARY  â”‚   - Invoices             : ${stats.invoices}`);
    log("INFO", `SUMMARY  â”‚   - Quotes               : ${stats.quotes}`);
    log("INFO", `SUMMARY  â”‚   - Other PDFs           : ${stats.otherPdfs}`);
    log("INFO", `SUMMARY  â”‚   - Empty PDFs           : ${stats.emptyPdfs}`);
    log("INFO", `SUMMARY  â”‚ Non-PDF files            : ${stats.nonPdfFiles}`);
    log("INFO", `SUMMARY  â”‚ PDF parse errors         : ${stats.errors}`);
    log("INFO", line("â”€"));
    log("INFO", `SUMMARY  â”‚ Output folder            : ${config.DOWNLOAD_DIR}`);
    log(
      "INFO",
      `SUMMARY  â”‚ Log file                 : ${config.LOG_FILE_PATH}`,
    );
    log("INFO", line("â•"));

    step("5/5", "Done âœ…");
    log("INFO", "RUN      â”‚ Finished successfully");
    log("INFO", line("â•"));
  } catch (error) {
    logger.log("ERROR", `RUN      â”‚ [CRITICAL ERROR] ${error.message}`);
    logger.log("ERROR", error.stack || String(error));
    logger.log("ERROR", `RUN      â”‚ Log file: ${config.LOG_FILE_PATH}`);
  } finally {
    if (dbLogWriter) await dbLogWriter.shutdown();
    if (prisma) await prisma.$disconnect();
  }
}

run();
