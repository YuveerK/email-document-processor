const os = require("os");

const LEVELS = { DEBUG: 10, INFO: 20, WARN: 30, ERROR: 40 };

function parseMessage(message) {
  const text = String(message || "");

  // Supports both ASCII and previously used mojibake separators.
  const sepMatch = text.match(/^\s*([^|]+?)\s*(?:\||â”‚)\s*(.*)$/);

  const scope = sepMatch ? sepMatch[1].trim() : null;
  const body = sepMatch ? sepMatch[2].trim() : text.trim();

  const kvMatch = text.match(/^\s*(?:\*|â€¢)\s*(.*?)\s*:\s*(.*)$/);
  const key = kvMatch ? kvMatch[1].trim() : null;
  const value = kvMatch ? kvMatch[2].trim() : null;

  const eventType = key
    ? "kv"
    : scope
      ? "scoped"
      : body
        ? "message"
        : "spacer";

  const details = {};

  // Parse key=value pairs if present in body for easier querying.
  const pairs = body.matchAll(/([a-zA-Z_][a-zA-Z0-9_-]*)=([^\s]+)/g);
  for (const pair of pairs) {
    details[pair[1]] = pair[2];
  }

  return {
    scope,
    eventType,
    key,
    value,
    summary: body || null,
    details: Object.keys(details).length > 0 ? details : null,
  };
}

function createDbLogWriter({
  prisma,
  runId,
  minLevel = "DEBUG",
  batchSize = 100,
  app = "email-document-processor",
  environment = process.env.NODE_ENV || "development",
}) {
  if (!prisma) return null;

  const minLevelValue = LEVELS[minLevel] ?? LEVELS.DEBUG;
  const queue = [];
  let flushing = false;
  let closed = false;
  let sequence = 0;

  function normalizeDate(value) {
    if (!value) return null;
    const d = value instanceof Date ? value : new Date(value);
    return Number.isNaN(d.getTime()) ? null : d;
  }

  async function flush() {
    if (flushing || queue.length === 0) return;
    flushing = true;

    try {
      while (queue.length > 0) {
        const chunk = queue.splice(0, batchSize);
        await prisma.runLog.createMany({ data: chunk });
      }
    } catch (err) {
      // Keep app flow alive even when DB logging fails.
      console.error(
        `${new Date().toISOString()}  ERROR  DBLOG   | Failed to persist logs: ${err.message}`,
      );
    } finally {
      flushing = false;
    }
  }

  function write({ level, message, formatted, loggedAt, meta = {} }) {
    if (closed) return;
    if ((LEVELS[level] ?? 999) < minLevelValue) return;

    sequence += 1;

    const parsed = parseMessage(message);
    const fileMeta = meta.file || {};
    const emailMeta = meta.email || {};

    queue.push({
      runId,
      sequence,
      level,
      scope: meta.scope || parsed.scope,
      eventType: meta.eventType || parsed.eventType,
      phase: meta.phase || null,
      step: meta.step || null,
      logKey: meta.key || parsed.key,
      logValue: meta.value || parsed.value,
      summary: meta.summary || parsed.summary,
      message,
      formatted,
      details: meta.details || parsed.details,
      app,
      environment,
      host: os.hostname(),
      pid: process.pid,
      fileName: meta.fileName || fileMeta.name || null,
      filePath: meta.filePath || fileMeta.path || null,
      fileExt: meta.fileExt || fileMeta.ext || null,
      mimeType: meta.mimeType || fileMeta.mimeType || null,
      fileSize:
        meta.fileSize ??
        fileMeta.size ??
        (typeof fileMeta.byteLength === "number" ? fileMeta.byteLength : null),
      fileCategory: meta.fileCategory || fileMeta.category || null,
      messageId: meta.messageId || emailMeta.messageId || null,
      attachmentId: meta.attachmentId || fileMeta.attachmentId || null,
      emailSubject: meta.emailSubject || emailMeta.subject || null,
      emailDate: normalizeDate(meta.emailDate || emailMeta.receivedDateTime),
      loggedAt,
    });

    if (queue.length >= batchSize) {
      void flush();
    }
  }

  async function shutdown() {
    closed = true;
    await flush();
  }

  return { write, shutdown };
}

module.exports = { createDbLogWriter };
