const fs = require("fs");

const LEVELS = { DEBUG: 10, INFO: 20, WARN: 30, ERROR: 40 };

function ensureDir(dir) {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
}

function ts() {
  return new Date().toISOString();
}

function padRight(str, len) {
  const s = String(str);
  return s.length >= len ? s : s + " ".repeat(len - s.length);
}

function line(char = "-", width = 86) {
  return char.repeat(width);
}

function createLogger({ level = "DEBUG", logDir, logFilePath, onLog }) {
  const MIN_LEVEL = LEVELS[level] ?? LEVELS.DEBUG;

  ensureDir(logDir);

  function writeToFile(text) {
    fs.appendFileSync(logFilePath, text + "\n", "utf8");
  }

  function formatLog(lvl, msg) {
    const time = ts();
    const tag = padRight(lvl, 5);
    return `${time}  ${tag}  ${msg}`;
  }

  function log(lvl, msg, meta = {}) {
    const v = LEVELS[lvl] ?? 999;
    if (v < MIN_LEVEL) return;

    const out = formatLog(lvl, msg);
    const loggedAt = new Date();
    console.log(out);
    writeToFile(out);

    if (typeof onLog === "function") {
      Promise.resolve(
        onLog({
          level: lvl,
          message: msg,
          formatted: out,
          loggedAt,
          meta,
        }),
      ).catch(() => {});
    }
  }

  function banner(title) {
    log("INFO", line("="), { eventType: "banner_line" });
    log("INFO", `| ${title}`, { eventType: "banner_title", title });
    log("INFO", line("="), { eventType: "banner_line" });
  }

  function section(title) {
    log("INFO", "", { eventType: "section_spacer", section: title });
    log("INFO", line("-"), { eventType: "section_line", section: title });
    log("INFO", `> ${title}`, { eventType: "section_title", section: title });
    log("INFO", line("-"), { eventType: "section_line", section: title });
  }

  function step(stepName, msg) {
    log("INFO", `${padRight(stepName, 6)} | ${msg}`, {
      eventType: "step",
      step: stepName,
      summary: msg,
    });
  }

  function kv(key, value) {
    log("INFO", `* ${padRight(key, 24)} : ${value}`, {
      eventType: "kv",
      key,
      value: String(value),
    });
  }

  return { log, banner, section, step, kv, line };
}

module.exports = { createLogger };
