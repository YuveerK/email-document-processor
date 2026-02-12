const fs = require("fs");
const path = require("path");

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

function line(char = "─", width = 86) {
  return char.repeat(width);
}

function createLogger({ level = "DEBUG", logDir, logFilePath }) {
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

  function log(lvl, msg) {
    const v = LEVELS[lvl] ?? 999;
    if (v < MIN_LEVEL) return;

    const out = formatLog(lvl, msg);
    console.log(out);
    writeToFile(out);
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

  function step(stepName, msg) {
    log("INFO", `${padRight(stepName, 6)} │ ${msg}`);
  }

  function kv(key, value) {
    log("INFO", `• ${padRight(key, 24)} : ${value}`);
  }

  return { log, banner, section, step, kv, line };
}

module.exports = { createLogger };
