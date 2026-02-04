const fs = require("fs");

function ensureDir(dirPath) {
  fs.mkdirSync(dirPath, { recursive: true });
}

function readJson(filePath) {
  return JSON.parse(fs.readFileSync(filePath, "utf8"));
}

function safeFilename(s) {
  return String(s || "")
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, "_")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 180);
}

function isMeaningfulValue(v) {
  if (v === null || v === undefined) return false;

  const s = (typeof v === "string" ? v : String(v))
    .replace(/\u00A0/g, " ") // NBSP -> space (Excel/Word weirdness)
    .trim();

  return s.length > 0;
}

module.exports = { ensureDir, readJson, safeFilename, isMeaningfulValue };
