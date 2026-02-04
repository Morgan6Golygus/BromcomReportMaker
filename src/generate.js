const fs = require("fs");
const path = require("path");
const { readXlsx } = require("./xlsx");
const { renderDocx, mergeDocxBuffers } = require("./docx");
const { convertDocxToPdf } = require("./pdf");
const { ensureDir, readJson, safeFilename, isMeaningfulValue } = require("./utils");
const { mergePdfs } = require("./pdfMerge");


function getStudentFileBase(row, fileNameColumns) {
  const parts = (fileNameColumns || [])
    .map((c) => row[c])
    .filter(isMeaningfulValue)
    .map((v) => safeFilename(v));

  if (!parts.length) return safeFilename(row["Student ID"] || "student");
  return parts.join(" - ");
}

function subjectHasAnyData({ headers, row, subjectName }) {
  const endNeedle = `-${subjectName}`;
  const startNeedle = `${subjectName}-`;

  for (const h of headers) {
    if (!h) continue;

    // Must be related to this subject
    const isRelated = h.endsWith(endNeedle) || h.startsWith(startNeedle);
    if (!isRelated) continue;

    // Ignore fields that are always populated and don't mean "takes subject"
    if (h.endsWith("-Class-Year Group")) continue;
    if (h.endsWith("-Class-Subject")) continue;

    // Prefer "real" indicators:
    const isStrong =
      h.endsWith("-Class-Group Name") ||
      h.endsWith("-Class-Main Teacher Name") ||
      h.startsWith("Result-") ||
      h.startsWith("Comment-") ||
      h.includes("-Result-") || // just in case
      h.includes("-Comment-");

    if (!isStrong) continue;

    if (isMeaningfulValue(row[h])) return true;
  }

  return false;
}


async function main() {
  const config = readJson("config.json");

  ensureDir(config.outputDir);

  if (!fs.existsSync(config.baseTemplate)) {
    throw new Error(`Missing base template: ${config.baseTemplate}`);
  }

  const { headers, rows } = await readXlsx(config.xlsxPath, config.sheetName);
  console.log(`Loaded ${rows.length} student rows from ${config.xlsxPath}`);

  let done = 0;
  let skipped = 0;

  for (const row of rows) {
    // ✅ Skip junk rows that aren't real students (fixes "Count_ 1 - Count_ 1 - Count_ 1")
    if (!isMeaningfulValue(row[config.studentIdColumn])) {
      skipped++;
      continue;
    }

    done++;

    const baseName = getStudentFileBase(row, config.fileNameColumns);
    const studentOutDir = path.join(config.outputDir, safeFilename(baseName));
    ensureDir(studentOutDir);

    const buffers = [];

    // base always included
    buffers.push(renderDocx(config.baseTemplate, row));

    // subjects are included only if they have ANY data
    for (const subj of config.subjects) {
      if (!subj?.name || !subj?.template) continue;

      if (!fs.existsSync(subj.template)) {
        throw new Error(`Template missing (listed in config): ${subj.template}`);
      }

      const include = subjectHasAnyData({ headers, row, subjectName: subj.name });
      if (include) {
        buffers.push(renderDocx(subj.template, row));
      }
    }

    const finalDocx = await mergeDocxBuffers(buffers);

    const outDocxPath = path.join(studentOutDir, `${safeFilename(baseName)}.docx`);

    if (config.outputDocx) {
      fs.writeFileSync(outDocxPath, finalDocx);
    }

    if (config.outputPdf) {
      try {
        await convertDocxToPdf({
          sofficePath: config.sofficePath || "",
          docxPath: outDocxPath,
          outDir: studentOutDir
        });
      } catch (e) {
        console.warn(`PDF failed for ${baseName}: ${e.message}`);
      }
    }

    if (done % 10 === 0) {
      console.log(`Progress: ${done}/${rows.length} (skipped: ${skipped})`);
    }
  }

  console.log(`Progress: ${done}/${rows.length}`);
  console.log("All done.");
}

main().catch((err) => {
  console.error("ERROR:", err);
  process.exit(1);
});
