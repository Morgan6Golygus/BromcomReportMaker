const { spawn } = require("child_process");
const path = require("path");
const fs = require("fs");

function convertDocxToPdf({ sofficePath, docxPath, outDir }) {
  return new Promise((resolve, reject) => {
    const exe = sofficePath && sofficePath.trim() ? sofficePath : "soffice";

    const args = [
      "--headless",
      "--nologo",
      "--nofirststartwizard",
      "--convert-to",
      "pdf",
      "--outdir",
      outDir,
      docxPath
    ];

    const p = spawn(exe, args, { stdio: "ignore" });

    p.on("error", reject);

    p.on("close", (code) => {
      if (code !== 0) return reject(new Error(`LibreOffice conversion failed (code ${code})`));

      const pdfPath = path.join(outDir, path.basename(docxPath, path.extname(docxPath)) + ".pdf");
      if (!fs.existsSync(pdfPath)) return reject(new Error(`PDF not produced: ${pdfPath}`));
      resolve(pdfPath);
    });
  });
}

module.exports = { convertDocxToPdf };
