const fs = require("fs");
const PizZip = require("pizzip");
const Docxtemplater = require("docxtemplater");
const DocxMerger = require("docx-merger");

function renderDocx(templatePath, data) {
  try {
    const content = fs.readFileSync(templatePath, "binary");
    const zip = new PizZip(content);

    const doc = new Docxtemplater(zip, {
      paragraphLoop: true,
      linebreaks: true,
      delimiters: { start: "<<", end: ">>" },
      nullGetter: () => ""
    });

    doc.render(data);
    return doc.getZip().generate({ type: "nodebuffer" });
  } catch (e) {
    console.error("\n================ TEMPLATE ERROR ================");
    console.error("Template:", templatePath);

    if (e?.properties?.errors) {
      for (const err of e.properties.errors) {
        console.error("\n---");
        console.error("message:", err.message);
        console.error("context:", err.properties?.context);
        console.error("explanation:", err.properties?.explanation);
        console.error("file:", err.properties?.file);
        console.error("offset:", err.properties?.offset);
      }
    } else {
      console.error(e);
    }
    console.error("================================================\n");

    throw e;
  }
}

/**
 * Properly merges docx files, including images and relationships.
 */
function mergeDocxBuffers(buffers) {
  return new Promise((resolve, reject) => {
    try {
      const merger = new DocxMerger({ pageBreak: true }, buffers);
      merger.save("nodebuffer", (data) => resolve(data));
    } catch (err) {
      reject(err);
    }
  });
}

module.exports = { renderDocx, mergeDocxBuffers };
