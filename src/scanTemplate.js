const fs = require("fs");
const path = require("path");
const PizZip = require("pizzip");

function scanDocx(docxPath) {
  const content = fs.readFileSync(docxPath);
  const zip = new PizZip(content);
  const xml = zip.file("word/document.xml")?.asText() || "";

  // Common breakage patterns:
  // 1) >><Something   (missing one "<")
  // 2) Something>>    where no << before in same region
  const bad1 = xml.match(/>><[A-Za-z0-9]/g) || [];
  const bad2 = xml.match(/[^<]>>/g) || [];

  return { bad1Count: bad1.length, bad2Count: bad2.length };
}

function walk(dir, out = []) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const p = path.join(dir, entry.name);
    if (entry.isDirectory()) walk(p, out);
    else if (entry.isFile() && p.toLowerCase().endsWith(".docx")) out.push(p);
  }
  return out;
}

const templatesDir = path.join(process.cwd(), "templates");
const docxes = walk(templatesDir);

let any = false;
for (const f of docxes) {
  const r = scanDocx(f);
  if (r.bad1Count || r.bad2Count) {
    any = true;
    console.log(`${f}`);
    if (r.bad1Count) console.log(`  - Found ${r.bad1Count} instances of pattern >><X (broken opening)`);
    if (r.bad2Count) console.log(`  - Found ${r.bad2Count} suspicious >> occurrences`);
  }
}

if (!any) console.log("No obvious broken delimiter patterns found.");
