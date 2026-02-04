const ExcelJS = require("exceljs");
const { isMeaningfulValue } = require("./utils");

async function readXlsx(xlsxPath, sheetName) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(xlsxPath);

  let ws = null;
  if (sheetName && String(sheetName).trim()) {
    ws = wb.getWorksheet(sheetName);
    if (!ws) throw new Error(`Sheet "${sheetName}" not found in ${xlsxPath}`);
  } else {
    ws = wb.worksheets[0];
    if (!ws) throw new Error(`No worksheets found in ${xlsxPath}`);
  }

  // Read headers from row 1
  const headerRow = ws.getRow(1);
  const headers = [];
  headerRow.eachCell({ includeEmpty: true }, (cell) => {
    headers.push(String(cell?.value ?? "").trim());
  });

  const rows = [];
  ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber === 1) return;

    const obj = {};
    for (let c = 1; c <= headers.length; c++) {
      const key = headers[c - 1];
      if (!key) continue;

      const cell = row.getCell(c);
      let val = cell.text; // preserves Excel formatting (leading zeros, etc.)
if (val === undefined || val === null || String(val).trim() === "") {
  val = cell.value; // fallback
}


      // flatten common exceljs cell types
      if (val && typeof val === "object") {
        if (Object.prototype.hasOwnProperty.call(val, "result")) val = val.result; // formula
        else if (Array.isArray(val.richText)) val = val.richText.map(t => t.text).join("");
        else if (val.text) val = val.text;
        else val = String(val);
      }

      obj[key] = val;
    }

    // Only keep rows that have ANY meaningful value
    const any = Object.values(obj).some(isMeaningfulValue);
    if (any) rows.push(obj);
  });

  return { headers, rows };
}

module.exports = { readXlsx };
