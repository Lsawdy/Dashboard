import fs from "node:fs/promises";
import path from "node:path";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

function colLetter(index) {
  let n = index + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function buildMatrix(rows, headers) {
  return rows.map((row) => headers.map((header) => row?.[header] ?? null));
}

function applyHeaderStyle(range, fill) {
  range.format = {
    fill,
    font: { name: "Calibri", size: 11, bold: true, color: "#FFFFFF" },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
    borders: { preset: "outside", style: "thin", color: "#D1D5DB" },
  };
}

function applyBodyStyle(range) {
  range.format = {
    fill: "#FFFFFF",
    font: { name: "Calibri", size: 10, color: "#1F2937" },
    verticalAlignment: "center",
    wrapText: true,
    borders: { preset: "outside", style: "thin", color: "#E5E7EB" },
  };
}

async function main() {
  const [, , payloadPath, outputPath] = process.argv;
  if (!payloadPath || !outputPath) {
    throw new Error("Usage: build_krebet_categorized_workbook.mjs <payload_json> <output_xlsx>");
  }

  const payload = JSON.parse(await fs.readFile(payloadPath, "utf8"));
  const workbook = Workbook.create();

  for (const sheetDef of payload.sheets) {
    const sheet = workbook.worksheets.add(sheetDef.name);
    const rows = sheetDef.rows || [];
    const headers = rows.length > 0 ? Object.keys(rows[0]) : ["Info"];

    sheet.getRange("A1").values = [[sheetDef.name]];
    sheet.getRange("A1").format = {
      fill: "#0F4C81",
      font: { name: "Calibri", size: 15, bold: true, color: "#FFFFFF" },
    };
    sheet.getRange("A2").values = [[sheetDef.description || ""]];
    sheet.getRange("A2").format = {
      font: { name: "Calibri", size: 10, color: "#4B5563", italic: true },
      wrapText: true,
    };

    const headerRange = `A4:${colLetter(headers.length - 1)}4`;
    sheet.getRange(headerRange).values = [headers];
    applyHeaderStyle(sheet.getRange(headerRange), "#1F4E78");

    if (rows.length > 0) {
      const bodyStart = 5;
      const bodyEnd = bodyStart + rows.length - 1;
      const bodyRange = `A${bodyStart}:${colLetter(headers.length - 1)}${bodyEnd}`;
      sheet.getRange(bodyRange).values = buildMatrix(rows, headers);
      applyBodyStyle(sheet.getRange(bodyRange));

      for (const moneyColumn of sheetDef.money_columns || []) {
        const colIndex = headers.indexOf(moneyColumn);
        if (colIndex >= 0) {
          sheet
            .getRange(`${colLetter(colIndex)}${bodyStart}:${colLetter(colIndex)}${bodyEnd}`)
            .format.numberFormat = '#,##0';
        }
      }

      sheet.getRange(bodyRange).format.autofitColumns();
      sheet.getRange(bodyRange).format.autofitRows();
      sheet.freezePanes.freezeRows(4);
    }

    sheet.getRange(`A1:${colLetter(headers.length - 1)}4`).format.autofitColumns();
  }

  await fs.mkdir(path.dirname(outputPath), { recursive: true });
  const output = await SpreadsheetFile.exportXlsx(workbook);
  await output.save(outputPath);
}

await main();
