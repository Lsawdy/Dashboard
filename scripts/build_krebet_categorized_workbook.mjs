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

  for (const [sheetName, rows] of Object.entries(payload.frames || {})) {
    const sheet = workbook.worksheets.add(sheetName);
    const safeRows = rows || [];
    const headers = safeRows.length > 0 ? Object.keys(safeRows[0]) : ["Info"];

    sheet.getRange("A1").values = [[sheetName]];
    sheet.getRange("A1").format = {
      fill: "#0F4C81",
      font: { name: "Calibri", size: 15, bold: true, color: "#FFFFFF" },
    };
    sheet.getRange("A2").values = [[payload.descriptions?.[sheetName] || ""]];
    sheet.getRange("A2").format = {
      font: { name: "Calibri", size: 10, color: "#4B5563", italic: true },
      wrapText: true,
    };

    const headerRange = `A4:${colLetter(headers.length - 1)}4`;
    sheet.getRange(headerRange).values = [headers];
    applyHeaderStyle(sheet.getRange(headerRange), "#1F4E78");

    if (safeRows.length > 0) {
      const bodyStart = 5;
      const bodyEnd = bodyStart + safeRows.length - 1;
      const bodyRange = `A${bodyStart}:${colLetter(headers.length - 1)}${bodyEnd}`;
      sheet.getRange(bodyRange).values = buildMatrix(safeRows, headers);
      applyBodyStyle(sheet.getRange(bodyRange));

      for (const moneyColumn of payload.money_columns?.[sheetName] || []) {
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
