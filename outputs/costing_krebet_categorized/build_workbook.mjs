import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const currencyColumnsBySheet = {
  Ringkasan: ["B", "C"],
  Per_Kategori: ["D", "E", "F", "G", "H", "I"],
  Per_Jenis: ["C", "D", "E", "F", "G", "H"],
  Status_Budget: ["D", "E", "F"],
  Dataset_Bersih: ["K", "L", "M", "N", "O", "P", "S", "T", "U", "W", "X", "Y"],
  Insight_Operasional: ["D", "E"],
};

function columnLetter(index) {
  let value = index + 1;
  let result = "";
  while (value > 0) {
    const mod = (value - 1) % 26;
    result = String.fromCharCode(65 + mod) + result;
    value = Math.floor((value - mod) / 26);
  }
  return result;
}

function toMatrix(records, columns) {
  return [columns, ...records.map((row) => columns.map((column) => row[column] ?? null))];
}

function styleTable(sheet, rowCount, colCount) {
  if (rowCount <= 0 || colCount <= 0) return;
  const lastCol = columnLetter(colCount - 1);
  const fullRange = sheet.getRange(`A1:${lastCol}${rowCount}`);
  const headerRange = sheet.getRange(`A1:${lastCol}1`);

  fullRange.format = {
    font: { name: "Calibri", size: 10, color: "#1F2937" },
    borders: { preset: "inside", style: "thin", color: "#D1D5DB" },
    verticalAlignment: "center",
  };
  headerRange.format = {
    fill: "accent1",
    font: { color: "#FFFFFF", bold: true, size: 11 },
    wrapText: true,
    borders: { preset: "outside", style: "thin", color: "#5B8DEF" },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  };
  fullRange.format.autofitColumns();
  fullRange.format.autofitRows();
}

function applyCurrencyFormat(sheet, rowCount, columns) {
  if (rowCount <= 1) return;
  for (const col of columns) {
    sheet.getRange(`${col}2:${col}${rowCount}`).format.numberFormat = '"Rp" #,##0';
  }
}

function setColumnWidths(sheet, widthMap) {
  for (const [range, widthPx] of Object.entries(widthMap)) {
    sheet.getRange(range).format.columnWidthPx = widthPx;
  }
}

function addSheetFromRecords(workbook, name, records, options = {}) {
  const columns = options.columns ?? Object.keys(records[0] ?? {});
  const sheet = workbook.worksheets.add(name);
  const matrix = toMatrix(records, columns);
  const lastCol = columnLetter(columns.length - 1);
  sheet.getRange(`A1:${lastCol}${matrix.length}`).values = matrix;
  styleTable(sheet, matrix.length, columns.length);
  if (options.freezeRows) {
    sheet.freezePanes.freezeRows(options.freezeRows);
  }
  if (options.freezeColumns) {
    sheet.freezePanes.freezeColumns(options.freezeColumns);
  }
  const currencyCols = currencyColumnsBySheet[name] ?? [];
  applyCurrencyFormat(sheet, matrix.length, currencyCols);
  return { sheet, rowCount: matrix.length, colCount: columns.length, lastCol };
}

function addRingkasanSheet(workbook, summaryKategori, summaryJenis, meta) {
  const sheet = workbook.worksheets.add("Ringkasan");
  const totalBudget = summaryJenis.reduce((sum, row) => sum + (row.Budget ?? 0), 0);
  const totalActual = summaryJenis.reduce((sum, row) => sum + (row.Actual ?? 0), 0);
  const totalSurplus = summaryJenis.reduce((sum, row) => sum + (row.Surplus_dari_Budget ?? 0), 0);
  const totalDefisit = summaryJenis.reduce((sum, row) => sum + (row.Defisit_dari_Budget ?? 0), 0);

  sheet.getRange("A1:C6").values = [
    ["Dataset Costing Krebet - Kategori Budget", null, null],
    ["Sumber File", meta.source_file, null],
    ["Jumlah Baris Dataset", meta.dataset_rows, null],
    ["Total Budget", totalBudget, "Total Actual"],
    ["", totalActual, "Surplus Budget"],
    ["", totalSurplus, "Defisit Budget"],
  ];
  sheet.getRange("A1:C1").format = {
    fill: "accent1",
    font: { color: "#FFFFFF", bold: true, size: 14 },
  };
  sheet.getRange("A2:C6").format = {
    font: { name: "Calibri", size: 10, color: "#1F2937" },
    borders: { preset: "inside", style: "thin", color: "#D1D5DB" },
    wrapText: true,
  };
  sheet.getRange("B4:B6").format.numberFormat = '"Rp" #,##0';
  const kategoriSummaryMatrix = [
    ["Kategori", "Jenis", "Jumlah Item", "Budget", "Actual", "Unit Price", "Selisih Budget", "Surplus", "Defisit"],
    ...summaryKategori.map((row) => [
      row.Kategori,
      row.Jenis,
      row.Jumlah_Item,
      row.Budget,
      row.Actual,
      row.Unit_Price,
      row.Selisih_Budget,
      row.Surplus_dari_Budget,
      row.Defisit_dari_Budget,
    ]),
  ];
  const summaryEndRow = 7 + kategoriSummaryMatrix.length;
  sheet.getRange(`A8:I${summaryEndRow}`).values = kategoriSummaryMatrix;
  sheet.getRange(`A8:I${summaryEndRow}`).format = {
    font: { name: "Calibri", size: 10, color: "#1F2937" },
    borders: { preset: "inside", style: "thin", color: "#D1D5DB" },
    verticalAlignment: "center",
  };
  sheet.getRange("A8:I8").format = {
    fill: { type: "solid", color: { type: "theme", value: "accent2", transform: { darken: 10 } } },
    font: { color: "#FFFFFF", bold: true, size: 10 },
    horizontalAlignment: "center",
  };
  sheet.getRange(`D9:I${summaryEndRow}`).format.numberFormat = '"Rp" #,##0';
  sheet.freezePanes.freezeRows(1);
  sheet.getRange("A1:I20").format.autofitColumns();
  sheet.getRange("A1:I20").format.autofitRows();
  setColumnWidths(sheet, {
    "A:A": 320,
    "B:B": 520,
    "C:C": 100,
    "D:I": 120,
  });
  return sheet;
}

function applyOperationalInsights(records) {
  return records.map((row) => {
    const next = { ...row };
    const budget = Number(row.Ext_BP ?? 0);
    const actual = Number(row.Ext_Actual ?? 0);
    const unitPrice = Number(row.Ext_Unit_Price ?? 0);

    next.Insight_Kondisi = "Normal / perlu review case by case";
    next.Insight_Interpretasi = "Item ini tidak masuk ke tiga kondisi insight utama.";
    next.Insight_Tindak_Lanjut = "Review sesuai status budget dan catatan proyek.";

    if (row.Flag_Analisis !== "Analisis") {
      next.Insight_Kondisi = "Header / non-analisis";
      next.Insight_Interpretasi = "Baris ini adalah header atau penanda paket, bukan item analitis.";
      next.Insight_Tindak_Lanjut = "-";
      return next;
    }

    if (row.Jenis === "Material" && budget > 0 && actual === 0) {
      next.Insight_Kondisi = "Material Actual 0";
      next.Insight_Interpretasi =
        "Kebutuhan material dapat mengindikasikan dipenuhi dari stock existing sehingga tidak menimbulkan biaya pembelian baru.";
      next.Insight_Tindak_Lanjut = "Konfirmasi ke gudang/procurement apakah item dipenuhi dari stok existing atau actual belum dicatat.";
      return next;
    }

    if (row.Jenis === "Jasa" && budget > 0 && actual === 0) {
      next.Insight_Kondisi = "Jasa Actual 0";
      next.Insight_Interpretasi =
        "Nilai actual 0 lebih tepat diinterpretasikan sebagai pekerjaan yang belum terealisasi atau belum ditagihkan.";
      next.Insight_Tindak_Lanjut = "Konfirmasi progres pekerjaan, status invoice vendor, dan potensi revenue yang masih tertahan.";
      return next;
    }

    if (budget === 0 && unitPrice === 0 && actual > 0) {
      next.Insight_Kondisi = "Unbudgeted Cost";
      next.Insight_Interpretasi =
        "Item ini perlu dikategorikan sebagai unbudgeted cost atau biaya tambahan yang perlu dikonfirmasi lebih lanjut kepada tim proyek/finance.";
      next.Insight_Tindak_Lanjut = "Minta klarifikasi dasar biaya, approval, dan alokasi pembebanannya ke proyek.";
      return next;
    }

    return next;
  });
}

function applyOriginalCategoryLabels(records) {
  const dataset = records.map((row) => ({ ...row }));
  let activeCategoryLabel = null;

  for (const row of dataset) {
    if (row.Baris_Tipe === "Header Kategori") {
      activeCategoryLabel = row.Deskripsi || row.Kategori;
      row.Kategori_Dataset = activeCategoryLabel;
      continue;
    }

    row.Kategori_Dataset = activeCategoryLabel || row.Kategori;
  }

  return dataset;
}

function buildInsightSummary(dataset) {
  const definitions = [
    {
      kondisi: "Material Actual 0",
      filter: (row) => row.Flag_Analisis === "Analisis" && row.Jenis === "Material" && Number(row.Ext_BP ?? 0) > 0 && Number(row.Ext_Actual ?? 0) === 0,
      nilaiField: "Ext_BP",
      nilaiLabel: "Nilai Budget Terkait",
      interpretasi:
        "Item material dengan actual 0 dapat mengindikasikan kebutuhan dipenuhi dari stock existing sehingga tidak menimbulkan biaya pembelian baru.",
      tindakLanjut: "Cek stok existing, status procurement, dan kelengkapan pencatatan actual.",
    },
    {
      kondisi: "Jasa Actual 0",
      filter: (row) => row.Flag_Analisis === "Analisis" && row.Jenis === "Jasa" && Number(row.Ext_BP ?? 0) > 0 && Number(row.Ext_Actual ?? 0) === 0,
      nilaiField: "Ext_BP",
      nilaiLabel: "Nilai Budget Terkait",
      interpretasi:
        "Untuk item jasa, actual 0 lebih tepat diinterpretasikan sebagai pekerjaan yang belum terealisasi atau belum ditagihkan.",
      tindakLanjut: "Konfirmasi progres lapangan, status invoice vendor, dan potensi tagihan ke klien.",
    },
    {
      kondisi: "Unbudgeted Cost",
      filter: (row) =>
        row.Flag_Analisis === "Analisis" &&
        Number(row.Ext_BP ?? 0) === 0 &&
        Number(row.Ext_Unit_Price ?? 0) === 0 &&
        Number(row.Ext_Actual ?? 0) > 0,
      nilaiField: "Ext_Actual",
      nilaiLabel: "Nilai Actual Terkait",
      interpretasi:
        "Item dengan budget dan unit price 0 tetapi memiliki actual cost perlu dikategorikan sebagai unbudgeted cost atau biaya tambahan.",
      tindakLanjut: "Konfirmasi ke tim proyek/finance untuk dasar biaya, approval, dan pembebanan proyek.",
    },
  ];

  return definitions.map((definition) => {
    const items = dataset.filter(definition.filter);
    const nilai = items.reduce((sum, row) => sum + Number(row[definition.nilaiField] ?? 0), 0);
    return {
      Kondisi: definition.kondisi,
      Jumlah_Item: items.length,
      Metrik_Nilai: definition.nilaiLabel,
      Nilai_Terkait: nilai,
      Interpretasi: definition.interpretasi,
      Tindak_Lanjut: definition.tindakLanjut,
    };
  });
}

function buildInsightDetails(dataset) {
  return dataset
    .filter((row) =>
      row.Flag_Analisis === "Analisis" &&
      ["Material Actual 0", "Jasa Actual 0", "Unbudgeted Cost"].includes(row.Insight_Kondisi)
    )
    .map((row) => ({
      Kategori: row.Kategori_Dataset ?? row.Kategori,
      Jenis: row.Jenis,
      Deskripsi: row.Deskripsi,
      Insight_Kondisi: row.Insight_Kondisi,
      Budget: Number(row.Ext_BP ?? 0),
      Actual: Number(row.Ext_Actual ?? 0),
      Unit_Price: Number(row.Ext_Unit_Price ?? 0),
      Insight_Tindak_Lanjut: row.Insight_Tindak_Lanjut,
    }));
}

function addInsightSheet(workbook, insightSummary, insightDetails) {
  const sheet = workbook.worksheets.add("Insight_Operasional");
  const summaryMatrix = [
    ["Insight Operasional", null, null, null, null, null],
    [
      "Catatan",
      "Sheet ini merangkum interpretasi operasional untuk material actual 0, jasa actual 0, dan unbudgeted cost.",
      null,
      null,
      null,
      null,
    ],
    [null, null, null, null, null, null],
    ["Kondisi", "Jumlah Item", "Metrik Nilai", "Nilai Terkait", "Interpretasi", "Tindak Lanjut"],
    ...insightSummary.map((row) => [
      row.Kondisi,
      row.Jumlah_Item,
      row.Metrik_Nilai,
      row.Nilai_Terkait,
      row.Interpretasi,
      row.Tindak_Lanjut,
    ]),
  ];
  const summaryEndRow = summaryMatrix.length;
  sheet.getRange(`A1:F${summaryEndRow}`).values = summaryMatrix;
  sheet.getRange("A1:F1").format = {
    fill: "accent1",
    font: { color: "#FFFFFF", bold: true, size: 14 },
  };
  sheet.getRange(`A4:F${summaryEndRow}`).format = {
    font: { name: "Calibri", size: 10, color: "#1F2937" },
    borders: { preset: "inside", style: "thin", color: "#D1D5DB" },
    wrapText: true,
    verticalAlignment: "center",
  };
  sheet.getRange("A4:F4").format = {
    fill: { type: "solid", color: { type: "theme", value: "accent2", transform: { darken: 10 } } },
    font: { color: "#FFFFFF", bold: true, size: 10 },
      horizontalAlignment: "center",
  };
  sheet.getRange(`D5:D${summaryEndRow}`).format.numberFormat = '"Rp" #,##0';

  if (insightDetails.length > 0) {
    const headerRow = summaryEndRow + 3;
    const detailMatrix = [
      ["Kategori", "Jenis", "Deskripsi", "Insight Kondisi", "Budget", "Actual", "Unit Price", "Tindak Lanjut"],
      ...insightDetails.map((row) => [
        row.Kategori,
        row.Jenis,
        row.Deskripsi,
        row.Insight_Kondisi,
        row.Budget,
        row.Actual,
        row.Unit_Price,
        row.Insight_Tindak_Lanjut,
      ]),
    ];
    const endRow = headerRow - 1 + detailMatrix.length;
    sheet.getRange(`A${headerRow}:H${endRow}`).values = detailMatrix;
    sheet.getRange(`A${headerRow}:H${endRow}`).format = {
      font: { name: "Calibri", size: 10, color: "#1F2937" },
      borders: { preset: "inside", style: "thin", color: "#D1D5DB" },
      wrapText: true,
      verticalAlignment: "center",
    };
    sheet.getRange(`A${headerRow}:H${headerRow}`).format = {
      fill: "accent1",
      font: { color: "#FFFFFF", bold: true, size: 10 },
      horizontalAlignment: "center",
    };
    sheet.getRange(`E${headerRow + 1}:G${endRow}`).format.numberFormat = '"Rp" #,##0';
  }

  sheet.freezePanes.freezeRows(4);
  setColumnWidths(sheet, {
    "A:A": 180,
    "B:B": 90,
    "C:C": 140,
    "D:D": 130,
    "E:E": 420,
    "F:F": 360,
    "G:H": 150,
  });
  sheet.getRange("A1:H30").format.autofitRows();
  return sheet;
}

function applyPackageStatusInheritance(records) {
  const dataset = records.map((row) => ({ ...row }));
  let activeLvpPackage = null;

  for (const row of dataset) {
    if (row.Kategori !== "LVP") {
      activeLvpPackage = null;
      continue;
    }

    if (row.Baris_Tipe === "Item Sepaket") {
      activeLvpPackage = {
        ket: row.Ket,
        statusBudget: row.Status_Budget_Bersih,
      };
      continue;
    }

    if (row.Baris_Tipe === "Komponen Sepaket" && activeLvpPackage) {
      row.Ket = activeLvpPackage.ket ?? row.Ket;
      row.Status_Budget_Bersih = activeLvpPackage.statusBudget ?? row.Status_Budget_Bersih;
    }
  }

  return dataset;
}

function summarizeByCategory(dataset) {
  const grouped = new Map();
  for (const row of dataset.filter((item) => item.Flag_Analisis === "Analisis")) {
    const categoryLabel = row.Kategori_Dataset ?? row.Kategori;
    const key = `${categoryLabel}__${row.Jenis}`;
    if (!grouped.has(key)) {
      grouped.set(key, {
        Kategori: categoryLabel,
        Jenis: row.Jenis,
        Jumlah_Item: 0,
        Budget: 0,
        Actual: 0,
        Unit_Price: 0,
        Selisih_Budget: 0,
        Surplus_dari_Budget: 0,
        Defisit_dari_Budget: 0,
      });
    }
    const summary = grouped.get(key);
    summary.Jumlah_Item += 1;
    summary.Budget += Number(row.Ext_BP ?? 0);
    summary.Actual += Number(row.Ext_Actual ?? 0);
    summary.Unit_Price += Number(row.Ext_Unit_Price ?? 0);
    summary.Selisih_Budget += Number(row.Selisih_Budget_Bersih ?? 0);
    summary.Surplus_dari_Budget += Number(row.Surplus_dari_Budget ?? 0);
    summary.Defisit_dari_Budget += Number(row.Defisit_dari_Budget ?? 0);
  }

  return [...grouped.values()]
    .map((row) => ({
      ...row,
      Status_Net_Budget: row.Selisih_Budget > 0 ? "Net Surplus" : row.Selisih_Budget < 0 ? "Net Defisit" : "Netral",
    }))
    .sort((a, b) => `${a.Kategori}_${a.Jenis}`.localeCompare(`${b.Kategori}_${b.Jenis}`));
}

function summarizeByJenis(dataset) {
  const grouped = new Map();
  for (const row of dataset.filter((item) => item.Flag_Analisis === "Analisis")) {
    const key = row.Jenis;
    if (!grouped.has(key)) {
      grouped.set(key, {
        Jenis: row.Jenis,
        Jumlah_Item: 0,
        Budget: 0,
        Actual: 0,
        Unit_Price: 0,
        Selisih_Budget: 0,
        Surplus_dari_Budget: 0,
        Defisit_dari_Budget: 0,
      });
    }
    const summary = grouped.get(key);
    summary.Jumlah_Item += 1;
    summary.Budget += Number(row.Ext_BP ?? 0);
    summary.Actual += Number(row.Ext_Actual ?? 0);
    summary.Unit_Price += Number(row.Ext_Unit_Price ?? 0);
    summary.Selisih_Budget += Number(row.Selisih_Budget_Bersih ?? 0);
    summary.Surplus_dari_Budget += Number(row.Surplus_dari_Budget ?? 0);
    summary.Defisit_dari_Budget += Number(row.Defisit_dari_Budget ?? 0);
  }

  return [...grouped.values()]
    .map((row) => ({
      ...row,
      Status_Net_Budget: row.Selisih_Budget > 0 ? "Net Surplus" : row.Selisih_Budget < 0 ? "Net Defisit" : "Netral",
    }))
    .sort((a, b) => a.Jenis.localeCompare(b.Jenis));
}

function summarizeByStatus(dataset) {
  const grouped = new Map();
  for (const row of dataset.filter((item) => item.Flag_Analisis === "Analisis")) {
    const categoryLabel = row.Kategori_Dataset ?? row.Kategori;
    const key = `${categoryLabel}__${row.Status_Budget_Bersih}`;
    if (!grouped.has(key)) {
      grouped.set(key, {
        Kategori: categoryLabel,
        Status_Budget_Bersih: row.Status_Budget_Bersih,
        Jumlah_Item: 0,
        Budget: 0,
        Actual: 0,
        Selisih_Budget: 0,
      });
    }
    const summary = grouped.get(key);
    summary.Jumlah_Item += 1;
    summary.Budget += Number(row.Ext_BP ?? 0);
    summary.Actual += Number(row.Ext_Actual ?? 0);
    summary.Selisih_Budget += Number(row.Selisih_Budget_Bersih ?? 0);
  }

  return [...grouped.values()].sort((a, b) =>
    `${a.Kategori}_${a.Status_Budget_Bersih}`.localeCompare(`${b.Kategori}_${b.Status_Budget_Bersih}`)
  );
}

const rawDataset = JSON.parse(await fs.readFile(path.join(__dirname, "dataset_clean.json"), "utf8"));
const dataset = applyOperationalInsights(applyOriginalCategoryLabels(applyPackageStatusInheritance(rawDataset)));
const summaryKategori = summarizeByCategory(dataset);
const summaryJenis = summarizeByJenis(dataset);
const summaryStatus = summarizeByStatus(dataset);
const insightSummary = buildInsightSummary(dataset);
const insightDetails = buildInsightDetails(dataset);
const meta = JSON.parse(await fs.readFile(path.join(__dirname, "meta.json"), "utf8"));

const workbook = Workbook.create();

addRingkasanSheet(workbook, summaryKategori, summaryJenis, meta);
const perKategori = addSheetFromRecords(workbook, "Per_Kategori", summaryKategori, { freezeRows: 1 });
setColumnWidths(perKategori.sheet, {
  "A:B": 110,
  "C:C": 90,
  "D:I": 130,
});

const perJenis = addSheetFromRecords(workbook, "Per_Jenis", summaryJenis, { freezeRows: 1 });
setColumnWidths(perJenis.sheet, {
  "A:B": 120,
  "C:H": 130,
});

const statusBudget = addSheetFromRecords(workbook, "Status_Budget", summaryStatus, { freezeRows: 1 });
setColumnWidths(statusBudget.sheet, {
  "A:B": 150,
  "C:C": 90,
  "D:F": 130,
});

addInsightSheet(workbook, insightSummary, insightDetails);

const datasetForWorkbook = dataset.map((row) => ({
  ...row,
  Kategori: row.Kategori_Dataset ?? row.Kategori,
}));

const datasetColumns = [
  "Project",
  "Kategori",
  "Jenis",
  "Baris_Tipe",
  "Flag_Analisis",
  "Deskripsi",
  "Merk",
  "Referensi",
  "Jumlah",
  "Satuan",
  "BP_Unit",
  "Ext_BP",
  "Actual_Unit",
  "Ext_Actual",
  "UP_Unit",
  "Ext_Unit_Price",
  "Ket",
  "Catatan",
  "Selisih_Budget_Bersih",
  "Surplus_dari_Budget",
  "Defisit_dari_Budget",
  "Status_Budget_Bersih",
  "Selisih_UP_Bersih",
  "Surplus_dari_UP",
  "Defisit_dari_UP",
  "Status_UP_Bersih",
  "Klasifikasi",
  "Potential_Source",
  "Potential_Saving_Flag",
  "Action_Note",
  "Insight_Kondisi",
  "Insight_Interpretasi",
  "Insight_Tindak_Lanjut",
];
const datasetSheet = addSheetFromRecords(workbook, "Dataset_Bersih", datasetForWorkbook, {
  freezeRows: 1,
  freezeColumns: 4,
  columns: datasetColumns,
});
setColumnWidths(datasetSheet.sheet, {
  "A:A": 260,
  "B:E": 110,
  "F:F": 380,
  "G:H": 180,
  "I:I": 70,
  "J:O": 110,
  "P:R": 160,
  "S:W": 130,
  "X:AD": 180,
  "AE:AG": 260,
});

const output = await SpreadsheetFile.exportXlsx(workbook);
const outputPath = path.join(__dirname, "Costing_Krebet_Categorized.xlsx");
await output.save(outputPath);

const inspectSummary = await workbook.inspect({
  kind: "table",
  range: "Per_Kategori!A1:I10",
  include: "values",
  tableMaxRows: 10,
  tableMaxCols: 9,
});
console.log(inspectSummary.ndjson);

for (const [sheetName, range, fileName] of [
  ["Ringkasan", "A1:I16", "preview_ringkasan.png"],
  ["Per_Kategori", "A1:I10", "preview_per_kategori.png"],
  ["Per_Jenis", "A1:H6", "preview_per_jenis.png"],
  ["Status_Budget", "A1:F12", "preview_status_budget.png"],
  ["Insight_Operasional", "A1:H18", "preview_insight_operasional.png"],
  ["Dataset_Bersih", "A1:AG18", "preview_dataset_bersih.png"],
]) {
  const image = await workbook.render({ sheetName, range, format: "png" });
  await fs.writeFile(path.join(__dirname, fileName), Buffer.from(await image.arrayBuffer()));
}

console.log(`OUTPUT_XLSX=${outputPath}`);
