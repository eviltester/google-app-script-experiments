import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, "..");
const outputDir = path.join(rootDir, "outputs");
const outputPath = path.join(outputDir, "todos.xlsx");
const previewPath = path.join(outputDir, "todos-preview.png");
const templateRowLimit = 1000;

await fs.mkdir(outputDir, { recursive: true });

const workbook = Workbook.create();
const sheet = workbook.worksheets.add("Todos");

const headers = [
  "id",
  "created_date",
  "title",
  "description",
  "status",
  "expected_date",
  "status_updates",
];

const sampleRows = [
  [
    "TODO-0001",
    new Date("2026-06-20T12:00:00Z"),
    "Welcome task",
    "Use this row as a reference, then replace it with your own todo.",
    "not done",
    new Date("2026-06-27T00:00:00Z"),
    "[2026-06-20 12:00] Todo created",
  ],
];

sheet.getRange("A1:G2").values = [headers, ...sampleRows];

sheet.getRange("A1:G1").format = {
  fill: "#E5E7EB",
  font: { bold: true, color: "#111827" },
  horizontalAlignment: "left",
  verticalAlignment: "center",
};

sheet.getRange("A1:G2").format.borders = {
  preset: "all",
  style: "thin",
  color: "#D1D5DB",
};

sheet.getRange(`A2:A${templateRowLimit}`).format.numberFormat = "@";
sheet.getRange(`B2:B${templateRowLimit}`).format.numberFormat = "yyyy-mm-dd hh:mm";
sheet.getRange(`F2:F${templateRowLimit}`).format.numberFormat = "yyyy-mm-dd";

sheet.getRange(`B2:B${templateRowLimit}`).format.horizontalAlignment = "left";
sheet.getRange(`F2:F${templateRowLimit}`).format.horizontalAlignment = "left";
sheet.getRange(`G2:G${templateRowLimit}`).format.wrapText = true;
sheet.getRange(`C2:D${templateRowLimit}`).format.wrapText = true;

sheet.getRange(`E2:E${templateRowLimit}`).dataValidation = {
  rule: { type: "list", values: ["not done", "done"] },
};

sheet.getRange("A:G").format.autofitColumns();
sheet.getRange("2:2").format.autofitRows();

sheet.getRange("A:A").format.columnWidthPx = 110;
sheet.getRange("B:B").format.columnWidthPx = 140;
sheet.getRange("C:C").format.columnWidthPx = 220;
sheet.getRange("D:D").format.columnWidthPx = 320;
sheet.getRange("E:E").format.columnWidthPx = 110;
sheet.getRange("F:F").format.columnWidthPx = 130;
sheet.getRange("G:G").format.columnWidthPx = 360;

sheet.freezePanes.freezeRows(1);

const table = sheet.tables.add("A1:G2", true, "TodosTable");
table.showFilterButton = true;
table.showBandedColumns = false;

sheet.getRange(`E2:E${templateRowLimit}`).conditionalFormats.add("cellIs", {
  operator: "equal",
  formula: '"done"',
  format: {
    fill: "#DCFCE7",
    font: { color: "#166534", bold: true },
  },
});

sheet.getRange(`F2:F${templateRowLimit}`).conditionalFormats.add("expression", {
  formula: '=AND($F2<>"",$E2<>"done",$F2<TODAY())',
  format: {
    fill: "#FEE2E2",
    font: { color: "#991B1B", bold: true },
  },
});

const summary = workbook.worksheets.add("Read Me");
summary.getRange("A1:A8").values = [[
  "This workbook is the source schema for the Google Sheets todo app."
], [
  "Columns:"
], [
  "id - stable todo identifier"
], [
  "created_date - when the todo was created"
], [
  "title / description - editable task fields"
], [
  "status - done or not done"
], [
  "expected_date - optional target date"
], [
  "status_updates - newline-separated timestamped notes"
]];
summary.getRange("A1").format.font = { bold: true, size: 12 };
summary.getRange("A1:A8").format.wrapText = true;
summary.getRange("A:A").format.columnWidthPx = 520;

const inspect = await workbook.inspect({
  kind: "table",
  sheetId: "Todos",
  range: "A1:G5",
  include: "values",
  tableMaxRows: 5,
  tableMaxCols: 7,
});
console.log(inspect.ndjson);

const preview = await workbook.render({
  sheetName: "Todos",
  range: "A1:G5",
  autoCrop: "all",
  scale: 1.5,
  format: "png",
});
await fs.writeFile(previewPath, new Uint8Array(await preview.arrayBuffer()));

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);

console.log(`Saved workbook to ${outputPath}`);
