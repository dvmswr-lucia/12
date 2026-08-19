import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const inputPath = "C:/Users/Woori Song/Desktop/0000_PCR DATA/2025-03-12 jsj.xls";
const input = await FileBlob.load(inputPath);
const workbook = await SpreadsheetFile.importXlsx(input);
const sheets = await workbook.inspect({ kind: "sheet", include: "id,name" });
const summary = await workbook.inspect({
  kind: "table,region",
  sheetId: "Results",
  range: "A1:Z30",
  maxChars: 10000,
  tableMaxRows: 30,
  tableMaxCols: 26,
  tableMaxCellChars: 100,
});
console.log(sheets.ndjson);
console.log(summary.ndjson);
