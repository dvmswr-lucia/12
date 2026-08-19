import XLSX from "xlsx";

const workbook = XLSX.readFile("C:/Users/Woori Song/Desktop/0000_PCR DATA/2025-03-12 jsj.xls");
console.log(workbook.SheetNames.join("\n"));
const sheet = workbook.Sheets.Results;
console.log(JSON.stringify(XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" }).slice(0, 20)));
