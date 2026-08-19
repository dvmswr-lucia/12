import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "C:/Users/Woori Song/Documents/Codex/2026-08-19/dus/outputs/research_note_template";
const workbook = Workbook.create();

const navy = "#17365D";
const blue = "#D9EAF7";
const teal = "#0F6B78";
const paleTeal = "#E5F3F2";
const paleYellow = "#FFF4CC";
const paleRed = "#FCE4D6";
const gray = "#F3F6F8";
const border = "#D4DCE5";

function title(sheet, range, text) {
  sheet.mergeCells(range);
  const r = sheet.getRange(range);
  r.values = [[text]];
  r.format = { fill: navy, font: { bold: true, color: "#FFFFFF", size: 16 }, horizontalAlignment: "left", verticalAlignment: "center" };
  r.format.rowHeight = 28;
}
function header(sheet, range) {
  const r = sheet.getRange(range);
  r.format = { fill: teal, font: { bold: true, color: "#FFFFFF" }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true, borders: { preset: "all", style: "thin", color: border } };
  r.format.rowHeight = 30;
}
function inputStyle(sheet, range) {
  const r = sheet.getRange(range);
  r.format = { fill: "#FFFFFF", borders: { preset: "all", style: "thin", color: border }, verticalAlignment: "center" };
}
function noteStyle(sheet, range) {
  const r = sheet.getRange(range);
  r.format = { fill: gray, font: { color: "#44546A", italic: true }, wrapText: true, verticalAlignment: "top" };
}

// List sheet
const lists = workbook.worksheets.add("목록");
lists.showGridLines = false;
lists.getRange("A1:E1").values = [["작업 상태", "DNA QC 판정", "qPCR 결과", "기록 구분", "실험 종류"]];
lists.getRange("A2:E8").values = [
  ["계획", "통과", "양성", "실험", "DNA 추출"],
  ["진행 중", "주의", "음성", "분석", "DNA 정량"],
  ["완료", "재측정", "미결정", "회의", "qPCR"],
  ["보류", "부적합", "재실험", "기타", "cDNA 합성"],
  ["", "", "", "", ""],
  ["", "", "", "", ""],
  ["", "", "", "", ""],
];
header(lists, "A1:E1");
lists.getRange("A:E").format.columnWidth = 15;

// Guide
const guide = workbook.worksheets.add("사용 안내");
guide.showGridLines = false;
title(guide, "A1:H1", "공유용 연구 노트 · qPCR 기록 템플릿");
guide.getRange("A3:H3").merge();
guide.getRange("A3").values = [["목적: 날짜별 수행 업무와 DNA 정량·qPCR 측정값을 분리해 기록하고, 팀원이 동일한 기준으로 검토할 수 있도록 합니다."]];
guide.getRange("A3:H3").format = { fill: blue, font: { bold: true, color: navy }, wrapText: true };
guide.getRange("A5:B5").values = [["시트", "사용 방법"]];
header(guide, "A5:B5");
guide.getRange("A6:B10").values = [
  ["일일 연구노트", "그날의 목표·수행 업무·이슈·다음 계획을 한 줄씩 기록합니다."],
  ["DNA 정량", "시료 번호, 농도(ng/µL), A260/280, A260/230, 판정 및 보관 위치를 입력합니다."],
  ["qPCR 원자료", "각 well/반복별 Ct 값을 원자료로 입력합니다. 시료 번호와 표적 유전자를 반드시 통일합니다."],
  ["qPCR 결과", "시료 번호와 표적 유전자를 입력하면 원자료의 평균 Ct와 표준편차가 자동 집계됩니다. 최종 판정과 검토자는 입력합니다."],
  ["목록", "드롭다운 항목을 필요에 따라 팀 기준으로 수정합니다."],
];
inputStyle(guide, "A6:B10");
guide.getRange("B6:B10").format.wrapText = true;
guide.getRange("A5").format.columnWidth = 18;
guide.getRange("B5").format.columnWidth = 88;
guide.getRange("A12:H12").merge();
guide.getRange("A12").values = [["기록 원칙: 원자료는 수정 전 값을 지우지 말고 비고에 사유를 남기며, 단위·시료 번호·판정 기준은 팀에서 합의한 표기법으로 유지하세요."]];
noteStyle(guide, "A12:H12");
guide.getRange("A12:H12").format.rowHeight = 35;

// Daily log
const daily = workbook.worksheets.add("일일 연구노트");
daily.showGridLines = false;
title(daily, "A1:L1", "일일 연구노트");
daily.getRange("A2:L2").merge();
daily.getRange("A2").values = [["한 행 = 하나의 업무 또는 관찰 기록. 관련 시료 번호를 반드시 연결해 두면 나중에 추적하기 쉽습니다."]];
noteStyle(daily, "A2:L2");
const dailyHeaders = [["날짜", "작성자", "프로젝트", "실험 종류", "오늘의 목표", "수행 내용", "관련 시료 번호", "사용 시약/장비", "이슈·이상 관찰", "결론/결정", "다음 계획", "상태"]];
daily.getRange("A4:L4").values = dailyHeaders;
header(daily, "A4:L4");
daily.getRange("A5:L104").values = Array.from({length:100}, () => Array(12).fill(null));
inputStyle(daily, "A5:L104");
daily.getRange("A5:A104").setNumberFormat("yyyy-mm-dd");
daily.getRange("A5:L104").format.wrapText = true;
daily.getRange("A5:L104").format.rowHeight = 34;
daily.getRange("D5:D104").dataValidation = { rule: { type: "list", formula1: "'목록'!$E$2:$E$5" } };
daily.getRange("L5:L104").dataValidation = { rule: { type: "list", formula1: "'목록'!$A$2:$A$5" } };
daily.getRange("A4:A104").format.columnWidth = 13;
daily.getRange("B4:D104").format.columnWidth = 14;
daily.getRange("E4:F104").format.columnWidth = 28;
daily.getRange("G4:G104").format.columnWidth = 18;
daily.getRange("H4:H104").format.columnWidth = 20;
daily.getRange("I4:K104").format.columnWidth = 28;
daily.getRange("L4:L104").format.columnWidth = 12;
daily.freezePanes.freezeRows(4);
daily.tables.add("A4:L104", true, "DailyLogTable");

// DNA quantification
const dna = workbook.worksheets.add("DNA 정량");
dna.showGridLines = false;
title(dna, "A1:N1", "DNA 정량 및 순도 기록");
dna.getRange("A2:N2").merge();
dna.getRange("A2").values = [["농도와 순도 값은 측정 장비의 원자료를 그대로 입력합니다. QC 판정 기준은 실험실 SOP에 맞춰 결정하세요."]];
noteStyle(dna, "A2:N2");
const dnaHeaders = [["날짜", "작성자", "프로젝트", "시료 번호", "시료명", "추출 방법", "농도 (ng/µL)", "총 부피 (µL)", "총량 (ng)", "A260/280", "A260/230", "QC 판정", "보관 위치", "비고"]];
dna.getRange("A4:N4").values = dnaHeaders;
header(dna, "A4:N4");
dna.getRange("A5:N204").values = Array.from({length:200}, () => Array(14).fill(null));
inputStyle(dna, "A5:N204");
dna.getRange("I5").formulas = [["=IF(OR(G5=\"\",H5=\"\"),\"\",G5*H5)"]];
dna.getRange("I5:I204").fillDown();
dna.getRange("A5:A204").setNumberFormat("yyyy-mm-dd");
dna.getRange("G5:I204").setNumberFormat("#,##0.00");
dna.getRange("J5:K204").setNumberFormat("0.00");
dna.getRange("L5:L204").dataValidation = { rule: { type: "list", formula1: "'목록'!$B$2:$B$5" } };
dna.getRange("L5:L204").conditionalFormats.add("containsText", { text: "통과", format: { fill: "#E2F0D9", font: { color: "#375623" } } });
dna.getRange("L5:L204").conditionalFormats.add("containsText", { text: "재측정", format: { fill: paleRed, font: { color: "#9C0006" } } });
dna.getRange("A4:A204").format.columnWidth = 13;
dna.getRange("B4:F204").format.columnWidth = 15;
dna.getRange("G4:K204").format.columnWidth = 14;
dna.getRange("L4:M204").format.columnWidth = 14;
dna.getRange("N4:N204").format.columnWidth = 30;
dna.freezePanes.freezeRows(4);
dna.tables.add("A4:N204", true, "DnaQuantTable");

// qPCR raw data
const raw = workbook.worksheets.add("qPCR 원자료");
raw.showGridLines = false;
title(raw, "A1:O1", "qPCR 원자료 (well / 반복별 입력)");
raw.getRange("A2:O2").merge();
raw.getRange("A2").values = [["한 행 = 한 well 또는 한 기술 반복. 제외한 측정값은 삭제하지 말고 사용 여부를 ‘제외’로 바꾸고 비고에 사유를 기록하세요."]];
noteStyle(raw, "A2:O2");
const rawHeaders = [["실험일", "시료 번호", "시료명", "표적 유전자", "반복 번호", "Well", "Ct", "Melt peak (°C)", "증폭 상태", "사용 여부", "Plate ID", "Primer lot", "장비", "기록자", "비고"]];
raw.getRange("A4:O4").values = rawHeaders;
header(raw, "A4:O4");
raw.getRange("A5:O204").values = Array.from({length:200}, () => Array(15).fill(null));
inputStyle(raw, "A5:O204");
raw.getRange("A5:A204").setNumberFormat("yyyy-mm-dd");
raw.getRange("G5:G204").setNumberFormat("0.00");
raw.getRange("H5:H204").setNumberFormat("0.0");
raw.getRange("I5:I204").dataValidation = { rule: { type: "list", values: ["정상", "비특이", "미증폭", "의심"] } };
raw.getRange("J5:J204").dataValidation = { rule: { type: "list", values: ["포함", "제외"] } };
raw.getRange("J5:J204").conditionalFormats.add("containsText", { text: "제외", format: { fill: paleRed, font: { color: "#9C0006" } } });
raw.getRange("A4:A204").format.columnWidth = 13;
raw.getRange("B4:D204").format.columnWidth = 17;
raw.getRange("E4:F204").format.columnWidth = 11;
raw.getRange("G4:J204").format.columnWidth = 14;
raw.getRange("K4:N204").format.columnWidth = 15;
raw.getRange("O4:O204").format.columnWidth = 28;
raw.freezePanes.freezeRows(4);
raw.tables.add("A4:O204", true, "QpcrRawTable");

// qPCR results
const results = workbook.worksheets.add("qPCR 결과");
results.showGridLines = false;
title(results, "A1:N1", "qPCR 결과 요약");
results.getRange("A2:N2").merge();
results.getRange("A2").values = [["시료 번호·표적 유전자를 입력하면 ‘qPCR 원자료’에서 사용 여부가 ‘포함’인 Ct만 반복 수·평균·최소·최대 Ct로 집계됩니다. Ct SD와 최종 결과는 팀의 SOP 기준으로 검토해 입력하세요."]];
noteStyle(results, "A2:N2");
const resultHeaders = [["실험일", "시료 번호", "표적 유전자", "반복 수", "평균 Ct", "Ct SD", "최소 Ct", "최대 Ct", "Ct QC", "정규화 기준", "상대 발현 (2^-ΔΔCt)", "최종 결과", "검토자", "비고"]];
results.getRange("A4:N4").values = resultHeaders;
header(results, "A4:N4");
results.getRange("A5:N104").values = Array.from({length:100}, () => Array(14).fill(null));
inputStyle(results, "A5:N104");
results.getRange("D5").formulas = [["=IF(OR(B5=\"\",C5=\"\"),\"\",COUNTIFS('qPCR 원자료'!$B$5:$B$204,B5,'qPCR 원자료'!$D$5:$D$204,C5,'qPCR 원자료'!$J$5:$J$204,\"포함\"))"]];
results.getRange("E5").formulas = [["=IF(D5=0,\"\",AVERAGEIFS('qPCR 원자료'!$G$5:$G$204,'qPCR 원자료'!$B$5:$B$204,B5,'qPCR 원자료'!$D$5:$D$204,C5,'qPCR 원자료'!$J$5:$J$204,\"포함\"))"]];
results.getRange("G5").formulas = [["=IF(D5=0,\"\",MINIFS('qPCR 원자료'!$G$5:$G$204,'qPCR 원자료'!$B$5:$B$204,B5,'qPCR 원자료'!$D$5:$D$204,C5,'qPCR 원자료'!$J$5:$J$204,\"포함\"))"]];
results.getRange("H5").formulas = [["=IF(D5=0,\"\",MAXIFS('qPCR 원자료'!$G$5:$G$204,'qPCR 원자료'!$B$5:$B$204,B5,'qPCR 원자료'!$D$5:$D$204,C5,'qPCR 원자료'!$J$5:$J$204,\"포함\"))"]];
results.getRange("I5").formulas = [["=IF(D5=0,\"\",IF(AND(D5>=2,F5<=0.5),\"확인\",\"검토 필요\"))"]];
results.getRange("D5:E104").fillDown();
results.getRange("G5:I104").fillDown();
results.getRange("F5:F104").format = { fill: "#FFF4CC", borders: { preset: "all", style: "thin", color: border }, verticalAlignment: "center" };
results.getRange("A5:A104").setNumberFormat("yyyy-mm-dd");
results.getRange("E5:H104").setNumberFormat("0.00");
results.getRange("K5:K104").setNumberFormat("0.000");
results.getRange("L5:L104").dataValidation = { rule: { type: "list", formula1: "'목록'!$C$2:$C$5" } };
results.getRange("I5:I104").conditionalFormats.add("containsText", { text: "검토 필요", format: { fill: paleYellow, font: { color: "#7F6000", bold: true } } });
results.getRange("I5:I104").conditionalFormats.add("containsText", { text: "확인", format: { fill: "#E2F0D9", font: { color: "#375623" } } });
results.getRange("A4:A104").format.columnWidth = 13;
results.getRange("B4:C104").format.columnWidth = 17;
results.getRange("D4:I104").format.columnWidth = 13;
results.getRange("J4:J104").format.columnWidth = 16;
results.getRange("K4:K104").format.columnWidth = 20;
results.getRange("L4:M104").format.columnWidth = 14;
results.getRange("N4:N104").format.columnWidth = 28;
results.freezePanes.freezeRows(4);
results.tables.add("A4:N104", true, "QpcrResultTable");

// Make sure all data sheets remain easy to read and controlled.
for (const s of [daily, dna, raw, results]) {
  s.getRange("A1:O2").format.wrapText = true;
}

await fs.mkdir(outputDir, { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(`${outputDir}/qPCR_연구노트_공유용_템플릿.xlsx`);

for (const sheetName of ["사용 안내", "일일 연구노트", "DNA 정량", "qPCR 원자료", "qPCR 결과"]) {
  const preview = await workbook.render({ sheetName, autoCrop: "all", scale: 1, format: "png" });
  await fs.writeFile(`${outputDir}/${sheetName}.png`, new Uint8Array(await preview.arrayBuffer()));
}

const check = await workbook.inspect({ kind: "table", range: "qPCR 결과!A1:N10", include: "values,formulas", tableMaxRows: 10, tableMaxCols: 14 });
console.log(check.ndjson);
const errors = await workbook.inspect({ kind: "match", searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A", options: { useRegex: true, maxResults: 100 }, summary: "final formula error scan" });
console.log(errors.ndjson);
