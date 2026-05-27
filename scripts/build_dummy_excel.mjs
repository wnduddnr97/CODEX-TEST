import fs from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = new URL("../outputs/", import.meta.url);
await fs.mkdir(outputDir, { recursive: true });

const workbook = Workbook.create();
const data = workbook.worksheets.add("붙여넣기용_데이터");
data.showGridLines = false;

const rows = [
  ["채널", "노출수", "클릭수", "광고비", "가입수", "구매수", "매출", "ROAS", "상태"],
  ["검색광고", 182000, 8740, 3850000, 612, 148, 18620000, 4.84, "확대"],
  ["인스타그램", 265000, 11320, 5120000, 728, 121, 15140000, 2.96, "소재 개선"],
  ["유튜브", 94000, 3180, 4280000, 241, 63, 9420000, 2.2, "타겟 재검토"],
  ["블로그 콘텐츠", 52000, 2860, 960000, 184, 44, 6280000, 6.54, "유지"],
  ["이메일", 38000, 5320, 420000, 356, 91, 11280000, 26.86, "확대"],
  ["제휴 배너", 76000, 1710, 1760000, 93, 18, 2190000, 1.24, "중단 후보"],
  ["카카오 채널", 61000, 4020, 1180000, 267, 57, 7030000, 5.96, "유지"],
  ["리타겟팅", 88000, 6240, 2940000, 402, 139, 17170000, 5.84, "확대"],
];

data.getRange("A1:I9").values = rows;
data.getRange("A1:I1").format = {
  fill: "#2F68E8",
  font: { bold: true, color: "#FFFFFF" },
};
data.getRange("A1:I9").format.borders = {
  insideHorizontal: { style: "continuous", color: "#E5E7EB" },
  insideVertical: { style: "continuous", color: "#E5E7EB" },
};
data.getRange("B2:G9").format.numberFormat = "#,##0";
data.getRange("H2:H9").format.numberFormat = "0.00";
data.getRange("A:I").format.columnWidthPx = 120;
data.getRange("A:A").format.columnWidthPx = 150;
data.getRange("I:I").format.columnWidthPx = 120;
data.freezePanes.freezeRows(1);
data.tables.add("A1:I9", true, "InsightTestData");

const guide = workbook.worksheets.add("사용법");
guide.showGridLines = false;
guide.getRange("A1:E1").merge();
guide.getRange("A1").values = [["Data Insight OS 테스트용 더미 엑셀"]];
guide.getRange("A1").format = {
  fill: "#1F2937",
  font: { bold: true, color: "#FFFFFF", size: 18 },
};
guide.getRange("A3:E7").values = [
  ["사용 순서", "", "", "", ""],
  ["1", "이 파일을 웹앱에 그대로 업로드합니다.", "", "", ""],
  ["2", "분석 기준을 노출수, 클릭수, 광고비, 매출, ROAS 등으로 바꿔봅니다.", "", "", ""],
  ["3", "차트 유형을 막대/라인으로 바꾸며 채널별 흐름을 비교합니다.", "", "", ""],
  ["4", "CSV 저장, 보고서 저장, 차트 PNG 저장을 테스트합니다.", "", "", ""],
];
guide.getRange("A3:E3").format = {
  fill: "#EFF6FF",
  font: { bold: true, color: "#1D4FCA" },
};
guide.getRange("A4:A7").format = {
  fill: "#2F68E8",
  font: { bold: true, color: "#FFFFFF" },
};
guide.getRange("A:E").format.columnWidthPx = 150;
guide.getRange("B:B").format.columnWidthPx = 520;

const preview = await workbook.render({
  sheetName: "붙여넣기용_데이터",
  range: "A1:I9",
  scale: 1,
  format: "png",
});
await fs.writeFile(new URL("dummy_excel_preview.png", outputDir), new Uint8Array(await preview.arrayBuffer()));

const xlsx = await SpreadsheetFile.exportXlsx(workbook);
await xlsx.save(fileURLToPath(new URL("data-insight-os-dummy.xlsx", outputDir)));
