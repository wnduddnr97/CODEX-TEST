const sampleData = `월\t매출\t비용\t고객수
1월\t12000000\t7400000\t128
2월\t14300000\t8100000\t141
3월\t13100000\t7900000\t136
4월\t17600000\t9300000\t164
5월\t19400000\t9900000\t181
6월\t22100000\t11200000\t205`;

const dataInput = document.querySelector("#dataInput");
const analyzeButton = document.querySelector("#analyzeButton");
const sampleButton = document.querySelector("#sampleButton");
const clearButton = document.querySelector("#clearButton");
const metricCards = document.querySelector("#metricCards");
const reportOutput = document.querySelector("#reportOutput");
const chartCanvas = document.querySelector("#chartCanvas");
const downloadCsv = document.querySelector("#downloadCsv");
const downloadReport = document.querySelector("#downloadReport");
const printReport = document.querySelector("#printReport");
const fileInput = document.querySelector("#fileInput");
const fileDrop = document.querySelector(".file-drop");
const columnSelect = document.querySelector("#columnSelect");
const chartType = document.querySelector("#chartType");
const downloadChart = document.querySelector("#downloadChart");
const tablePreview = document.querySelector("#tablePreview");

let currentAnalysis = null;
let currentTable = null;

function parseTable(text) {
  if (/^PK\u0003\u0004/.test(text) || text.includes("xl/workbook.xml")) {
    throw new Error(".xlsx 파일이 텍스트로 읽혔습니다. 파일 선택 영역으로 다시 업로드해 주세요.");
  }

  const lines = text
    .trim()
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);

  if (lines.length < 2) {
    throw new Error("헤더와 데이터가 최소 1줄 이상 필요합니다.");
  }

  const delimiter = detectDelimiter(lines[0]);
  const headers = splitLine(lines[0], delimiter);
  const rows = lines.slice(1).map((line) => {
    const cells = splitLine(line, delimiter);
    return headers.reduce((row, header, index) => {
      row[header] = cells[index] ?? "";
      return row;
    }, {});
  });

  return { headers, rows };
}

function detectDelimiter(headerLine) {
  const candidates = ["\t", ",", ";", "|"];
  return candidates
    .map((delimiter) => ({ delimiter, count: splitLine(headerLine, delimiter).length }))
    .sort((a, b) => b.count - a.count)[0].delimiter;
}

function splitLine(line, delimiter) {
  if (delimiter === "\t") return line.split("\t").map((cell) => cell.trim());

  const cells = [];
  let current = "";
  let quoted = false;

  for (const char of line) {
    if (char === '"') {
      quoted = !quoted;
    } else if (char === "," && !quoted) {
      cells.push(current.trim());
      current = "";
    } else {
      current += char;
    }
  }

  cells.push(current.trim());
  return cells;
}

function toNumber(value) {
  const normalized = String(value).replace(/[,\s원%]/g, "");
  const number = Number(normalized);
  return Number.isFinite(number) ? number : null;
}

function analyze(table, selectedHeader = "") {
  const numericColumns = table.headers
    .map((header) => {
      const values = table.rows.map((row) => toNumber(row[header])).filter((value) => value !== null);
      return { header, values };
    })
    .filter((column) => column.values.length >= Math.max(2, table.rows.length * 0.6));

  if (!numericColumns.length) {
    throw new Error("숫자로 된 열을 찾지 못했습니다. 매출, 비용, 수량 같은 수치 열을 포함해 주세요.");
  }

  const primary = numericColumns.find((column) => column.header === selectedHeader) || numericColumns[0];
  const total = primary.values.reduce((sum, value) => sum + value, 0);
  const average = total / primary.values.length;
  const max = Math.max(...primary.values);
  const min = Math.min(...primary.values);
  const last = primary.values.at(-1);
  const previous = primary.values.at(-2) ?? last;
  const growth = previous === 0 ? 0 : ((last - previous) / previous) * 100;
  const labelColumn = table.headers.find((header) => !numericColumns.some((column) => column.header === header));
  const labels = table.rows.map((row, index) => row[labelColumn] || `${index + 1}`);

  return {
    table,
    numericColumns,
    primary,
    labels,
    metrics: [
      {
        label: `${primary.header} 합계`,
        value: formatNumber(total),
        note: `${primary.values.length}개 항목 기준`,
      },
      {
        label: `${primary.header} 평균`,
        value: formatNumber(average),
        note: `최대 ${formatNumber(max)} · 최소 ${formatNumber(min)}`,
      },
      {
        label: "마지막 구간 변화",
        value: `${growth >= 0 ? "+" : ""}${growth.toFixed(1)}%`,
        note: `직전 값 ${formatNumber(previous)}에서 ${formatNumber(last)}로 이동`,
      },
    ],
  };
}

function formatNumber(value) {
  return new Intl.NumberFormat("ko-KR", {
    maximumFractionDigits: Number.isInteger(value) ? 0 : 1,
  }).format(value);
}

function renderMetrics(metrics) {
  metricCards.innerHTML = metrics
    .map(
      (metric) => `
        <article class="metric-card">
          <small>${metric.label}</small>
          <strong>${metric.value}</strong>
          <span>${metric.note}</span>
        </article>
      `,
    )
    .join("");
}

function drawChart(analysis) {
  const ctx = chartCanvas.getContext("2d");
  const width = chartCanvas.width;
  const height = chartCanvas.height;
  const padding = 58;
  const values = analysis.primary.values;
  const max = Math.max(...values) * 1.12;
  const barWidth = (width - padding * 2) / values.length;

  ctx.clearRect(0, 0, width, height);
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, width, height);

  ctx.strokeStyle = "#e5e7eb";
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.moveTo(padding, padding / 1.4);
  ctx.lineTo(padding, height - padding);
  ctx.lineTo(width - padding / 2, height - padding);
  ctx.stroke();

  if (chartType.value === "line") {
    ctx.strokeStyle = "#2f68e8";
    ctx.lineWidth = 5;
    ctx.beginPath();
  }

  const points = values.map((value, index) => {
    const x = padding + index * barWidth + barWidth * 0.18;
    const barHeight = ((height - padding * 2) * value) / max;
    const y = height - padding - barHeight;
    return { x, y, barHeight, value, index };
  });

  points.forEach(({ x, y, barHeight, value, index }) => {
    if (chartType.value === "line") {
      const pointX = x + barWidth * 0.31;
      if (index === 0) ctx.moveTo(pointX, y);
      else ctx.lineTo(pointX, y);
    } else {
    ctx.fillStyle = "#2f68e8";
    ctx.fillRect(x, y, barWidth * 0.62, barHeight);
    }

    ctx.fillStyle = "#6b7280";
    ctx.font = "22px Segoe UI, sans-serif";
    ctx.textAlign = "center";
    ctx.fillText(analysis.labels[index], x + barWidth * 0.31, height - 20);

    ctx.fillStyle = "#1f2937";
    ctx.font = "20px Segoe UI, sans-serif";
    ctx.fillText(formatNumber(value), x + barWidth * 0.31, y - 12);
  });

  if (chartType.value === "line") {
    ctx.stroke();
    points.forEach(({ x, y }) => {
      ctx.fillStyle = "#2f68e8";
      ctx.beginPath();
      ctx.arc(x + barWidth * 0.31, y, 7, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#ffffff";
      ctx.beginPath();
      ctx.arc(x + barWidth * 0.31, y, 3, 0, Math.PI * 2);
      ctx.fill();
    });
  }

  ctx.fillStyle = "#1f2937";
  ctx.font = "700 26px Segoe UI, sans-serif";
  ctx.textAlign = "left";
  ctx.fillText(`${analysis.primary.header} 추이`, padding, 34);
}

function buildReport(analysis) {
  const first = analysis.primary.values[0];
  const last = analysis.primary.values.at(-1);
  const change = first === 0 ? 0 : ((last - first) / first) * 100;
  const bestIndex = analysis.primary.values.indexOf(Math.max(...analysis.primary.values));
  const weakIndex = analysis.primary.values.indexOf(Math.min(...analysis.primary.values));

  return [
    "[요약]",
    `${analysis.primary.header}는 전체 ${analysis.primary.values.length}개 구간에서 합계 ${analysis.metrics[0].value}, 평균 ${analysis.metrics[1].value}를 기록했습니다.`,
    "",
    "[핵심 인사이트]",
    `1. 가장 높은 구간은 ${analysis.labels[bestIndex]}이며 값은 ${formatNumber(analysis.primary.values[bestIndex])}입니다.`,
    `2. 가장 낮은 구간은 ${analysis.labels[weakIndex]}이며 값은 ${formatNumber(analysis.primary.values[weakIndex])}입니다.`,
    `3. 첫 구간 대비 마지막 구간은 ${change >= 0 ? "+" : ""}${change.toFixed(1)}% 변화했습니다.`,
    "",
    "[시사점]",
    change >= 0
      ? "전반적으로 상승 흐름이 확인됩니다. 증가 구간의 원인을 분리해 반복 가능한 실행 전략으로 정리하는 것이 좋습니다."
      : "전반적으로 하락 흐름이 확인됩니다. 급락 구간의 비용, 고객수, 캠페인 변수를 함께 점검하는 것이 좋습니다.",
  ].join("\n");
}

function setActiveStep(stepNumber) {
  document.querySelectorAll(".step").forEach((step) => {
    step.classList.toggle("active", Number(step.dataset.step) <= stepNumber);
  });
}

function populateColumnSelect(table, numericColumns) {
  columnSelect.innerHTML = numericColumns
    .map((column) => `<option value="${escapeHtml(column.header)}">${escapeHtml(column.header)}</option>`)
    .join("");
  columnSelect.disabled = false;
}

function renderTablePreview(table) {
  const rows = table.rows.slice(0, 20);
  tablePreview.innerHTML = `
    <table>
      <thead>
        <tr>${table.headers.map((header) => `<th>${escapeHtml(header)}</th>`).join("")}</tr>
      </thead>
      <tbody>
        ${rows
          .map((row) => `<tr>${table.headers.map((header) => `<td>${escapeHtml(row[header])}</td>`).join("")}</tr>`)
          .join("")}
      </tbody>
    </table>
  `;
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function download(filename, mimeType, content) {
  const blob = new Blob([content], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  link.click();
  URL.revokeObjectURL(url);
}

function toCsv(table) {
  const quote = (value) => `"${String(value).replaceAll('"', '""')}"`;
  return [table.headers.map(quote).join(","), ...table.rows.map((row) => table.headers.map((header) => quote(row[header])).join(","))].join("\n");
}

function runAnalysis() {
  try {
    const table = currentTable || parseTable(dataInput.value);
    const selectedHeader = columnSelect.disabled ? "" : columnSelect.value;
    const analysis = analyze(table, selectedHeader);
    const report = buildReport(analysis);
    currentAnalysis = { ...analysis, report };
    currentTable = table;

    populateColumnSelect(table, analysis.numericColumns);
    columnSelect.value = analysis.primary.header;
    renderMetrics(analysis.metrics);
    drawChart(analysis);
    renderTablePreview(table);
    reportOutput.textContent = report;
    downloadCsv.disabled = false;
    downloadReport.disabled = false;
    printReport.disabled = false;
    downloadChart.disabled = false;
    setActiveStep(4);
  } catch (error) {
    metricCards.innerHTML = `<div class="empty">${error.message}</div>`;
    reportOutput.textContent = "데이터 형식을 확인한 뒤 다시 분석해 주세요.";
    downloadCsv.disabled = true;
    downloadReport.disabled = true;
    printReport.disabled = true;
    downloadChart.disabled = true;
    setActiveStep(1);
  }
}

function runTable(table) {
  currentTable = table;
  dataInput.value = tableToText(table);
  runAnalysis();
}

function tableToText(table) {
  return [
    table.headers.join("\t"),
    ...table.rows.map((row) => table.headers.map((header) => row[header] ?? "").join("\t")),
  ].join("\n");
}

sampleButton.addEventListener("click", () => {
  dataInput.value = sampleData;
  currentTable = null;
  setActiveStep(1);
});

clearButton.addEventListener("click", () => {
  dataInput.value = "";
  currentAnalysis = null;
  currentTable = null;
  metricCards.innerHTML = '<div class="empty">분석할 데이터를 기다리는 중입니다.</div>';
  reportOutput.textContent = "데이터를 분석하면 여기에 자동 보고서가 생성됩니다.";
  tablePreview.innerHTML = '<div class="empty">데이터를 분석하면 표 미리보기가 표시됩니다.</div>';
  chartCanvas.getContext("2d").clearRect(0, 0, chartCanvas.width, chartCanvas.height);
  columnSelect.innerHTML = "<option>수치 열 자동 선택</option>";
  columnSelect.disabled = true;
  downloadCsv.disabled = true;
  downloadReport.disabled = true;
  printReport.disabled = true;
  downloadChart.disabled = true;
  setActiveStep(1);
});

analyzeButton.addEventListener("click", runAnalysis);

dataInput.addEventListener("input", () => {
  currentTable = null;
});

columnSelect.addEventListener("change", runAnalysis);

chartType.addEventListener("change", () => {
  if (currentAnalysis) drawChart(currentAnalysis);
});

fileInput.addEventListener("change", () => {
  const file = fileInput.files?.[0];
  if (file) readFile(file);
});

fileDrop.addEventListener("dragover", (event) => {
  event.preventDefault();
  fileDrop.classList.add("dragging");
});

fileDrop.addEventListener("dragleave", () => {
  fileDrop.classList.remove("dragging");
});

fileDrop.addEventListener("drop", (event) => {
  event.preventDefault();
  fileDrop.classList.remove("dragging");
  const file = event.dataTransfer.files?.[0];
  if (file) readFile(file);
});

function readFile(file) {
  const extension = file.name.split(".").pop()?.toLowerCase();

  if (extension === "xlsx") {
    readXlsxFile(file);
    return;
  }

  if (extension === "xls") {
    metricCards.innerHTML = '<div class="empty">현재 .xls는 지원하지 않습니다. .xlsx로 저장한 뒤 다시 넣어주세요.</div>';
    return;
  }

  if (!["csv", "tsv", "txt"].includes(extension || "")) {
    metricCards.innerHTML = '<div class="empty">지원 파일 형식은 CSV, TSV, TXT, XLSX입니다.</div>';
    return;
  }

  const reader = new FileReader();
  reader.addEventListener("load", () => {
    dataInput.value = String(reader.result || "");
    currentTable = null;
    runAnalysis();
  });
  reader.readAsText(file, "utf-8");
}

async function readXlsxFile(file) {
  try {
    metricCards.innerHTML = '<div class="empty">엑셀 파일을 읽는 중입니다.</div>';
    const buffer = await file.arrayBuffer();
    const table = await parseXlsx(buffer);
    runTable(table);
  } catch (error) {
    currentAnalysis = null;
    currentTable = null;
    metricCards.innerHTML = `<div class="empty">${escapeHtml(error.message)}</div>`;
    reportOutput.textContent = "엑셀 파일을 읽지 못했습니다. 파일이 암호화되어 있거나 오래된 .xls 형식이면 .xlsx 또는 CSV로 저장해서 다시 시도해 주세요.";
    tablePreview.innerHTML = '<div class="empty">읽을 수 있는 표 데이터를 기다리는 중입니다.</div>';
    downloadCsv.disabled = true;
    downloadReport.disabled = true;
    printReport.disabled = true;
    downloadChart.disabled = true;
    setActiveStep(1);
  }
}

async function parseXlsx(buffer) {
  const files = await unzipXlsx(buffer);
  const workbookXml = decodeXml(files.get("xl/workbook.xml"));
  const relsXml = decodeXml(files.get("xl/_rels/workbook.xml.rels"));
  const sharedXml = decodeXml(files.get("xl/sharedStrings.xml") || new Uint8Array());
  const workbook = parseXml(workbookXml);
  const rels = parseXml(relsXml);
  const firstSheet = workbook.querySelector("sheet");

  if (!firstSheet) {
    throw new Error("엑셀 파일에서 시트를 찾지 못했습니다.");
  }

  const relId = firstSheet.getAttribute("r:id");
  const rel = [...rels.querySelectorAll("Relationship")].find((item) => item.getAttribute("Id") === relId);
  const target = rel?.getAttribute("Target") || "worksheets/sheet1.xml";
  const sheetPath = `xl/${target.replace(/^\/?xl\//, "")}`;
  const sheetXml = decodeXml(files.get(sheetPath));

  if (!sheetXml) {
    throw new Error("첫 번째 시트 데이터를 찾지 못했습니다.");
  }

  const sharedStrings = parseSharedStrings(sharedXml);
  const rows = parseSheetRows(sheetXml, sharedStrings);
  const nonEmptyRows = rows.filter((row) => row.some((cell) => String(cell ?? "").trim() !== ""));

  if (nonEmptyRows.length < 2) {
    throw new Error("분석할 표가 부족합니다. 첫 줄은 헤더, 둘째 줄부터 데이터가 필요합니다.");
  }

  const headers = nonEmptyRows[0].map((header, index) => String(header || `열${index + 1}`).trim());
  const dataRows = nonEmptyRows.slice(1).map((cells) =>
    headers.reduce((row, header, index) => {
      row[header] = cells[index] ?? "";
      return row;
    }, {}),
  );

  return { headers, rows: dataRows };
}

function parseXml(xmlText) {
  const documentXml = new DOMParser().parseFromString(xmlText, "application/xml");
  const parserError = documentXml.querySelector("parsererror");

  if (parserError) {
    throw new Error("엑셀 내부 XML을 읽는 중 오류가 발생했습니다.");
  }

  return documentXml;
}

function parseSharedStrings(xmlText) {
  if (!xmlText.trim()) return [];
  const xml = parseXml(xmlText);
  return [...xml.querySelectorAll("si")].map((item) =>
    [...item.querySelectorAll("t")].map((textNode) => textNode.textContent || "").join(""),
  );
}

function parseSheetRows(sheetXml, sharedStrings) {
  const xml = parseXml(sheetXml);
  const rows = [];

  xml.querySelectorAll("sheetData row").forEach((rowNode) => {
    const row = [];
    rowNode.querySelectorAll("c").forEach((cellNode) => {
      const ref = cellNode.getAttribute("r") || "";
      const columnIndex = excelColumnToIndex(ref.replace(/\d+/g, ""));
      row[columnIndex] = readCellValue(cellNode, sharedStrings);
    });
    rows.push(row);
  });

  return rows;
}

function readCellValue(cellNode, sharedStrings) {
  const type = cellNode.getAttribute("t");
  const rawValue = cellNode.querySelector("v")?.textContent ?? "";

  if (type === "s") return sharedStrings[Number(rawValue)] ?? "";
  if (type === "inlineStr") return cellNode.querySelector("is t")?.textContent ?? "";
  if (type === "b") return rawValue === "1" ? "TRUE" : "FALSE";

  const number = Number(rawValue);
  return rawValue !== "" && Number.isFinite(number) ? number : rawValue;
}

function excelColumnToIndex(columnRef) {
  return [...columnRef].reduce((index, char) => index * 26 + char.charCodeAt(0) - 64, 0) - 1;
}

async function unzipXlsx(buffer) {
  const bytes = new Uint8Array(buffer);
  const files = new Map();
  let offset = 0;

  while (offset < bytes.length - 4) {
    if (readUint32(bytes, offset) !== 0x04034b50) {
      offset += 1;
      continue;
    }

    const method = readUint16(bytes, offset + 8);
    const compressedSize = readUint32(bytes, offset + 18);
    const fileNameLength = readUint16(bytes, offset + 26);
    const extraLength = readUint16(bytes, offset + 28);
    const nameStart = offset + 30;
    const name = new TextDecoder().decode(bytes.slice(nameStart, nameStart + fileNameLength));
    const dataStart = nameStart + fileNameLength + extraLength;
    const dataEnd = dataStart + compressedSize;
    const compressed = bytes.slice(dataStart, dataEnd);

    if (compressedSize > 0 && !name.endsWith("/")) {
      files.set(name, method === 0 ? compressed : await inflateRaw(compressed));
    }

    offset = dataEnd;
  }

  if (!files.has("xl/workbook.xml")) {
    throw new Error("지원하지 않는 XLSX 구조입니다.");
  }

  return files;
}

async function inflateRaw(compressed) {
  if (!("DecompressionStream" in window)) {
    throw new Error("이 브라우저는 XLSX 압축 해제를 지원하지 않습니다. CSV로 저장해서 넣어주세요.");
  }

  const stream = new Blob([compressed]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

function decodeXml(bytes) {
  if (!bytes) return "";
  return new TextDecoder("utf-8").decode(bytes);
}

function readUint16(bytes, offset) {
  return bytes[offset] | (bytes[offset + 1] << 8);
}

function readUint32(bytes, offset) {
  return bytes[offset] | (bytes[offset + 1] << 8) | (bytes[offset + 2] << 16) | (bytes[offset + 3] << 24);
}

downloadCsv.addEventListener("click", () => {
  if (!currentAnalysis) return;
  download("data-insight.csv", "text/csv;charset=utf-8", `\ufeff${toCsv(currentAnalysis.table)}`);
});

downloadReport.addEventListener("click", () => {
  if (!currentAnalysis) return;
  download("insight-report.doc", "application/msword;charset=utf-8", currentAnalysis.report);
});

printReport.addEventListener("click", () => {
  if (!currentAnalysis) return;
  window.print();
});

downloadChart.addEventListener("click", () => {
  if (!currentAnalysis) return;
  const link = document.createElement("a");
  link.href = chartCanvas.toDataURL("image/png");
  link.download = "insight-chart.png";
  link.click();
});

drawChart({
  primary: { header: "예시 데이터", values: [12, 18, 14, 24, 29, 34] },
  labels: ["A", "B", "C", "D", "E", "F"],
});
