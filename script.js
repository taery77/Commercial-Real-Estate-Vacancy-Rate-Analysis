const state = {
  rawData: [],
  filteredData: [],
  columns: [],
  numericColumns: [],
  searchTerm: "",
  filters: {},
  sortColumn: null,
  sortDirection: "asc",
  sourceName: "샘플 데이터 없음",
  chartAll: null,
  chartRisk: null,
};

const els = {
  file: document.getElementById("excelFile"),
  search: document.getElementById("searchInput"),
  reset: document.getElementById("resetButton"),
  filters: document.getElementById("filtersContainer"),
  table: document.getElementById("tableContainer"),
  dataCount: document.getElementById("dataCount"),
  columnCount: document.getElementById("columnCount"),
  resultCount: document.getElementById("resultCount"),
  statusText: document.getElementById("statusText"),
  sourceName: document.getElementById("sourceName"),
  chartAllCanvas: document.getElementById("chartAllCanvas"),
  chartAllEmpty: document.getElementById("chartAllEmpty"),
  chartRiskCanvas: document.getElementById("chartRiskCanvas"),
  chartRiskEmpty: document.getElementById("chartRiskEmpty"),
  geminiApiKey: document.getElementById("geminiApiKey"),
  geminiModel: document.getElementById("geminiModel"),
  geminiModelCustom: document.getElementById("geminiModelCustom"),
  insightButton: document.getElementById("insightButton"),
  insightStatus: document.getElementById("insightStatus"),
  insightResult: document.getElementById("insightResult"),
};

const fmt = new Intl.NumberFormat("en-US");
const ROOT_REGION_LABELS = new Map([
  ["전국", "전국"],
  ["서울", "서울"],
  ["서울특별시", "서울"],
  ["부산", "부산"],
  ["부산광역시", "부산"],
  ["대구", "대구"],
  ["대구광역시", "대구"],
  ["인천", "인천"],
  ["인천광역시", "인천"],
  ["광주", "광주"],
  ["광주광역시", "광주"],
  ["대전", "대전"],
  ["대전광역시", "대전"],
  ["울산", "울산"],
  ["울산광역시", "울산"],
  ["세종", "세종"],
  ["세종특별자치시", "세종"],
  ["경기", "경기"],
  ["경기도", "경기"],
  ["강원", "강원"],
  ["강원도", "강원"],
  ["충북", "충북"],
  ["충청북도", "충북"],
  ["충남", "충남"],
  ["충청남도", "충남"],
  ["전북", "전북"],
  ["전북특별자치도", "전북"],
  ["전남", "전남"],
  ["전라남도", "전남"],
  ["경북", "경북"],
  ["경상북도", "경북"],
  ["경남", "경남"],
  ["경상남도", "경남"],
  ["제주", "제주"],
  ["제주특별자치도", "제주"],
]);

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function cssSafe(text) {
  return String(text).replace(/[^a-zA-Z0-9_-]/g, "-");
}

function normalizeRows(rows) {
  return rows.map((row) => {
    const normalized = {};
    Object.entries(row).forEach(([key, value]) => {
      normalized[String(key).trim()] = value === undefined || value === "" ? null : value;
    });
    return normalized;
  });
}

function inferColumns(rows) {
  const seen = new Set();
  const columns = [];
  rows.forEach((row) => {
    Object.keys(row).forEach((key) => {
      if (!seen.has(key)) {
        seen.add(key);
        columns.push(key);
      }
    });
  });
  return columns;
}

function deriveParentRegion(region, currentParent) {
  const value = String(region ?? "").trim();
  if (!value) return currentParent;
  if (ROOT_REGION_LABELS.has(value)) return ROOT_REGION_LABELS.get(value);
  return currentParent || value;
}

function preprocessRows(rows) {
  const processed = [];
  let currentParent = "";
  let skippedMetaRows = 0;

  rows.forEach((row) => {
    const normalized = { ...row };
    const region = String(normalized.지역 ?? normalized["지역명"] ?? normalized["시도"] ?? "").trim();

    if (skippedMetaRows < 2 && region === "지역") {
      skippedMetaRows += 1;
      return;
    }

    currentParent = deriveParentRegion(region, currentParent);

    if (Object.prototype.hasOwnProperty.call(normalized, "No")) delete normalized.No;
    if (Object.prototype.hasOwnProperty.call(normalized, "NO")) delete normalized.NO;

    if (region) {
      normalized.지역 = region;
      normalized.상위지역 = currentParent || region;
    }

    processed.push(normalized);
  });

  return processed;
}

function computeOverallAverageByParentRegion(rows, numericColumns) {
  const totals = new Map();

  rows.forEach((row) => {
    const parentRegion = String(row.상위지역 ?? "").trim();
    if (!parentRegion) return;

    const existing = totals.get(parentRegion) || { sum: 0, count: 0 };
    numericColumns.forEach((column) => {
      const value = Number(String(row[column] ?? "").replace(/,/g, ""));
      if (Number.isFinite(value)) {
        existing.sum += value;
        existing.count += 1;
      }
    });
    totals.set(parentRegion, existing);
  });

  const averages = new Map();
  totals.forEach((value, key) => {
    averages.set(key, value.count ? Number((value.sum / value.count).toFixed(2)) : null);
  });
  return averages;
}

function isNumericLike(value) {
  if (typeof value === "number") return Number.isFinite(value);
  if (typeof value !== "string") return false;
  return value.trim() !== "" && !Number.isNaN(Number(value.replace(/,/g, "")));
}

function compareValues(a, b, column) {
  const left = a?.[column];
  const right = b?.[column];
  if (left === right) return 0;
  if (left == null) return 1;
  if (right == null) return -1;
  const leftNum = Number(String(left).replace(/,/g, ""));
  const rightNum = Number(String(right).replace(/,/g, ""));
  if (isNumericLike(left) && isNumericLike(right)) return leftNum - rightNum;
  return String(left).localeCompare(String(right), "ko", { numeric: true, sensitivity: "base" });
}

function getQuarterColumns() {
  return state.columns.filter((column) => /20\d{2}년\s*\d+분기/.test(column));
}

function getRowAverage(row, columns) {
  const values = columns
    .map((column) => Number(String(row[column] ?? "").replace(/,/g, "")))
    .filter((value) => Number.isFinite(value));
  if (!values.length) return null;
  return values.reduce((sum, value) => sum + value, 0) / values.length;
}

function shouldHighlightRow(row) {
  const quarterColumns = getQuarterColumns();
  const rowAverage = getRowAverage(row, quarterColumns);
  const parentAverage = Number(String(row["상위지역별 공실률 전체 평균값"] ?? "").replace(/,/g, ""));
  if (!Number.isFinite(rowAverage) || !Number.isFinite(parentAverage) || parentAverage <= 0) return false;
  return rowAverage >= parentAverage * 2;
}

function getSelectedParentAverage(rows, quarterColumns) {
  const values = [];
  rows.forEach((row) => {
    quarterColumns.forEach((quarter) => {
      const value = Number(String(row[quarter] ?? "").replace(/,/g, ""));
      if (Number.isFinite(value)) values.push(value);
    });
  });
  if (!values.length) return null;
  return values.reduce((sum, value) => sum + value, 0) / values.length;
}

function getHighRiskSubregionSeries(rows, quarterColumns, parentAverage) {
  const subregions = [...new Map(rows.map((row) => [String(row.지역 ?? ""), row])).values()]
    .filter((row) => String(row.지역 ?? "") !== String(row.상위지역 ?? ""));

  return subregions
    .filter((row) => {
      const avg = getRowAverage(row, quarterColumns);
      return Number.isFinite(avg) && Number.isFinite(parentAverage) && avg >= parentAverage * 2;
    })
    .map((row, index) => {
      const color = `hsl(${(index * 53) % 360} 70% 50%)`;
      return {
        label: String(row.지역 ?? ""),
        data: quarterColumns.map((quarter) => {
          const value = Number(String(row[quarter] ?? "").replace(/,/g, ""));
          return Number.isFinite(value) ? value : null;
        }),
        borderColor: color,
        backgroundColor: color,
        borderWidth: 2,
        tension: 0.35,
        fill: false,
        spanGaps: true,
      };
    });
}

function setStatus(message) {
  els.statusText.textContent = message;
}

function applyState() {
  let rows = [...state.rawData];
  const term = state.searchTerm.trim().toLowerCase();
  if (term) {
    rows = rows.filter((row) => state.columns.some((column) => String(row[column] ?? "").toLowerCase().includes(term)));
  }
  for (const [column, value] of Object.entries(state.filters)) {
    if (value) rows = rows.filter((row) => String(row[column] ?? "") === value);
  }
  if (state.sortColumn) {
    rows.sort((a, b) => {
      const result = compareValues(a, b, state.sortColumn);
      return state.sortDirection === "asc" ? result : -result;
    });
  }
  state.filteredData = rows;
}

function renderFilters() {
  els.filters.innerHTML = "";
  const filterColumns = ["상위지역", "지역"].filter((column) => state.columns.includes(column));
  if (!filterColumns.length) return;

  filterColumns.forEach((column) => {
    let sourceRows = [...state.rawData];
    if (column === "지역" && state.filters["상위지역"]) {
      sourceRows = sourceRows.filter((row) => String(row["상위지역"] ?? "") === state.filters["상위지역"]);
    }
    const options = [...new Set(sourceRows.map((row) => row[column]).filter((value) => value !== null && value !== undefined && value !== ""))]
      .map((value) => String(value))
      .sort((a, b) => a.localeCompare(b, "ko", { numeric: true, sensitivity: "base" }));
    const wrap = document.createElement("div");
    wrap.className = "filter-item";
    wrap.innerHTML = `
      <label for="filter-${cssSafe(column)}">${escapeHtml(column)}</label>
      <select id="filter-${cssSafe(column)}" data-column="${escapeHtml(column)}">
        <option value="">전체</option>
        ${options.map((value) => `<option value="${escapeHtml(value)}">${escapeHtml(value)}</option>`).join("")}
      </select>
    `;
    const select = wrap.querySelector("select");
    select.addEventListener("change", (event) => {
      state.filters[column] = event.target.value;
      if (column === "상위지역") {
        state.filters["지역"] = "";
      }
      applyState();
      renderTable();
      renderFilters();
      renderChart();
    });
    els.filters.appendChild(wrap);
  });
}

function formatCell(value) {
  if (value === null || value === undefined || value === "") return "—";
  if (typeof value === "number") return Number.isInteger(value) ? fmt.format(value) : value.toLocaleString("en-US", { maximumFractionDigits: 6 });
  return String(value);
}

function renderTable() {
  const rows = state.filteredData;
  els.dataCount.textContent = fmt.format(state.rawData.length);
  els.columnCount.textContent = fmt.format(state.columns.length);
  els.resultCount.textContent = `${fmt.format(rows.length)} rows`;
  els.sourceName.textContent = state.sourceName;
  els.reset.disabled = !state.searchTerm && !Object.values(state.filters).some(Boolean) && !state.sortColumn;
  els.search.disabled = !state.rawData.length;

  if (!rows.length) {
    els.table.innerHTML = `
      <div class="empty-state">
        <h3>조건에 맞는 결과가 없습니다</h3>
        <p>검색어나 필터를 조정해 보세요.</p>
      </div>
    `;
    return;
  }

  const header = state.columns.map((column) => {
    const active = state.sortColumn === column ? ` <span class="sort-indicator">${state.sortDirection === "asc" ? "▲" : "▼"}</span>` : "";
    return `<th data-column="${escapeHtml(column)}" scope="col">${escapeHtml(column)}${active}</th>`;
  }).join("");

  const body = rows.map((row) => {
    const highlighted = shouldHighlightRow(row);
    return `<tr class="${highlighted ? "highlight-row" : ""}">${state.columns.map((column) => `<td>${escapeHtml(formatCell(row[column]))}</td>`).join("")}</tr>`;
  }).join("");

  els.table.innerHTML = `
    <table>
      <thead><tr>${header}</tr></thead>
      <tbody>${body}</tbody>
    </table>
  `;

  els.table.querySelectorAll("th[data-column]").forEach((th) => {
    th.addEventListener("click", () => {
      const column = th.dataset.column;
      state.sortDirection = state.sortColumn === column && state.sortDirection === "asc" ? "desc" : "asc";
      state.sortColumn = column;
      applyState();
      renderTable();
      renderChart();
    });
  });
}

function updateChartControls() {
  return;
}

function destroyChart() {
  if (state.chartAll) { state.chartAll.destroy(); state.chartAll = null; }
  if (state.chartRisk) { state.chartRisk.destroy(); state.chartRisk = null; }
}

function aggregateTimeSeriesByParentRegion(rows, quarterColumns) {
  const parentRegions = [...new Set(rows.map((row) => String(row.상위지역 ?? "").trim()).filter(Boolean))];
  const labels = quarterColumns.map((column) => column);
  const datasets = parentRegions.map((parentRegion, index) => {
    const values = quarterColumns.map((quarter) => {
      const items = rows.filter((row) => String(row.상위지역 ?? "").trim() === parentRegion);
      const quarterValues = items
        .map((row) => Number(String(row[quarter] ?? "").replace(/,/g, "")))
        .filter((value) => Number.isFinite(value));
      if (!quarterValues.length) return null;
      return Number((quarterValues.reduce((sum, value) => sum + value, 0) / quarterValues.length).toFixed(2));
    });

    const color = `hsl(${(index * 47) % 360} 70% 50%)`;
    return {
      label: parentRegion,
      data: values,
      borderColor: color,
      backgroundColor: color,
      borderWidth: 2,
      tension: 0.35,
      fill: false,
      spanGaps: true,
    };
  });

  return { labels, datasets };
}

function renderChart() {
  const quarterColumns = getQuarterColumns();
  if (!quarterColumns.length || !state.filteredData.length) {
    els.chartAllCanvas.style.display = "none";
    els.chartAllEmpty.style.display = "grid";
    els.chartRiskCanvas.style.display = "none";
    els.chartRiskEmpty.style.display = "grid";
    destroyChart();
    return;
  }

  const { labels, datasets } = aggregateTimeSeriesByParentRegion(state.filteredData, quarterColumns);
  if (!labels.length || !datasets.length) {
    els.chartAllCanvas.style.display = "none";
    els.chartAllEmpty.style.display = "grid";
    destroyChart();
  } else {
    els.chartAllCanvas.style.display = "block";
    els.chartAllEmpty.style.display = "none";
    if (state.chartAll) state.chartAll.destroy();
    state.chartAll = new Chart(els.chartAllCanvas, {
      type: "line",
      data: { labels, datasets },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { display: true, position: "top" },
          tooltip: { mode: "index", intersect: false },
        },
        scales: {
          x: { ticks: { color: "#cbd5e1" }, grid: { color: "rgba(148,163,184,0.08)" } },
          y: { ticks: { color: "#cbd5e1" }, grid: { color: "rgba(148,163,184,0.08)" } },
        },
      },
    });
  }

  const selectedParent = state.filters["상위지역"];
  if (!selectedParent) {
    els.chartRiskCanvas.style.display = "none";
    els.chartRiskEmpty.style.display = "grid";
    if (state.chartRisk) { state.chartRisk.destroy(); state.chartRisk = null; }
    return;
  }

  const parentRows = state.filteredData.filter((row) => String(row.상위지역 ?? "") === selectedParent);
  const parentAverage = getSelectedParentAverage(parentRows, quarterColumns);
  const highRiskRegions = getHighRiskSubregionSeries(parentRows, quarterColumns, parentAverage);

  if (!highRiskRegions.length) {
    els.chartRiskCanvas.style.display = "none";
    els.chartRiskEmpty.style.display = "grid";
    if (state.chartRisk) { state.chartRisk.destroy(); state.chartRisk = null; }
    return;
  }

  const riskLabels = quarterColumns;
  const riskDatasets = highRiskRegions;
  els.chartRiskCanvas.style.display = "block";
  els.chartRiskEmpty.style.display = "none";
  if (state.chartRisk) state.chartRisk.destroy();
  state.chartRisk = new Chart(els.chartRiskCanvas, {
    type: "line",
    data: { labels: riskLabels, datasets: riskDatasets },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { display: true, position: "top" },
        tooltip: { mode: "index", intersect: false },
      },
      scales: {
        x: { ticks: { color: "#cbd5e1" }, grid: { color: "rgba(148,163,184,0.08)" } },
        y: { ticks: { color: "#cbd5e1" }, grid: { color: "rgba(148,163,184,0.08)" } },
      },
    },
  });
}

function buildAnalysisPayload() {
  const sampleRows = state.filteredData.slice(0, 50);
  const stats = {};
  state.numericColumns.forEach((column) => {
    const values = state.filteredData
      .map((row) => Number(String(row[column]).replace(/,/g, "")))
      .filter((value) => Number.isFinite(value));
    if (!values.length) return;
    const sum = values.reduce((a, b) => a + b, 0);
    const mean = sum / values.length;
    const sorted = [...values].sort((a, b) => a - b);
    const median = sorted[Math.floor(sorted.length / 2)];
    stats[column] = {
      count: values.length,
      mean: Number(mean.toFixed(4)),
      median,
      min: Math.min(...values),
      max: Math.max(...values),
      stddev: Number(Math.sqrt(values.reduce((acc, n) => acc + (n - mean) ** 2, 0) / values.length).toFixed(4)),
    };
  });
  const quarterColumns = getQuarterColumns();
  const selectedParent = state.filters["상위지역"] || null;
  const parentRows = selectedParent
    ? state.filteredData.filter((row) => String(row.상위지역 ?? "") === selectedParent)
    : [];
  const parentAverage = selectedParent ? getSelectedParentAverage(parentRows, quarterColumns) : null;
  const highRiskRegions = selectedParent ? getHighRiskSubregionSeries(parentRows, quarterColumns, parentAverage) : [];

  return {
    sourceName: state.sourceName,
    totalRows: state.filteredData.length,
    columns: state.columns,
    numericColumns: state.numericColumns,
    chart: {
      allParentRegionTimeSeries: true,
      selectedParentRegion: selectedParent,
      parentRegionAverage: parentAverage,
      highRiskSubregions: highRiskRegions.map((dataset) => dataset.label),
      quarterColumns,
    },
    stats,
    sampleRows,
  };
}

function formatPersonaPrompt(payload) {
  return `
You are the persona defined in the attached PDF, "Gemini Master Persona".
You are a senior analyst specializing in Korean commercial real estate and credit risk.
Your job is to analyze the uploaded Excel data and the chart context as a financial institution research report.
Write the final answer in Korean only.
The output must follow this exact structure:
1. 요약
2. 주요지표
3. 시장분석
4. 위험평가

Persona rules:
- Use an objective, quantitative, research-report tone.
- Explain numbers in sentences, not just as a list.
- Do not invent data that is not present.
- Always interpret the meaning of the chart, not only the values.
- If data validation issues exist, mention them briefly inside the summary or market analysis.
- In 위험평가, 반드시 Low / Medium / High 중 하나로 평가하세요.
- Use the selected chart context to explain the main trend and the high-risk subregions.
- If a selected parent region exists, explain why its high-risk subregions are important.
- Keep each section concise but information-dense.
- If the data is sparse, say so clearly and avoid overstatement.

Current data:
${JSON.stringify(payload, null, 2)}
`.trim();
}

async function requestGeminiInsight() {
  const apiKey = (els.geminiApiKey.value || localStorage.getItem("geminiApiKey") || "").trim();
  const customModel = (els.geminiModelCustom.value || "").trim();
  const model = customModel || els.geminiModel.value || "gemini-1.5-flash";
  if (!apiKey) {
    els.insightStatus.textContent = "Gemini API Key를 입력해 주세요.";
    return;
  }
  localStorage.setItem("geminiApiKey", apiKey);
  localStorage.setItem("geminiModel", els.geminiModel.value || "gemini-1.5-flash");
  if (customModel) localStorage.setItem("geminiModelCustom", customModel);
  els.insightStatus.textContent = "인사이트 생성 중...";
  els.insightResult.textContent = "";
  try {
    const payload = buildAnalysisPayload();
    const prompt = formatPersonaPrompt(payload);
    const modelCandidates = [
      model,
      "gemini-2.5-pro",
      "gemini-2.5-flash",
      "gemini-2.0-flash",
      "gemini-1.5-flash",
      "gemini-1.5-flash-latest",
    ];
    let lastError = null;
    let text = "";
    for (const candidate of [...new Set(modelCandidates.filter(Boolean))]) {
      const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(candidate)}:generateContent?key=${encodeURIComponent(apiKey)}`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
        contents: [{ role: "user", parts: [{ text: prompt }] }],
        generationConfig: {
          temperature: 0.35,
          topP: 0.9,
          maxOutputTokens: 5000,
        },
      }),
      });
      if (!response.ok) {
        const errorText = await response.text();
        lastError = `${candidate}: ${errorText}`;
        continue;
      }
      const data = await response.json();
      text = data?.candidates?.[0]?.content?.parts?.map((part) => part.text || "").join("\n").trim() || "";
      if (text) break;
      lastError = "응답에서 인사이트 텍스트를 찾지 못했습니다.";
    }
    if (!text) throw new Error(`Gemini API 오류: ${lastError || "알 수 없는 오류"}`);
    els.insightResult.textContent = text;
    els.insightStatus.textContent = "인사이트 생성 완료";
  } catch (error) {
    console.error(error);
    els.insightStatus.textContent = "인사이트 생성 실패";
    els.insightResult.textContent = error.message || "알 수 없는 오류";
  }
}

function loadData(rows, sourceName) {
  state.rawData = preprocessRows(normalizeRows(rows));
  const averageByParentRegion = computeOverallAverageByParentRegion(
    state.rawData,
    inferColumns(state.rawData).filter((column) => column !== "상위지역" && column !== "지역"),
  );
  const inferredColumns = inferColumns(state.rawData);
  state.columns = [
    "상위지역",
    "지역",
    ...inferredColumns.filter((column) => column !== "상위지역" && column !== "지역"),
    "상위지역별 공실률 전체 평균값",
  ].filter((column, index, array) => array.indexOf(column) === index);
  state.rawData = state.rawData.map((row) => ({
    ...row,
    "상위지역별 공실률 전체 평균값": averageByParentRegion.get(String(row.상위지역 ?? "").trim()) ?? null,
  }));
  state.numericColumns = state.columns.filter((column) => state.rawData.some((row) => isNumericLike(row[column])));
  state.filteredData = [...state.rawData];
  state.searchTerm = "";
  state.filters = {};
  state.sortColumn = null;
  state.sortDirection = "asc";
  state.sourceName = sourceName;
  els.search.value = "";
  setStatus(`데이터 준비 완료: ${sourceName}`);
  renderFilters();
  applyState();
  updateChartControls();
  renderTable();
  renderChart();
}

function detectSheetRows(sheet) {
  const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, blankrows: false });
  let headerIndex = -1;
  let bestScore = 0;
  const scanLimit = Math.min(matrix.length, 25);
  for (let i = 0; i < scanLimit; i += 1) {
    const row = matrix[i] || [];
    const nonEmpty = row.filter((cell) => cell !== null && cell !== "").length;
    if (nonEmpty > bestScore) {
      bestScore = nonEmpty;
      headerIndex = i;
    }
  }
  if (headerIndex < 0) return [];
  const headerRow = matrix[headerIndex].map((cell, index) => String(cell ?? `Column ${index + 1}`).trim() || `Column ${index + 1}`);
  const body = matrix.slice(headerIndex + 1).filter((row) => row.some((cell) => cell !== null && cell !== ""));
  return body.map((row) => {
    const record = {};
    headerRow.forEach((header, index) => {
      record[header] = row[index] ?? null;
    });
    return record;
  });
}

async function parseFile(file) {
  const ext = file.name.split(".").pop().toLowerCase();
  if (ext === "csv") {
    const text = await file.text();
    const workbook = XLSX.read(text, { type: "string" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    return detectSheetRows(sheet);
  }
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array" });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  return detectSheetRows(sheet);
}

els.file.addEventListener("change", async (event) => {
  const file = event.target.files?.[0];
  if (!file) return;
  try {
    setStatus(`업로드 처리 중: ${file.name}`);
    const rows = await parseFile(file);
    if (!rows.length) throw new Error("파일에서 읽을 데이터가 없습니다.");
    loadData(rows, file.name);
  } catch (error) {
    console.error(error);
    setStatus("파일 처리 실패");
    els.table.innerHTML = `<div class="empty-state"><h3>파일을 불러오지 못했습니다</h3><p>${escapeHtml(error.message || "알 수 없는 오류")}</p></div>`;
  }
});

els.search.addEventListener("input", (event) => {
  state.searchTerm = event.target.value;
  applyState();
  renderTable();
  renderChart();
});

els.reset.addEventListener("click", () => {
  state.searchTerm = "";
  state.filters = {};
  state.sortColumn = null;
  state.sortDirection = "asc";
  els.search.value = "";
  applyState();
  renderFilters();
  renderTable();
  renderChart();
});

els.insightButton.addEventListener("click", requestGeminiInsight);
const savedApiKey = localStorage.getItem("geminiApiKey");
if (savedApiKey) els.geminiApiKey.value = savedApiKey;
const savedModel = localStorage.getItem("geminiModel");
if (savedModel) els.geminiModel.value = savedModel;
const savedCustomModel = localStorage.getItem("geminiModelCustom");
if (savedCustomModel) els.geminiModelCustom.value = savedCustomModel;

setStatus("대기 중");
renderTable();
updateChartControls();
renderChart();

