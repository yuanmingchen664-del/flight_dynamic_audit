const form = document.querySelector("#auditForm");
const fileInput = document.querySelector("#fileInput");
const fileTitle = document.querySelector("#fileTitle");
const statusText = document.querySelector("#statusText");
const submitButton = document.querySelector("#submitButton");
const downloadLink = document.querySelector("#downloadLink");
const downloadReportButton = document.querySelector("#downloadReportButton");
const reportText = document.querySelector("#reportText");
const totalCount = document.querySelector("#totalCount");
const summaryGrid = document.querySelector("#summaryGrid");
const issueChart = document.querySelector("#issueChart");
const chartLegend = document.querySelector("#chartLegend");
const tabs = document.querySelector("#tabs");
const table = document.querySelector("#resultTable");

let latestFindings = {};
let activeCategory = "";
let sortState = { category: "", column: "", direction: "asc" };
let latestReportText = "";
const chartColors = ["#1f5fbf", "#1f8a5b", "#b56a11", "#b42318"];

fileInput.addEventListener("change", () => {
  fileTitle.textContent = fileInput.files[0]?.name || "选择 Excel 文件";
  statusText.textContent = fileInput.files[0] ? "文件已选择" : "等待上传";
});

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  if (!fileInput.files[0]) {
    setStatus("请选择 Excel 文件。", true);
    return;
  }

  const payload = new FormData();
  payload.append("file", fileInput.files[0]);
  submitButton.disabled = true;
  setStatus("正在检查...", false);
  resetDownload();
  resetReport();
  renderChart([]);

  try {
    const response = await fetch("/api/audit", { method: "POST", body: payload });
    const data = await response.json();
    if (!response.ok) {
      throw new Error(data.error || "检查失败");
    }
    latestFindings = data.findings || {};
    activeCategory = data.summary[0]?.category || "";
    renderSummary(data.summary, data.total);
    renderChart(data.visualSummary || data.summary);
    renderTabs(data.summary);
    renderTable(activeCategory);
    enableDownload(data.downloadUrl);
    setReport(data.reportText || "无问题航班");
    setStatus(`已完成：${data.fileName}`, false);
  } catch (error) {
    setStatus(error.message, true);
  } finally {
    submitButton.disabled = false;
  }
});

downloadReportButton.addEventListener("click", () => {
  if (!latestReportText) {
    return;
  }
  const blob = new Blob([latestReportText], { type: "text/plain;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = "督查报告.txt";
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
});

function setStatus(message, isError) {
  statusText.textContent = message;
  statusText.classList.toggle("error", isError);
}

renderChart([]);

function resetDownload() {
  downloadLink.href = "#";
  downloadLink.classList.add("disabled");
  downloadLink.setAttribute("aria-disabled", "true");
}

function resetReport() {
  latestReportText = "";
  reportText.value = "";
  downloadReportButton.disabled = true;
}

function setReport(text) {
  latestReportText = text;
  reportText.value = text;
  downloadReportButton.disabled = !text;
}

function enableDownload(url) {
  downloadLink.href = url;
  downloadLink.classList.remove("disabled");
  downloadLink.removeAttribute("aria-disabled");
}

function renderSummary(summary, total) {
  totalCount.textContent = total;
  summaryGrid.innerHTML = "";
  summary.forEach((item) => {
    const node = document.createElement("button");
    node.type = "button";
    node.className = "metric";
    node.innerHTML = `<span class="metric-label">${escapeHtml(item.category)}</span><strong>${item.count}</strong>`;
    node.addEventListener("click", () => {
      activeCategory = item.category;
      resetSortIfNeeded();
      renderTabs(summary);
      renderTable(activeCategory);
    });
    summaryGrid.appendChild(node);
  });
}

function renderChart(summary) {
  const ctx = issueChart.getContext("2d");
  const width = issueChart.width;
  const height = issueChart.height;
  ctx.clearRect(0, 0, width, height);
  chartLegend.innerHTML = "";

  const total = summary.reduce((sum, item) => sum + item.count, 0);
  if (!total) {
    ctx.fillStyle = "#eef3f8";
    ctx.beginPath();
    ctx.arc(width / 2, height / 2, 72, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = "#627083";
    ctx.font = "14px sans-serif";
    ctx.textAlign = "center";
    ctx.fillText("暂无数据", width / 2, height / 2 + 5);
    return;
  }

  let start = -Math.PI / 2;
  summary.forEach((item, index) => {
    const angle = (item.count / total) * Math.PI * 2;
    ctx.beginPath();
    ctx.moveTo(width / 2, height / 2);
    ctx.arc(width / 2, height / 2, 86, start, start + angle);
    ctx.closePath();
    ctx.fillStyle = chartColors[index % chartColors.length];
    ctx.fill();
    start += angle;

    const percent = ((item.count / total) * 100).toFixed(1).replace(".0", "");
    const legendItem = document.createElement("div");
    legendItem.className = "legend-item";
    legendItem.innerHTML = `<span style="background:${chartColors[index % chartColors.length]}"></span><strong>${escapeHtml(item.category)}</strong><em>${item.count} (${percent}%)</em>`;
    chartLegend.appendChild(legendItem);
  });
}

function renderTabs(summary) {
  tabs.innerHTML = "";
  summary.forEach((item) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = item.category === activeCategory ? "active" : "";
    button.textContent = `${item.category} (${item.count})`;
    button.addEventListener("click", () => {
      activeCategory = item.category;
      resetSortIfNeeded();
      renderTabs(summary);
      renderTable(activeCategory);
    });
    tabs.appendChild(button);
  });
}

function renderTable(category) {
  const rows = sortedRows(category);
  const columns = buildColumns(rows);
  table.querySelector("thead").innerHTML = "";
  table.querySelector("tbody").innerHTML = "";

  if (!rows.length) {
    table.querySelector("tbody").innerHTML = `<tr><td class="empty-state">该分类暂无航班</td></tr>`;
    return;
  }

  const headRow = document.createElement("tr");
  columns.forEach((column) => {
    const th = document.createElement("th");
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = headerLabel(category, column);
    button.addEventListener("click", () => {
      updateSort(category, column);
      renderTable(category);
    });
    th.appendChild(button);
    headRow.appendChild(th);
  });
  table.querySelector("thead").appendChild(headRow);

  rows.forEach((row) => {
    const tr = document.createElement("tr");
    columns.forEach((column) => {
      const td = document.createElement("td");
      td.textContent = row[column] || "";
      tr.appendChild(td);
    });
    table.querySelector("tbody").appendChild(tr);
  });
}

function resetSortIfNeeded() {
  if (sortState.category !== activeCategory) {
    sortState = { category: activeCategory, column: "", direction: "asc" };
  }
}

function updateSort(category, column) {
  if (sortState.category === category && sortState.column === column) {
    sortState.direction = sortState.direction === "asc" ? "desc" : "asc";
    return;
  }
  sortState = { category, column, direction: "asc" };
}

function sortedRows(category) {
  const rows = [...(latestFindings[category] || [])];
  if (sortState.category !== category || !sortState.column) {
    return rows;
  }
  const direction = sortState.direction === "asc" ? 1 : -1;
  return rows.sort((a, b) => compareValues(a[sortState.column], b[sortState.column]) * direction);
}

function compareValues(left, right) {
  const a = normalizeSortValue(left);
  const b = normalizeSortValue(right);
  if (a === b) {
    return 0;
  }
  return a > b ? 1 : -1;
}

function normalizeSortValue(value) {
  const text = String(value || "").trim();
  if (!text) {
    return "";
  }
  const numeric = Number(text);
  if (!Number.isNaN(numeric) && /^-?\d+(\.\d+)?$/.test(text)) {
    return numeric;
  }
  const timestamp = Date.parse(text.replace(" ", "T"));
  if (!Number.isNaN(timestamp) && /^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(text)) {
    return timestamp;
  }
  return text;
}

function headerLabel(category, column) {
  if (sortState.category !== category || sortState.column !== column) {
    return `${column} ↕`;
  }
  return `${column} ${sortState.direction === "asc" ? "↑" : "↓"}`;
}

function buildColumns(rows) {
  const preferred = [
    "源行号",
    "航班日期",
    "航班号",
    "性质",
    "机型",
    "机号",
    "起飞站",
    "落地站",
    "计飞",
    "预飞",
    "COBT",
    "TOBT",
    "CTOT",
    "机放",
    "通知上客",
    "开始上客",
    "关客舱门",
    "关货舱门",
    "晚关舱门",
    "Acars撤轮档",
    "实际撤轮档",
    "推出",
    "滑出",
    "Acars起",
    "实飞",
    "局达",
    "计达",
    "预达",
    "Acars达",
    "实达",
    "滑入",
    "开客舱门",
    "航班延误",
    "备注",
    "临界类型",
    "问题字段",
    "实达-计达(分钟)",
    "起飞机场四字码",
    "起飞机场滑行时间(分钟)",
    "起飞临界差值(分钟)",
    "输出备注",
    "检查说明",
  ];
  const keys = new Set(rows.flatMap((row) => Object.keys(row)));
  return preferred.filter((column) => keys.has(column));
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}
