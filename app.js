const state = {
  detailRows: [],
  summaryRows: [],
  meta: null,
};

const el = {
  fileInput: document.getElementById("fileInput"),
  overtimeStart: document.getElementById("overtimeStart"),
  ignoreUnderMinutes: document.getElementById("ignoreUnderMinutes"),
  parseBtn: document.getElementById("parseBtn"),
  exportDetailCsvBtn: document.getElementById("exportDetailCsvBtn"),
  exportSummaryCsvBtn: document.getElementById("exportSummaryCsvBtn"),
  exportXlsxBtn: document.getElementById("exportXlsxBtn"),
  status: document.getElementById("status"),
  matrixPanel: document.getElementById("matrixPanel"),
  matrixHeadRow: document.getElementById("matrixHeadRow"),
  matrixTableBody: document.querySelector("#matrixTable tbody"),
};

el.parseBtn.addEventListener("click", onParseClick);
el.exportDetailCsvBtn.addEventListener("click", () =>
  exportCsv(state.detailRows, "每日明细"),
);
el.exportSummaryCsvBtn.addEventListener("click", () =>
  exportCsv(state.summaryRows, "人员汇总"),
);
el.exportXlsxBtn.addEventListener("click", exportXlsx);

function setStatus(message, isError = false) {
  el.status.textContent = message;
  el.status.style.color = isError ? "#b91c1c" : "#475569";
}

function escapeHtml(text) {
  return String(text ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

function parseTimeToMinutes(timeStr) {
  const m = String(timeStr || "").match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return null;
  const h = Number(m[1]);
  const min = Number(m[2]);
  if (
    Number.isNaN(h) ||
    Number.isNaN(min) ||
    h < 0 ||
    h > 23 ||
    min < 0 ||
    min > 59
  )
    return null;
  return h * 60 + min;
}

function toHHMM(totalMinutes) {
  const m = Math.max(0, Number(totalMinutes) || 0);
  const h = Math.floor(m / 60);
  const mm = m % 60;
  return String(h).padStart(2, "0") + ":" + String(mm).padStart(2, "0");
}

function parseYMD(isoDate) {
  const m = String(isoDate).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  return {
    y: Number(m[1]),
    m: Number(m[2]),
    d: Number(m[3]),
  };
}

function formatYMD(dateObj) {
  const y = dateObj.getFullYear();
  const m = String(dateObj.getMonth() + 1).padStart(2, "0");
  const d = String(dateObj.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function addDays(isoDate, days) {
  const parsed = parseYMD(isoDate);
  if (!parsed) return isoDate;
  const dt = new Date(parsed.y, parsed.m - 1, parsed.d);
  dt.setDate(dt.getDate() + days);
  return formatYMD(dt);
}

function toMMDD(isoDate) {
  const parsed = parseYMD(isoDate);
  if (!parsed) return isoDate;
  return `${String(parsed.m).padStart(2, "0")}-${String(parsed.d).padStart(2, "0")}`;
}

function extractDateRange(titleText) {
  const m = String(titleText || "").match(
    /(\d{4}-\d{2}-\d{2})\s*至\s*(\d{4}-\d{2}-\d{2})/,
  );
  if (!m) return null;
  return { startDate: m[1], endDate: m[2] };
}

function calcDayCount(startDate, endDate) {
  const p1 = parseYMD(startDate);
  const p2 = parseYMD(endDate);
  if (!p1 || !p2) return 0;
  const d1 = new Date(p1.y, p1.m - 1, p1.d).getTime();
  const d2 = new Date(p2.y, p2.m - 1, p2.d).getTime();
  const oneDay = 24 * 60 * 60 * 1000;
  return Math.floor((d2 - d1) / oneDay) + 1;
}

function parsePunchTimes(cellText) {
  return String(cellText || "").match(/\b\d{1,2}:\d{2}\b/g) || [];
}

function parseNonNegativeInt(value, fieldName) {
  const n = Number(value);
  if (!Number.isInteger(n) || n < 0) {
    throw new Error(`${fieldName} 必须是大于等于 0 的整数`);
  }
  return n;
}

function applyOvertimeRule(rawMinutes, options) {
  let minutes = Math.max(0, Number(rawMinutes) || 0);
  const { ignoreUnderMinutes } = options;

  // 小于阈值直接不计入，其余按实际分钟计入。
  if (minutes < ignoreUnderMinutes) return 0;
  return minutes;
}

function toCsvContent(rows) {
  if (!rows.length) return "";
  const headers = Object.keys(rows[0]);
  const escapeCell = (val) => {
    const str = String(val ?? "");
    if (/[",\n]/.test(str)) return `"${str.replace(/"/g, '""')}"`;
    return str;
  };
  const lines = [headers.join(",")];
  for (const row of rows) {
    lines.push(headers.map((k) => escapeCell(row[k])).join(","));
  }
  return "\uFEFF" + lines.join("\n");
}

function downloadBlob(content, filename, mimeType) {
  const blob = new Blob([content], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function exportCsv(rows, prefix) {
  if (!rows.length) {
    setStatus("没有可导出的数据", true);
    return;
  }
  const stamp = new Date();
  const name = `${prefix}_${formatYMD(stamp)}.csv`;
  downloadBlob(toCsvContent(rows), name, "text/csv;charset=utf-8");
}

function exportXlsx() {
  const model = buildMatrixModel();
  if (!model) {
    setStatus("没有可导出的数据", true);
    return;
  }

  const aoa = [
    model.headers,
    ...model.rows.map((row) => [row.nameLabel, ...row.cells, row.total]),
  ];

  const wb = XLSX.utils.book_new();
  const wsMatrix = XLSX.utils.aoa_to_sheet(aoa);
  wsMatrix["!cols"] = [
    { wch: 18 },
    ...model.dateCols.map(() => ({ wch: 14 })),
    { wch: 14 },
  ];
  XLSX.utils.book_append_sheet(wb, wsMatrix, "矩阵视图");
  XLSX.writeFile(wb, `加班统计_${formatYMD(new Date())}.xlsx`);
}

function getDateColumns() {
  if (!state.meta) return [];
  return Array.from({ length: state.meta.dayCount }, (_, i) =>
    addDays(state.meta.startDate, i),
  );
}

function buildMatrixModel() {
  const dateCols = getDateColumns();
  if (!dateCols.length || !state.summaryRows.length) return null;

  const dayMapByPerson = new Map();
  for (const row of state.detailRows) {
    const name = row.姓名;
    if (!dayMapByPerson.has(name)) dayMapByPerson.set(name, new Map());
    const personDayMap = dayMapByPerson.get(name);
    const date = row.日期;
    const current = personDayMap.get(date) || { minutes: 0, punches: [] };
    const incoming = Number(row["加班时长(分钟)"] || 0);
    const punchParts = String(row["打卡时间"] || "")
      .split(" / ")
      .map((s) => s.trim())
      .filter(Boolean);

    for (const p of punchParts) {
      if (!current.punches.includes(p)) current.punches.push(p);
    }

    current.minutes += incoming;
    personDayMap.set(date, current);
  }

  const headers = ["名称", ...dateCols.map((d) => toMMDD(d)), "月合计"];
  const rows = [];

  for (const summaryRow of state.summaryRows) {
    const name = summaryRow.姓名;
    const personDays = dayMapByPerson.get(name) || new Map();
    const punchCells = dateCols.map((d) => {
      const entry = personDays.get(d);
      return entry && entry.punches.length ? entry.punches.join(" / ") : "-";
    });
    const overtimeCells = dateCols.map((d) => {
      const entry = personDays.get(d);
      return toHHMM(Number(entry?.minutes || 0));
    });
    const minuteCells = dateCols.map((d) => {
      const entry = personDays.get(d);
      return Number(entry?.minutes || 0);
    });

    rows.push({
      type: "punch",
      nameLabel: `${name} 打卡`,
      cells: punchCells,
      total: "-",
    });

    rows.push({
      type: "minute",
      nameLabel: `${name} 分钟`,
      cells: minuteCells,
      total: Number(summaryRow["月加班时长(分钟)"] || 0),
    });

    rows.push({
      type: "overtime",
      nameLabel: `${name} 小时`,
      cells: overtimeCells,
      total: summaryRow["月加班时长(HH:MM)"],
    });
  }

  return {
    dateCols,
    headers,
    rows,
  };
}

function renderMatrixTable() {
  const model = buildMatrixModel();
  if (!model) {
    el.matrixHeadRow.innerHTML = "";
    el.matrixTableBody.innerHTML = "";
    el.matrixPanel.hidden = true;
    return;
  }

  const headCells = model.headers.map((h, idx) => {
    if (idx === 0) return `<th class="sticky-col">${escapeHtml(h)}</th>`;
    return `<th>${escapeHtml(h)}</th>`;
  });
  el.matrixHeadRow.innerHTML = headCells.join("");

  const bodyRows = model.rows.map((row) => {
    let rowClass = "person-overtime-row";
    let cellClass = "num";
    let totalClass = "num total";

    if (row.type === "punch") {
      rowClass = "person-punch-row";
      cellClass = "punch";
      totalClass = "empty-total";
    } else if (row.type === "minute") {
      rowClass = "person-minute-row";
      cellClass = "num minute";
      totalClass = "num total minute-total";
    }

    const cellsHtml = row.cells
      .map((cell) => `<td class="${cellClass}">${escapeHtml(cell)}</td>`)
      .join("");

    return `<tr class="${rowClass}">
      <td class="name label sticky-col">${escapeHtml(row.nameLabel)}</td>
      ${cellsHtml}
      <td class="${totalClass}">${escapeHtml(row.total)}</td>
    </tr>`;
  });

  el.matrixTableBody.innerHTML = bodyRows.join("");
  el.matrixPanel.hidden = false;
}

function setExportButtonsEnabled(enabled) {
  el.exportDetailCsvBtn.disabled = !enabled;
  el.exportSummaryCsvBtn.disabled = !enabled;
  el.exportXlsxBtn.disabled = !enabled;
}

function computeOvertime(rows, options) {
  const { overtimeStartMinutes } = options;
  const titleCell = rows?.[0]?.[0] || "";
  const range = extractDateRange(titleCell);
  if (!range)
    throw new Error("未找到统计日期范围，请确认文件格式是否为钉钉打卡导出模板");

  const dayCount = calcDayCount(range.startDate, range.endDate);
  if (!dayCount || dayCount < 1) throw new Error("日期范围解析失败");

  const NAME_COL = 0;
  const DAY_START_COL = 6;
  const DATA_START_ROW = 4;

  const detailRows = [];
  const summaryMap = new Map();

  for (let i = DATA_START_ROW; i < rows.length; i += 1) {
    const row = rows[i] || [];
    const name = String(row[NAME_COL] || "").trim();
    if (!name) continue;

    let personTotal = summaryMap.get(name) || 0;

    for (let di = 0; di < dayCount; di += 1) {
      const date = addDays(range.startDate, di);
      const cellText = String(row[DAY_START_COL + di] || "");
      const punches = parsePunchTimes(cellText);

      let latest = "";
      let overtimeMinutes = 0;

      if (punches.length) {
        const minuteValues = punches
          .map((t) => parseTimeToMinutes(t))
          .filter((v) => Number.isInteger(v));

        if (minuteValues.length) {
          const latestMin = Math.max(...minuteValues);
          latest = toHHMM(latestMin);
          const rawOvertimeMinutes = Math.max(0, latestMin - overtimeStartMinutes);
          overtimeMinutes = applyOvertimeRule(rawOvertimeMinutes, options);
        }
      }

      personTotal += overtimeMinutes;
      detailRows.push({
        姓名: name,
        日期: date,
        打卡时间: punches.join(" / "),
        最晚打卡: latest,
        "加班时长(分钟)": overtimeMinutes,
        "加班时长(HH:MM)": toHHMM(overtimeMinutes),
      });
    }

    summaryMap.set(name, personTotal);
  }

  const summaryRows = Array.from(summaryMap.entries())
    .map(([name, total]) => ({
      姓名: name,
      "月加班时长(分钟)": total,
      "月加班时长(HH:MM)": toHHMM(total),
    }))
    .sort((a, b) => b["月加班时长(分钟)"] - a["月加班时长(分钟)"]);

  return {
    meta: {
      startDate: range.startDate,
      endDate: range.endDate,
      dayCount,
      personCount: summaryRows.length,
      overtimeStart: toHHMM(overtimeStartMinutes),
      ignoreUnderMinutes: options.ignoreUnderMinutes,
    },
    detailRows,
    summaryRows,
  };
}

async function onParseClick() {
  try {
    if (!window.XLSX)
      throw new Error("XLSX 解析库加载失败，请检查网络或刷新页面后重试");
    const file = el.fileInput.files?.[0];
    if (!file) throw new Error("请先选择一个 Excel 文件");

    const overtimeStartMinutes = parseTimeToMinutes(el.overtimeStart.value);
    if (overtimeStartMinutes === null) throw new Error("加班起算时间格式无效");
    const ignoreUnderMinutes = parseNonNegativeInt(
      el.ignoreUnderMinutes.value,
      "免计阈值",
    );

    setStatus("正在解析文件，请稍候...");
    setExportButtonsEnabled(false);

    const arrayBuffer = await file.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, {
      type: "array",
      cellDates: false,
    });
    const firstSheetName = workbook.SheetNames[0];
    if (!firstSheetName) throw new Error("Excel 中没有可读取的工作表");

    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[firstSheetName], {
      header: 1,
      raw: false,
      defval: "",
      blankrows: false,
    });

    const result = computeOvertime(rows, {
      overtimeStartMinutes,
      ignoreUnderMinutes,
    });
    state.detailRows = result.detailRows;
    state.summaryRows = result.summaryRows;
    state.meta = result.meta;

    renderMatrixTable();
    setExportButtonsEnabled(true);

    setStatus(
      `解析完成：${state.meta.personCount} 人，${state.meta.dayCount} 天 | 起算 ${state.meta.overtimeStart} | 小于 ${state.meta.ignoreUnderMinutes} 分钟不计入`,
    );
  } catch (err) {
    console.error(err);
    state.detailRows = [];
    state.summaryRows = [];
    state.meta = null;
    renderMatrixTable();
    setExportButtonsEnabled(false);

    setStatus(err?.message || "处理失败，请检查文件后重试", true);
  }
}
