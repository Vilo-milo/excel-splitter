const el = {
  dropZone: document.getElementById("dropZone"),
  fileInput: document.getElementById("fileInput"),
  fileRow: document.getElementById("fileRow"),
  fileName: document.getElementById("fileName"),
  sheetControls: document.getElementById("sheetControls"),
  sheetSelect: document.getElementById("sheetSelect"),
  headerRow: document.getElementById("headerRow"),
  metaRow: document.getElementById("metaRow"),
  rowCount: document.getElementById("rowCount"),
  columnCount: document.getElementById("columnCount"),
  columnList: document.getElementById("columnList"),
  criteriaInput: document.getElementById("criteriaInput"),
  interpretBtn: document.getElementById("interpretBtn"),
  planPlaceholder: document.getElementById("planPlaceholder"),
  planContent: document.getElementById("planContent"),
  planSummary: document.getElementById("planSummary"),
  groupChips: document.getElementById("groupChips"),
  filterList: document.getElementById("filterList"),
  errorList: document.getElementById("errorList"),
  previewPlaceholder: document.getElementById("previewPlaceholder"),
  previewTable: document.getElementById("previewTable"),
  groupSummary: document.getElementById("groupSummary"),
  groupCount: document.getElementById("groupCount"),
  groupTable: document.getElementById("groupTable"),
  exportBtn: document.getElementById("exportBtn"),
  status: document.getElementById("status")
};

const state = {
  workbook: null,
  fileName: "",
  sheetName: "",
  headers: [],
  rows: [],
  plan: null,
  groups: []
};

function toggle(node, visible) {
  node.hidden = !visible;
}

function setStatus(message, isError) {
  el.status.textContent = message || "";
  el.status.style.color = isError ? "var(--error)" : "var(--muted)";
}

function cellText(value) {
  if (value == null) return "";
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  if (typeof value === "object") return JSON.stringify(value);
  return String(value);
}

function fillTable(table, headers, rows) {
  table.innerHTML = "";
  const thead = document.createElement("thead");
  const headRow = document.createElement("tr");
  headers.forEach((header) => {
    const th = document.createElement("th");
    th.textContent = header;
    headRow.appendChild(th);
  });
  thead.appendChild(headRow);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  rows.forEach((row) => {
    const tr = document.createElement("tr");
    headers.forEach((_, index) => {
      const td = document.createElement("td");
      td.textContent = cellText(row[index]);
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  table.appendChild(tbody);
}

function renderPreview() {
  if (!state.rows.length) {
    toggle(el.previewTable, false);
    toggle(el.previewPlaceholder, true);
    el.previewPlaceholder.textContent = "No data rows found under the selected header row.";
    return;
  }
  const columns = state.headers.slice(0, 12);
  fillTable(el.previewTable, columns, state.rows.slice(0, 8));
  toggle(el.previewTable, true);
  toggle(el.previewPlaceholder, false);
}

function renderColumns() {
  el.columnList.innerHTML = "";
  state.headers.forEach((header) => {
    const chip = document.createElement("button");
    chip.type = "button";
    chip.className = "column-chip";
    chip.textContent = header;
    chip.title = "Insert column into criteria";
    chip.addEventListener("click", () => {
      const input = el.criteriaInput;
      const start = input.selectionStart == null ? input.value.length : input.selectionStart;
      const end = input.selectionEnd == null ? start : input.selectionEnd;
      const insert = input.value.trim() ? ` ${header} ` : `Split by ${header} `;
      input.value = input.value.slice(0, start) + insert + input.value.slice(end);
      input.focus();
      input.setSelectionRange(start + insert.length, start + insert.length);
      interpretNow();
    });
    el.columnList.appendChild(chip);
  });
}

function loadSheet(sheetName) {
  if (!state.workbook || !state.workbook.Sheets[sheetName]) return;
  state.sheetName = sheetName;
  const sheet = state.workbook.Sheets[sheetName];
  const matrix = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: true,
    defval: null,
    blankrows: false
  });
  const requested = Math.max(1, Number(el.headerRow.value) || 1);
  const headerIndex = Math.min(requested - 1, Math.max(0, matrix.length - 1));
  const headerValues = matrix[headerIndex] || [];
  const width = Math.max(headerValues.length, ...matrix.slice(headerIndex + 1).map((row) => row.length), 1);
  state.headers = Array.from({ length: width }, (_, index) => {
    const value = headerValues[index];
    const text = cellText(value).trim();
    return text || `Column ${index + 1}`;
  });
  state.rows = matrix
    .slice(headerIndex + 1)
    .filter((row) => Array.isArray(row) && row.some((cell) => cell != null && String(cell).trim() !== ""));
  el.rowCount.textContent = `${state.rows.length} data rows`;
  el.columnCount.textContent = `${state.headers.length} columns`;
  renderColumns();
  renderPreview();
  interpretNow();
}

function buildGroups() {
  if (!state.plan || state.plan.errors.length || !state.plan.groups.length) return [];
  const filtered = state.rows.filter((row) =>
    state.plan.filters.every((condition) => Criteria.evaluate(condition, row, state.headers))
  );
  const byKey = new Map();
  filtered.forEach((row) => {
    const parts = Criteria.groupKey(row, state.plan.groups, state.headers);
    const label = Criteria.groupLabel(parts);
    if (!byKey.has(label)) byKey.set(label, { label, parts, rows: [] });
    byKey.get(label).rows.push(row);
  });
  const groups = Array.from(byKey.values());
  const used = new Set();
  groups.forEach((group) => {
    const base = Criteria.safeName(group.label, 70);
    let name = base;
    let suffix = 2;
    while (used.has(name.toLowerCase())) {
      name = `${base}_${suffix}`;
      suffix += 1;
    }
    used.add(name.toLowerCase());
    group.filename = `${name}.xlsx`;
  });
  return groups;
}

function renderPlan() {
  const plan = state.plan;
  toggle(el.planPlaceholder, !plan);
  toggle(el.planContent, Boolean(plan));
  el.errorList.innerHTML = "";
  if (!plan) return;

  el.planSummary.textContent = plan.summary;
  el.groupChips.innerHTML = "";
  plan.groups.forEach((column) => {
    const chip = document.createElement("span");
    chip.className = "chip";
    chip.textContent = column;
    el.groupChips.appendChild(chip);
  });

  el.filterList.innerHTML = "";
  if (!plan.filters.length) {
    const item = document.createElement("li");
    item.className = "muted";
    item.textContent = "No filters; every row will be included.";
    el.filterList.appendChild(item);
  }
  plan.filters.forEach((condition) => {
    const item = document.createElement("li");
    item.textContent = Criteria.describe(condition);
    el.filterList.appendChild(item);
  });

  plan.errors.forEach((message) => {
    const item = document.createElement("li");
    item.textContent = message;
    el.errorList.appendChild(item);
  });

  state.groups = plan.errors.length ? [] : buildGroups();
  renderGroupSummary();
  el.exportBtn.disabled = !state.groups.length;
  if (state.groups.length) {
    setStatus(`${state.groups.length} workbook${state.groups.length === 1 ? "" : "s"} ready to download.`);
  } else if (plan.errors.length) {
    setStatus("Fix the highlighted criteria to enable export.", true);
  }
}

function renderGroupSummary() {
  toggle(el.groupSummary, state.groups.length > 0);
  if (!state.groups.length) return;
  const visible = state.groups.slice(0, 50);
  el.groupCount.textContent =
    state.groups.length > 50 ? `Showing first 50 of ${state.groups.length}` : `${state.groups.length} files`;
  fillTable(
    el.groupTable,
    ["File", "Split value", "Rows"],
    visible.map((group) => [group.filename, group.label, group.rows.length])
  );
}

function interpretNow() {
  if (!state.headers.length) return;
  state.plan = Criteria.interpret(el.criteriaInput.value, state.headers);
  renderPlan();
}

async function handleFile(file) {
  if (!file) return;
  setStatus("Reading workbook...");
  try {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(new Uint8Array(buffer), { type: "array", cellDates: true, raw: true });
    state.workbook = workbook;
    state.fileName = file.name;
    el.fileName.textContent = file.name;
    toggle(el.fileRow, true);
    toggle(el.sheetControls, true);
    toggle(el.metaRow, true);
    el.sheetSelect.innerHTML = "";
    workbook.SheetNames.forEach((name) => {
      const option = document.createElement("option");
      option.value = name;
      option.textContent = name;
      el.sheetSelect.appendChild(option);
    });
    loadSheet(workbook.SheetNames[0]);
    setStatus("Workbook loaded.");
  } catch (error) {
    setStatus(`Could not read this file: ${error.message}`, true);
  }
}

async function exportWorkbooks() {
  if (!state.groups.length) return;
  el.exportBtn.disabled = true;
  setStatus("Building workbooks...");
  const zip = new JSZip();
  try {
    for (const group of state.groups) {
      const rows = [state.headers.slice()].concat(
        group.rows.map((row) => state.headers.map((_, index) => (row[index] == null ? null : row[index])))
      );
      const sheet = XLSX.utils.aoa_to_sheet(rows, { cellDates: true });
      sheet["!cols"] = state.headers.map((header) => ({
        wch: Math.max(10, Math.min(40, cellText(header).length + 3))
      }));
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, sheet, Criteria.safeName(group.label, 28) || "Group");
      zip.file(group.filename, XLSX.write(workbook, { bookType: "xlsx", type: "array" }));
    }
    const report = [
      "Excel Split Studio report",
      "",
      "Criteria:",
      state.plan.raw,
      "",
      "Interpretation:",
      state.plan.summary,
      "",
      "Filters:",
      ...state.plan.filters.map((condition) => Criteria.describe(condition)),
      "",
      "Files:",
      ...state.groups.map((group) => `${group.filename} - ${group.rows.length} rows`)
    ].join("\n");
    zip.file("split_report.txt", report);

    setStatus("Compressing ZIP...");
    const blob = await zip.generateAsync({ type: "blob", compression: "DEFLATE" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    const baseName = Criteria.safeName(state.fileName.replace(/\.[^.]+$/, ""), 40) || "workbook";
    link.href = url;
    link.download = `split_${baseName}.zip`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
    setStatus(`Downloaded ${state.groups.length} workbooks.`);
  } catch (error) {
    setStatus(`Export failed: ${error.message}`, true);
  } finally {
    el.exportBtn.disabled = !state.groups.length;
  }
}

el.dropZone.addEventListener("click", () => el.fileInput.click());
el.dropZone.addEventListener("keydown", (event) => {
  if (event.key === "Enter" || event.key === " ") {
    event.preventDefault();
    el.fileInput.click();
  }
});
el.fileInput.addEventListener("change", (event) => handleFile(event.target.files[0]));
["dragenter", "dragover"].forEach((type) =>
  el.dropZone.addEventListener(type, (event) => {
    event.preventDefault();
    el.dropZone.classList.add("drag-over");
  })
);
["dragleave", "drop"].forEach((type) =>
  el.dropZone.addEventListener(type, (event) => {
    event.preventDefault();
    el.dropZone.classList.remove("drag-over");
  })
);
el.dropZone.addEventListener("drop", (event) => handleFile(event.dataTransfer.files[0]));
el.sheetSelect.addEventListener("change", (event) => loadSheet(event.target.value));
el.headerRow.addEventListener("change", () => loadSheet(state.sheetName));
el.interpretBtn.addEventListener("click", interpretNow);
el.exportBtn.addEventListener("click", exportWorkbooks);
document.querySelectorAll(".example").forEach((button) => {
  button.addEventListener("click", () => {
    el.criteriaInput.value = button.dataset.example;
    interpretNow();
  });
});
let debounce;
el.criteriaInput.addEventListener("input", () => {
  clearTimeout(debounce);
  debounce = setTimeout(interpretNow, 250);
});
