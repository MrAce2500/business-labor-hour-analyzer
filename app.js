// Local-first workbook imports. Each source is kept separate in browser memory.
const importDefinitions = {
  salesOrders: {
    title: "Sales Orders",
    required: ["Order ID", "Client ID", "Channel", "Create Date", "Start Date", "Shipped Date", "Cancel Date", "SLA Pick", "SLA Pack", "Picked Units", "Packed Units", "Total Units", "Status"],
    preferredSheet: null
  },
  uphValues: {
    title: "UPH Values",
    required: ["Department", "Client ID", "UPH Goal", "Stretch Goal", "Tier"],
    preferredSheet: "All Departments (Flat)"
  },
  shiftSchedule: {
    title: "Shift Schedule",
    required: ["Department", "Shift", "Headcount"],
    preferredSheet: "Staffing List"
  },
  forecastVolume: {
    title: "Forecasted Volume",
    required: ["Date", "Client ID", "Channel", "Volume (Units)"],
    preferredSheet: null
  },
  slaDeadlines: {
    title: "SLA Deadlines",
    required: ["Department", "SLA Days"],
    preferredSheet: null
  }
};

const importedWorkbooks = {};
let activePreview = null;

function showPage(pageName) {
  const pages = document.querySelectorAll("[data-page]");
  const links = document.querySelectorAll("[data-page-link]");
  const knownPages = [...pages].map(page => page.dataset.page);
  const target = knownPages.includes(pageName) ? pageName : "overview";
  pages.forEach(page => {
    const active = page.dataset.page === target;
    page.hidden = !active;
    page.classList.toggle("active-page", active);
  });
  links.forEach(link => link.classList.toggle("active", link.dataset.pageLink === target));
  document.getElementById("page-title").textContent = target === "imports" ? "Imports" : "Dashboard";
  window.scrollTo({ top: 0, behavior: "smooth" });
}

document.addEventListener("click", event => {
  const link = event.target.closest("[data-page-link]");
  if (!link) return;
  event.preventDefault();
  const pageName = link.dataset.pageLink;
  history.pushState(null, "", `#${pageName}`);
  showPage(pageName);
});
window.addEventListener("popstate", () => showPage(location.hash.slice(1) || "overview"));
window.addEventListener("hashchange", () => showPage(location.hash.slice(1) || "overview"));
showPage(location.hash.slice(1) || "overview");

function normalizeHeader(value) {
  return String(value ?? "").trim().toLowerCase().replace(/\s+/g, " ");
}

function getSheetRows(workbook, sheetName) {
  return workbook.sheets[sheetName] || [];
}

function inspectSheet(rows, requiredHeaders) {
  const headers = rows.length ? rows[0].map(value => String(value ?? "").trim()) : [];
  const normalized = headers.map(normalizeHeader);
  const missing = requiredHeaders.filter(header => !normalized.includes(normalizeHeader(header)));
  const records = rows.slice(1).filter(row => row.some(value => value !== null && value !== ""));
  return { headers, missing, records };
}

function updateDashboard() {
  const loaded = Object.keys(importedWorkbooks).length;
  const totalRecords = Object.values(importedWorkbooks).reduce((sum, item) => sum + item.recordCount, 0);
  document.getElementById("import-count").textContent = `${loaded} of 5`;
  document.getElementById("file-status").textContent = loaded === 4 ? "All sources loaded" : loaded ? "Sources in progress" : "No files loaded";
  document.getElementById("file-detail").textContent = loaded ? Object.values(importedWorkbooks).map(item => item.fileName).join(" · ") : "Import your source workbooks to begin";
  document.getElementById("record-count").textContent = loaded ? totalRecords.toLocaleString() : "—";
}

function setImportMessage(card, message, isError = false) {
  const status = card.querySelector(".import-status");
  status.textContent = message;
  status.classList.toggle("is-error", isError);
}

function renderPreview(importKey, sheetName) {
  const workbook = importedWorkbooks[importKey];
  if (!workbook) return;
  const rows = getSheetRows(workbook, sheetName);
  const { headers, records } = inspectSheet(rows, importDefinitions[importKey].required);
  const table = document.getElementById("import-preview-table");
  document.getElementById("import-preview-title").textContent = `${importDefinitions[importKey].title} · ${sheetName}`;
  document.getElementById("import-preview-caption").textContent = `Showing up to 10 sample rows from ${workbook.fileName}.`;
  document.getElementById("import-preview-count").textContent = `${records.length.toLocaleString()} records`;
  table.replaceChildren();

  if (!headers.length) {
    const row = table.insertRow();
    const cell = row.insertCell();
    cell.className = "empty-state";
    cell.textContent = "This worksheet appears to be empty.";
    return;
  }

  const thead = table.createTHead();
  const headerRow = thead.insertRow();
  headers.forEach(header => {
    const th = document.createElement("th");
    th.textContent = header || "(blank header)";
    headerRow.appendChild(th);
  });
  const tbody = table.createTBody();
  records.slice(0, 10).forEach(record => {
    const tr = tbody.insertRow();
    headers.forEach((_, index) => {
      const td = tr.insertCell();
      td.textContent = String(record[index] ?? "");
    });
  });
  if (!records.length) {
    const row = tbody.insertRow();
    const cell = row.insertCell();
    cell.colSpan = headers.length;
    cell.className = "empty-state";
    cell.textContent = "No data rows found beneath the header row.";
  }
}

function chooseSheet(importKey, requestedSheet) {
  const workbook = importedWorkbooks[importKey];
  const definition = importDefinitions[importKey];
  if (!workbook) return;
  const preferred = definition.preferredSheet;
  if (requestedSheet && workbook.sheets[requestedSheet]) return requestedSheet;
  if (preferred && workbook.sheets[preferred]) return preferred;

  // Prefer a worksheet whose first row contains the expected headers.
  const matching = workbook.sheetNames.find(name => inspectSheet(workbook.sheets[name], definition.required).missing.length === 0);
  return matching || workbook.sheetNames[0];
}

async function loadImportFile(importKey, file) {
  if (!file) return;
  const card = document.querySelector(`[data-import="${importKey}"]`);
  const extension = file.name.split(".").pop().toLowerCase();
  if (!["xlsx", "xls", "csv"].includes(extension)) {
    setImportMessage(card, "Unsupported file type. Choose .xlsx, .xls, or .csv.", true);
    return;
  }
  if (typeof XLSX === "undefined") {
    setImportMessage(card, "Spreadsheet reader unavailable. Check your connection and refresh.", true);
    return;
  }

  try {
    setImportMessage(card, "Reading workbook…");
    const buffer = await file.arrayBuffer();
    const parsed = XLSX.read(buffer, { type: "array", cellDates: true });
    const sheets = {};
    parsed.SheetNames.forEach(name => {
      sheets[name] = XLSX.utils.sheet_to_json(parsed.Sheets[name], {
        header: 1,
        defval: "",
        raw: false
      });
    });
    const workbook = { fileName: file.name, sheetNames: parsed.SheetNames, sheets };
    importedWorkbooks[importKey] = workbook;

    const selector = card.querySelector(".import-sheet-select");
    selector.replaceChildren();
    parsed.SheetNames.forEach(name => {
      const option = document.createElement("option");
      option.value = name;
      option.textContent = name;
      selector.appendChild(option);
    });
    selector.disabled = parsed.SheetNames.length === 0;

    const selectedSheet = chooseSheet(importKey);
    if (selectedSheet) selector.value = selectedSheet;
    const { missing, records } = inspectSheet(sheets[selectedSheet] || [], importDefinitions[importKey].required);
    const fileName = card.querySelector(".import-filename");
    fileName.textContent = file.name;
    card.querySelector(".import-records").textContent = `${records.length.toLocaleString()} records`;

    if (missing.length) {
      setImportMessage(card, `${parsed.SheetNames.length} worksheet(s) found · Check required columns`, true);
      fileName.textContent = `Missing expected columns: ${missing.join(", ")}`;
    } else {
      setImportMessage(card, `Workbook read · ${parsed.SheetNames.length} worksheet(s) · Headers recognized`);
    }
    activePreview = { importKey, sheetName: selectedSheet };
    if (selectedSheet) renderPreview(importKey, selectedSheet);
    updateDashboard();
  } catch (error) {
    console.error(error);
    setImportMessage(card, "Could not read this file. Check that it is a valid workbook.", true);
  }
}

document.querySelectorAll("[data-import]").forEach(card => {
  const importKey = card.dataset.import;
  const input = card.querySelector(".import-file-input");
  const dropZone = card.querySelector(".import-drop-zone");
  const selector = card.querySelector(".import-sheet-select");

  input.addEventListener("change", event => loadImportFile(importKey, event.target.files[0]));
  selector.addEventListener("change", () => {
    const workbook = importedWorkbooks[importKey];
    if (!workbook) return;
    const { missing, records } = inspectSheet(workbook.sheets[selector.value] || [], importDefinitions[importKey].required);
    card.querySelector(".import-records").textContent = `${records.length.toLocaleString()} records`;
    if (missing.length) {
      setImportMessage(card, "Worksheet selected · Check required columns", true);
    } else {
      setImportMessage(card, "Worksheet selected · Headers recognized");
    }
    activePreview = { importKey, sheetName: selector.value };
    renderPreview(importKey, selector.value);
  });

  ["dragenter", "dragover"].forEach(eventName => dropZone.addEventListener(eventName, event => {
    event.preventDefault();
    dropZone.classList.add("dragover");
  }));
  ["dragleave", "drop"].forEach(eventName => dropZone.addEventListener(eventName, event => {
    event.preventDefault();
    dropZone.classList.remove("dragover");
  }));
  dropZone.addEventListener("drop", event => {
    event.preventDefault();
    loadImportFile(importKey, event.dataTransfer.files[0]);
  });
});

updateDashboard();
