// Local-first workbook imports. IndexedDB keeps source files between visits.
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

const DB_NAME = "labor-intelligence-imports";
const DB_VERSION = 1;
const STORE_NAME = "workbooks";

async function restoreSavedImports() {
  try {
    const saved = await readSavedWorkbooks();
    for (const [importKey, entry] of Object.entries(saved)) {
      if (!importDefinitions[importKey] || !entry?.buffer) continue;
      const parsed = XLSX.read(entry.buffer, { type: "array", cellDates: true });
      const sheets = {};
      parsed.SheetNames.forEach(name => {
        sheets[name] = XLSX.utils.sheet_to_json(parsed.Sheets[name], {
          header: 1,
          defval: "",
          raw: false
        });
      });
      const workbook = { fileName: entry.fileName || "Saved workbook", sheetNames: parsed.SheetNames, sheets, recordCount: 0 };
      importedWorkbooks[importKey] = workbook;
      const selectedSheet = chooseSheet(importKey);
      workbook.recordCount = selectedSheet
        ? inspectSheet(sheets[selectedSheet], importDefinitions[importKey].required).records.length
        : 0;
      renderImportCard(importKey, workbook, selectedSheet);
    }
    updateDashboard();
  } catch (error) {
    console.error("Could not restore saved imports:", error);
    const firstCard = document.querySelector('[data-import="salesOrders"]');
    if (firstCard) setImportMessage(firstCard, "Could not restore saved workbooks in this browser.", true);
  }
}

function openImportDB() {
  return new Promise((resolve, reject) => {
    if (!("indexedDB" in window)) return reject(new Error("This browser does not support local workbook storage."));
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains(STORE_NAME)) request.result.createObjectStore(STORE_NAME);
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error("Could not open local workbook storage."));
    request.onblocked = () => reject(new Error("Workbook storage is busy in another tab. Close other copies and retry."));
  });
}

async function saveWorkbook(importKey, fileName, buffer) {
  const db = await openImportDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readwrite");
    tx.objectStore(STORE_NAME).put({ fileName, buffer, savedAt: Date.now() }, importKey);
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error || new Error("Could not save workbook.")); };
    tx.onabort = () => { db.close(); reject(tx.error || new Error("Workbook save was cancelled.")); };
  });
}

async function deleteSavedWorkbook(importKey) {
  const db = await openImportDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readwrite");
    tx.objectStore(STORE_NAME).delete(importKey);
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error || new Error("Could not remove workbook.")); };
    tx.onabort = () => { db.close(); reject(tx.error || new Error("Workbook removal was cancelled.")); };
  });
}

async function readSavedWorkbooks() {
  const db = await openImportDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readonly");
    const values = {};
    const request = tx.objectStore(STORE_NAME).openCursor();
    request.onsuccess = () => {
      const cursor = request.result;
      if (cursor) {
        values[cursor.key] = cursor.value;
        cursor.continue();
      }
    };
    request.onerror = () => reject(request.error || new Error("Could not read saved workbooks."));
    tx.oncomplete = () => { db.close(); resolve(values); };
    tx.onerror = () => { db.close(); reject(tx.error || new Error("Could not read saved workbooks.")); };
    tx.onabort = () => { db.close(); reject(tx.error || new Error("Workbook restore was cancelled.")); };
  });
}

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
  const count = document.getElementById("import-count");
  const status = document.getElementById("file-status");
  const records = document.getElementById("record-count");
  if (count) count.textContent = `${loaded} of 5`;
  if (status) status.textContent = loaded === 5 ? "All sources loaded" : loaded ? "Sources in progress" : "No files loaded";
  if (records) records.textContent = loaded ? totalRecords.toLocaleString() : "—";

  const readiness = document.getElementById("readiness-total");
  if (readiness) readiness.textContent = `${loaded} / 5`;
  const list = document.getElementById("source-status-list");
  if (list) {
    list.replaceChildren();
    Object.entries(importDefinitions).forEach(([key, definition], index) => {
      const workbook = importedWorkbooks[key];
      const row = document.createElement("div");
      row.className = "source-status-row";
      const number = document.createElement("span");
      number.className = "source-status-icon";
      number.textContent = String(index + 1).padStart(2, "0");
      const name = document.createElement("span");
      name.className = "source-status-name";
      const strong = document.createElement("strong");
      strong.textContent = definition.title;
      const small = document.createElement("small");
      small.textContent = workbook ? `${workbook.recordCount.toLocaleString()} records · ${workbook.fileName}` : "Awaiting workbook";
      name.append(strong, small);
      const state = document.createElement("em");
      state.textContent = workbook ? "Loaded" : "Not loaded";
      if (workbook) state.className = "is-loaded";
      row.append(number, name, state);
      list.appendChild(row);
    });
  }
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
  document.getElementById("import-preview-caption").textContent = `Full worksheet preview · ${workbook.fileName}. Scroll to view all ${records.length.toLocaleString()} rows.`;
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
  records.forEach(record => {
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


function renderImportCard(importKey, workbook, selectedSheet) {
  const card = document.querySelector(`[data-import="${importKey}"]`);
  const selector = card.querySelector(".import-sheet-select");
  const removeButton = card.querySelector(".remove-import");
  card.classList.add("has-import");
  const dropHeading = card.querySelector(".import-drop-zone strong");
  if (dropHeading) dropHeading.textContent = "Workbook loaded · click to replace";
  const { missing, records } = inspectSheet(workbook.sheets[selectedSheet] || [], importDefinitions[importKey].required);
  selector.replaceChildren(...workbook.sheetNames.map(name => new Option(name, name)));
  selector.value = selectedSheet || "";
  selector.disabled = workbook.sheetNames.length === 0;
  card.querySelector(".import-filename").textContent = workbook.fileName;
  card.querySelector(".import-records").textContent = `${records.length.toLocaleString()} records`;
  setImportMessage(card, missing.length
    ? `Workbook loaded · Missing columns: ${missing.join(", ")}`
    : "Workbook loaded · Required headers recognized", missing.length > 0);
  if (removeButton) removeButton.hidden = false;
  activePreview = { importKey, sheetName: selectedSheet };
  if (selectedSheet) renderPreview(importKey, selectedSheet);
  updateDashboard();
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
    await saveWorkbook(importKey, file.name, buffer);
    const parsed = XLSX.read(buffer, { type: "array", cellDates: true });
    const sheets = {};
    parsed.SheetNames.forEach(name => {
      sheets[name] = XLSX.utils.sheet_to_json(parsed.Sheets[name], {
        header: 1,
        defval: "",
        raw: false
      });
    });
    const workbook = { fileName: file.name, sheetNames: parsed.SheetNames, sheets, recordCount: 0 };
    importedWorkbooks[importKey] = workbook;

    const selectedSheet = chooseSheet(importKey);
    workbook.recordCount = selectedSheet ? inspectSheet(sheets[selectedSheet], importDefinitions[importKey].required).records.length : 0;
    renderImportCard(importKey, workbook, selectedSheet);
  } catch (error) {
    console.error(error);
    setImportMessage(card, "Could not save or read this file. Check browser storage space and file validity.", true);
  }
}

document.querySelectorAll("[data-import]").forEach(card => {
  const importKey = card.dataset.import;
  const input = card.querySelector(".import-file-input");
  const dropZone = card.querySelector(".import-drop-zone");
  const selector = card.querySelector(".import-sheet-select");
  const removeButton = document.createElement("button");
  removeButton.type = "button";
  removeButton.className = "remove-import";
  removeButton.textContent = "Remove";
  removeButton.hidden = true;
  removeButton.addEventListener("click", async () => {
    if (!confirm(`Remove the saved ${importDefinitions[importKey].title} workbook from this browser?`)) return;
    try {
      await deleteSavedWorkbook(importKey);
      delete importedWorkbooks[importKey];
      selector.replaceChildren(new Option("Awaiting workbook", ""));
      selector.disabled = true;
      card.querySelector(".import-records").textContent = "— records";
      card.querySelector(".import-filename").textContent = "No saved workbook";
      setImportMessage(card, "No file selected");
      card.classList.remove("has-import");
      const dropHeading = card.querySelector(".import-drop-zone strong");
      if (dropHeading) dropHeading.textContent = `Drop ${importDefinitions[importKey].title} workbook here`;
      removeButton.hidden = true;
      input.value = "";
      if (activePreview?.importKey === importKey) {
        activePreview = null;
        document.getElementById("import-preview-title").textContent = "No worksheet selected";
        document.getElementById("import-preview-caption").textContent = "Choose an imported worksheet to inspect a sample of the data.";
        document.getElementById("import-preview-count").textContent = "0 records";
        const table = document.getElementById("import-preview-table");
        table.replaceChildren();
        const row = table.insertRow();
        const cell = row.insertCell();
        cell.className = "empty-state";
        cell.textContent = "Your imported data preview will appear here.";
      }
      updateDashboard();
    } catch (error) {
      console.error(error);
      setImportMessage(card, "Could not remove saved workbook.", true);
    }
  });
  card.querySelector(".import-result-meta").appendChild(removeButton);

  input.addEventListener("change", event => loadImportFile(importKey, event.target.files[0]));
  selector.addEventListener("change", () => {
    const workbook = importedWorkbooks[importKey];
    if (!workbook) return;
    const { missing, records } = inspectSheet(workbook.sheets[selector.value] || [], importDefinitions[importKey].required);
    workbook.recordCount = records.length;
    card.querySelector(".import-records").textContent = `${records.length.toLocaleString()} records`;
    updateDashboard();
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
restoreSavedImports();
