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
 };

const importedWorkbooks = {};
let activePreview = null;

const DB_NAME = "labor-intelligence-imports";
const DB_VERSION = 1;
const STORE_NAME = "workbooks";

async function restoreSavedImports() {
  try {
    const saved = await readSavedWorkbooks();
    const restoreErrors = [];
    for (const [importKey, entry] of Object.entries(saved)) {
      if (!importDefinitions[importKey] || !entry?.buffer) continue;
      try {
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
      } catch (workbookError) {
        console.error(`Could not restore ${importKey}:`, workbookError);
        restoreErrors.push(`${importDefinitions[importKey].title}: ${workbookError.message || "read error"}`);
      }
    }
    // Retire the old SLA workbook only after the current imports have been restored.
    // A cleanup failure must never prevent the other workbooks from loading.
    if (saved.slaDeadlines) {
      try { await deleteSavedWorkbook("slaDeadlines"); }
      catch (cleanupError) { console.warn("Old SLA workbook cleanup skipped:", cleanupError); }
    }
    updateDashboard();
    if (restoreErrors.length) {
      const firstCard = document.querySelector('[data-import="salesOrders"]');
      if (firstCard) setImportMessage(firstCard, `Some saved workbooks could not be restored: ${restoreErrors.join("; ")}`, true);
    }
  } catch (error) {
    console.error("Could not restore saved imports:", error);
    const firstCard = document.querySelector('[data-import="salesOrders"]');
    if (firstCard) setImportMessage(firstCard, `Could not restore saved workbooks: ${error.message || "storage error"}`, true);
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
  document.getElementById("page-title").textContent = target === "imports" ? "Imports" : target === "general" ? "General" : "Dashboard";
  window.scrollTo({ top: 0, behavior: "smooth" });
}

const dailyDateInput = document.getElementById("analysis-date");
if (dailyDateInput && !dailyDateInput.value) {
  const now = new Date();
  dailyDateInput.value = `${now.getFullYear()}-${String(now.getMonth()+1).padStart(2,"0")}-${String(now.getDate()).padStart(2,"0")}`;
}
document.getElementById("analysis-date")?.addEventListener("change", updateDailyDashboard);

document.addEventListener("click", event => {
  const link = event.target.closest("[data-page-link]");
  if (!link) return;
  event.preventDefault();
  const pageName = link.dataset.pageLink;
  history.pushState(null, "", `#${pageName}`);
  showPage(pageName);
});
window.addEventListener("popstate", () => showPage(location.hash.slice(1) || "dashboard"));
window.addEventListener("hashchange", () => showPage(location.hash.slice(1) || "dashboard"));
showPage(location.hash.slice(1) || "dashboard");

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

function selectedRows(importKey) {
  const workbook = importedWorkbooks[importKey];
  if (!workbook) return [];
  const selector = document.querySelector(`[data-import="${importKey}"] .import-sheet-select`);
  const sheetName = selector?.value && workbook.sheets[selector.value]
    ? selector.value
    : chooseSheet(importKey);
  return sheetName ? workbook.sheets[sheetName] || [] : [];
}

function rowsAsObjects(rows) {
  if (!rows.length) return [];
  const headers = rows[0].map(value => String(value ?? "").trim());
  return rows.slice(1).filter(row => row.some(value => value !== null && value !== ""))
    .map(row => Object.fromEntries(headers.map((header, index) => [normalizeHeader(header), row[index] ?? ""])));
}

// Analysis reads every worksheet. The selector controls only the preview.
// Duplicate order IDs and duplicate client/department UPH entries are counted once.
function allWorkbookRowsAsObjects(importKey) {
  const workbook = importedWorkbooks[importKey];
  if (!workbook) return [];
  const combined = [];
  const seen = new Set();
  for (const sheetName of workbook.sheetNames) {
    const rows = rowsAsObjects(workbook.sheets[sheetName] || []);
    for (const row of rows) {
      // Department-specific UPH tabs often encode the department in the tab name.
      if (importKey === "uphValues" && !String(valueFrom(row, "Department")).trim()
          && !/^all departments( flat)?$/i.test(sheetName.trim())) {
        row.department = sheetName.trim();
      }
      const identity = importKey === "salesOrders"
        ? String(valueFrom(row, "Order ID")).trim()
        : importKey === "uphValues"
          ? `${String(valueFrom(row, "Client ID")).trim().toLowerCase()}|${String(valueFrom(row, "Department")).trim().toLowerCase()}`
          : "";
      if (identity && seen.has(identity)) continue;
      if (identity) seen.add(identity);
      combined.push(row);
    }
  }
  return combined;
}

function valueFrom(row, ...names) {
  for (const name of names) {
    const key = normalizeHeader(name);
    if (Object.prototype.hasOwnProperty.call(row, key)) return row[key];
  }
  return "";
}

function numberValue(value) {
  if (typeof value === "number") return Number.isFinite(value) ? value : 0;
  const cleaned = String(value ?? "").replace(/,/g, "").replace(/[^0-9.-]/g, "");
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : 0;
}

function channelCategory(value) {
  const channel = String(value ?? "").trim().toLowerCase()
    .replace(/[_-]+/g, " ").replace(/\s+/g, " ");
  if (["web", "e commerce", "ecommerce", "web order"].includes(channel)) return "Web";
  if (["retail", "retail order"].includes(channel)) return "Retail";
  if (["wholesale", "wholesale order"].includes(channel)) return "Wholesale";
  if (["wholesale+vas", "wholesale + vas", "wholesale vas"].includes(channel)) return "Wholesale+VAS";
  if (["returns web", "web returns", "return web"].includes(channel)) return "Returns Web";
  if (["returns wholesale", "wholesale returns", "return wholesale"].includes(channel)) return "Returns Wholesale";
  if (["receiving", "inbound receiving"].includes(channel)) return "Receiving";
  return null;
}

function dateKey(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return `${value.getFullYear()}-${String(value.getMonth()+1).padStart(2,"0")}-${String(value.getDate()).padStart(2,"0")}`;
  const text = String(value ?? "").trim();
  if (!text) return "";
  if (/^\d{5}(?:\.\d+)?$/.test(text)) {
    const serial = Number(text);
    if (serial > 20000 && serial < 80000) {
      const date = new Date(Date.UTC(1899, 11, 30) + Math.floor(serial) * 86400000);
      return `${date.getUTCFullYear()}-${String(date.getUTCMonth()+1).padStart(2,"0")}-${String(date.getUTCDate()).padStart(2,"0")}`;
    }
  }
  const iso = text.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (iso) return `${iso[1]}-${String(iso[2]).padStart(2,"0")}-${String(iso[3]).padStart(2,"0")}`;
  const us = text.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/);
  if (us) {
    let year = us[3];
    if (year.length === 2) year = Number(year) >= 70 ? `19${year}` : `20${year}`;
    return `${year}-${String(us[1]).padStart(2,"0")}-${String(us[2]).padStart(2,"0")}`;
  }
  const parsed = new Date(text);
  return Number.isNaN(parsed.getTime()) ? "" : `${parsed.getFullYear()}-${String(parsed.getMonth()+1).padStart(2,"0")}-${String(parsed.getDate()).padStart(2,"0")}`;
}

function calculateActualLabor(workDate = null) {
  const allSalesRows = allWorkbookRowsAsObjects("salesOrders");
  const uphRows = allWorkbookRowsAsObjects("uphValues");
  if (!allSalesRows.length || !uphRows.length) return { ready: false, reason: "Import Sales Orders and UPH Values to calculate actual labor." };
  const salesRows = workDate ? allSalesRows.filter(row => dateKey(valueFrom(row, "Start Date")) === workDate) : allSalesRows;

  const uphByClientDepartment = new Map();
  uphRows.forEach(row => {
    const client = String(valueFrom(row, "Client ID")).trim();
    const department = String(valueFrom(row, "Department")).trim();
    const uph = numberValue(valueFrom(row, "UPH Goal"));
    if (!client || !department || uph <= 0) return;
    const key = `${client.toLowerCase()}|${department.toLowerCase()}`;
    if (!uphByClientDepartment.has(key)) uphByClientDepartment.set(key, uph);
  });

  const departments = new Map();
  let activeOrders = 0;
  let unsupportedChannelUnits = 0;
  const addWork = (department, client, units, order, slaField) => {
    if (!units || units <= 0) return;
    if (!departments.has(department)) departments.set(department, {
      department, units: 0, matchedUnits: 0, unmatchedUnits: 0,
      hours: 0, clientsMissingRate: new Set(), orderWork: []
    });
    const item = departments.get(department);
    item.units += units;
    const rate = uphByClientDepartment.get(`${String(client).trim().toLowerCase()}|${department.toLowerCase()}`);
    item.orderWork.push({
      orderId: String(valueFrom(order, "Order ID")).trim(),
      clientId: String(client || "").trim(),
      units,
      slaDeadline: valueFrom(order, slaField) || null,
      uph: rate || null,
      laborHours: rate > 0 ? units / rate : null
    });
    if (rate && rate > 0) {
      item.matchedUnits += units;
      item.hours += units / rate;
    } else {
      item.unmatchedUnits += units;
      item.clientsMissingRate.add(String(client || "(blank)").trim());
    }
  };

  salesRows.forEach(row => {
    const client = String(valueFrom(row, "Client ID")).trim();
    const channel = channelCategory(valueFrom(row, "Channel"));
    const picked = numberValue(valueFrom(row, "Picked Units"));
    const packed = numberValue(valueFrom(row, "Packed Units"));
    if (picked > 0 || packed > 0) activeOrders += 1;
    if (channel === "Retail" || channel === "Web" || channel === "Wholesale" || channel === "Wholesale+VAS") {
      const pickPackChannel = channel === "Wholesale+VAS" ? "Wholesale" : channel;
      addWork(`Picking ${pickPackChannel}`, client, picked, row, "SLA Pick");
      addWork(`Packing ${pickPackChannel}`, client, packed, row, "SLA Pack");
      if (channel === "Wholesale+VAS") unsupportedChannelUnits += numberValue(valueFrom(row, "Total Units"));
      return;
    }

    // Returns and receiving use the order's total units and their own UPH standards.
    if (channel === "Returns Web" || channel === "Returns Wholesale") {
      addWork(channel, client, numberValue(valueFrom(row, "Total Units")), row, "");
      return;
    }
    if (channel === "Receiving") {
      addWork("Receiving", client, numberValue(valueFrom(row, "Total Units")), row, "");
      return;
    }

    unsupportedChannelUnits += picked + packed + numberValue(valueFrom(row, "Total Units"));
  });

  // Dashboard categories. Inventory / Stock is reserved for Putaway work only;
  // Cycle Count is intentionally excluded because it is not order-driven.
  const dashboardDepartment = activity => {
    const name = String(activity || "").trim().toLowerCase();
    if (name === "putaway receiving" || name === "putaway returns") return "Inventory / Stock";
    if (name.startsWith("packing ")) return "Packing";
    if (name.startsWith("picking ")) return "Picking";
    if (name === "receiving") return "Receiving";
    if (name === "returns web" || name === "returns wholesale") return "Returns";
    return null; // Shipping, VAS, Cycle Count, and unmapped work are not calculated.
  };
  const grouped = new Map();
  for (const activity of departments.values()) {
    const category = dashboardDepartment(activity.department);
    if (!category) continue;
    if (!grouped.has(category)) grouped.set(category, {
      department: category, units: 0, matchedUnits: 0, unmatchedUnits: 0,
      hours: 0, clientsMissingRate: new Set(), orderWork: []
    });
    const target = grouped.get(category);
    target.units += activity.units;
    target.matchedUnits += activity.matchedUnits;
    target.unmatchedUnits += activity.unmatchedUnits;
    target.hours += activity.hours;
    activity.clientsMissingRate.forEach(client => target.clientsMissingRate.add(client));
    target.orderWork.push(...activity.orderWork);
  }
  const items = [...grouped.values()].sort((a, b) => a.department.localeCompare(b.department));
  const totalHours = items.reduce((sum, item) => sum + item.hours, 0);
  const unmatchedUnits = items.reduce((sum, item) => sum + item.unmatchedUnits, 0);
  const totalUnits = items.reduce((sum, item) => sum + item.units, 0);
  return {
    ready: true, items, totalHours, unmatchedUnits, totalUnits, activeOrders, unsupportedChannelUnits,
    salesCount: salesRows.length,
    uphCount: uphRows.length,
    // Order-level records preserve separate Pick and Pack SLA timestamps alongside hours.
    orderLaborDetails: items.flatMap(item => item.orderWork.map(work => ({
      department: item.department,
      ...work
    })))
  };
}

function updateLaborAnalysis() {
  const empty = document.getElementById("analysis-empty");
  const results = document.getElementById("analysis-results");
  if (!empty || !results) return;
  const calculation = calculateActualLabor();
  if (!calculation.ready) {
    empty.hidden = false;
    results.hidden = true;
    empty.querySelector("p").textContent = calculation.reason;
    return;
  }

  empty.hidden = true;
  results.hidden = false;
  document.getElementById("actual-total-hours").textContent = calculation.totalHours.toLocaleString(undefined, { maximumFractionDigits: 2 });
  document.getElementById("actual-order-count").textContent = calculation.activeOrders.toLocaleString();
  document.getElementById("actual-unmatched-units").textContent = calculation.unmatchedUnits.toLocaleString(undefined, { maximumFractionDigits: 2 });

  const note = document.getElementById("analysis-calculation-note");
  note.textContent = calculation.items.length
    ? `Actual calculation reads all ${calculation.salesCount.toLocaleString()} unique Sales Orders and ${calculation.uphCount.toLocaleString()} unique client/department UPH entries across their worksheets. Retail, Web, and Wholesale use Picked/Packed Units with separate SLA Pick/SLA Pack deadlines. Returns and Receiving use Total Units with their own UPH departments. Inventory / Stock is reserved for Putaway Receiving and Putaway Returns only; Cycle Count is excluded because it is not order-driven. Shipping and VAS are not calculated. ${calculation.unsupportedChannelUnits.toLocaleString()} units remain outside the mapped labor calculations.`
    : "No supported order volume was found. Check the Sales Orders Channel values and UPH department names. Putaway volume must be mapped before Inventory / Stock can be calculated.";

  const body = document.querySelector("#actual-labor-table tbody");
  body.replaceChildren();
  if (!calculation.items.length) {
    const row = body.insertRow();
    const cell = row.insertCell();
    cell.colSpan = 5;
    cell.className = "empty-state";
    cell.textContent = "No supported actual volume found for the mapped order categories.";
    return;
  }

  calculation.items.forEach(item => {
    const row = body.insertRow();
    const values = [
      item.department,
      item.units.toLocaleString(undefined, { maximumFractionDigits: 2 }),
      item.hours > 0 ? (item.matchedUnits / item.hours).toLocaleString(undefined, { maximumFractionDigits: 1 }) : "—",
      item.hours.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
      item.unmatchedUnits.toLocaleString(undefined, { maximumFractionDigits: 2 })
    ];
    values.forEach(value => {
      const cell = row.insertCell();
      cell.textContent = value;
    });
    if (item.unmatchedUnits > 0) row.classList.add("has-unmatched");
  });
}

function updateDailyDashboard() {
  const dateInput = document.getElementById("analysis-date");
  const empty = document.getElementById("daily-analysis-empty");
  const results = document.getElementById("daily-analysis-results");
  if (!dateInput || !empty || !results) return;
  const selectedDate = dateInput.value;
  const dateLabel = selectedDate ? new Date(`${selectedDate}T12:00:00`).toLocaleDateString(undefined, { weekday:"long", year:"numeric", month:"long", day:"numeric" }) : "No date selected";
  document.getElementById("daily-analysis-subtitle").textContent = `Work date: ${dateLabel} · Filtered by Sales Orders Start Date.`;
  const calculation = selectedDate ? calculateActualLabor(selectedDate) : { ready:false, reason:"Choose a work date to evaluate." };
  if (!calculation.ready) {
    empty.hidden = false;
    results.hidden = true;
    empty.querySelector("p").textContent = calculation.reason;
    empty.querySelector("strong").textContent = selectedDate ? "No matching daily data" : "Choose a work date";
    return;
  }
  empty.hidden = true;
  results.hidden = false;
  document.getElementById("daily-total-hours").textContent = calculation.totalHours.toLocaleString(undefined,{maximumFractionDigits:2});
  document.getElementById("daily-order-count").textContent = calculation.activeOrders.toLocaleString();
  document.getElementById("daily-unmatched-units").textContent = calculation.unmatchedUnits.toLocaleString(undefined,{maximumFractionDigits:2});
  document.getElementById("daily-calculation-note").textContent =
    `${calculation.salesCount.toLocaleString()} orders have a Start Date of ${dateLabel}. Pick and Pack use their separate unit volumes, client UPH rates, and SLA fields. ${calculation.unsupportedChannelUnits.toLocaleString()} units remain outside mapped labor calculations.`;
  const body = document.querySelector("#daily-labor-table tbody");
  body.replaceChildren();
  if (!calculation.items.length) {
    const row = body.insertRow(); const cell = row.insertCell();
    cell.colSpan=5; cell.className="empty-state";
    cell.textContent="No supported labor volume found for this date.";
    return;
  }
  calculation.items.forEach(item => {
    const row=body.insertRow();
    [item.department,
     item.units.toLocaleString(undefined,{maximumFractionDigits:2}),
     item.hours>0?(item.matchedUnits/item.hours).toLocaleString(undefined,{maximumFractionDigits:1}):"—",
     item.hours.toLocaleString(undefined,{minimumFractionDigits:2,maximumFractionDigits:2}),
     item.unmatchedUnits.toLocaleString(undefined,{maximumFractionDigits:2})
    ].forEach(value=>{const cell=row.insertCell();cell.textContent=value;});
    if(item.unmatchedUnits>0) row.classList.add("has-unmatched");
  });
}

function updateDashboard() {
  const loaded = Object.keys(importedWorkbooks).length;
  const totalRecords = Object.values(importedWorkbooks).reduce((sum, item) => sum + item.recordCount, 0);
  const count = document.getElementById("import-count");
  const status = document.getElementById("file-status");
  const records = document.getElementById("record-count");
  if (count) count.textContent = `${loaded} of 4`;
  if (status) status.textContent = loaded === 4 ? "All sources loaded" : loaded ? "Sources in progress" : "No files loaded";
  if (records) records.textContent = loaded ? totalRecords.toLocaleString() : "—";

  const readiness = document.getElementById("readiness-total");
  if (readiness) readiness.textContent = `${loaded} / 4`;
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
  updateLaborAnalysis();
  updateDailyDashboard();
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
