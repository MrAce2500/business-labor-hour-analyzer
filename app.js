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
const STAFF_DEPARTMENTS = ["Inventory / Stock", "Packing", "Picking", "Receiving", "Returns"];
const STAFF_STORAGE_KEY = "labor-intelligence-staff-v1";
let staffSettings = { general: Object.fromEntries(STAFF_DEPARTMENTS.map(name => [name, 0])), daily: {}, productiveHours: 7.2 };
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
    loadStaffSettings();
    renderStaffPage();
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
  const target = knownPages.includes(pageName) ? pageName : "dashboard";
  pages.forEach(page => {
    const active = page.dataset.page === target;
    page.hidden = !active;
    page.classList.toggle("active-page", active);
  });
  links.forEach(link => link.classList.toggle("active", link.dataset.pageLink === target));
  document.getElementById("page-title").textContent = ({imports:"Imports",general:"General",staff:"Staff"})[target] || "Dashboard";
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
loadStaffSettings();
renderStaffPage();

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
      startDate: dateKey(valueFrom(order, "Start Date")),
      clientId: String(client || "").trim(),
      units,
      slaDeadline: dateKey(valueFrom(order, slaField)),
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
      const returnUnits = numberValue(valueFrom(row, "Total Units"));
      // Returns work has two labor activities: Returns processing and Putaway Returns.
      addWork(channel, client, returnUnits, row, "");
      addWork("Putaway Returns", client, returnUnits, row, "");
      return;
    }
    if (channel === "Receiving") {
      const receivingUnits = numberValue(valueFrom(row, "Total Units"));
      // Receiving orders also create a separate Putaway Receiving workload.
      addWork("Receiving", client, receivingUnits, row, "");
      addWork("Putaway Receiving", client, receivingUnits, row, "");
      return;
    }

    unsupportedChannelUnits += picked + packed + numberValue(valueFrom(row, "Total Units"));
  });

  // Dashboard categories. All Putaway activities roll into Inventory / Stock.
  // Cycle Count is excluded because it is not order-driven.
  const dashboardDepartment = activity => {
    const name = String(activity || "").trim().toLowerCase();
    if (name.startsWith("putaway")) return "Inventory / Stock";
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

function renderDepartmentSummaryTable(tableSelector, calculation) {
  const body = document.querySelector(`${tableSelector} tbody`);
  if (!body) return;
  body.replaceChildren();
  const byDepartment = new Map(calculation.items.map(item => [item.department, item]));
  const rows = [
    { name: "Inventory / Stock" },
    { name: "Packing" },
    { name: "Picking" },
    { name: "Receiving" },
    { name: "Returns" }
  ];
  rows.forEach(definition => {
    const item = byDepartment.get(definition.name);
    const row = body.insertRow();
    const status = item
      ? (item.unmatchedUnits > 0 ? "Partially matched" : "Calculated")
      : "No volume for selected date";
    const values = item
      ? [definition.name,
         item.units.toLocaleString(undefined,{maximumFractionDigits:2}),
         item.hours>0?(item.matchedUnits/item.hours).toLocaleString(undefined,{maximumFractionDigits:1}):"—",
         item.hours.toLocaleString(undefined,{minimumFractionDigits:2,maximumFractionDigits:2}),
         item.unmatchedUnits.toLocaleString(undefined,{maximumFractionDigits:2}),
         status]
      : [definition.name, "0", "—", "0.00", "0", status];
    values.forEach((value,index) => {
      const cell=row.insertCell();
      cell.textContent=value;
      if(index===5 && !item) cell.className="department-status-muted";
    });
    if(item?.unmatchedUnits>0) row.classList.add("has-unmatched");
    if(!item) row.classList.add("department-not-calculated");
  });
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
    ? `Actual calculation reads all ${calculation.salesCount.toLocaleString()} unique Sales Orders and ${calculation.uphCount.toLocaleString()} unique client/department UPH entries across their worksheets. Retail, Web, and Wholesale use Picked/Packed Units with separate SLA Pick/SLA Pack deadlines. Returns and Receiving use Total Units with their own UPH departments. All Putaway activities belong to Inventory / Stock; Cycle Count is excluded because it is not order-driven. Shipping and VAS are not calculated. ${calculation.unsupportedChannelUnits.toLocaleString()} units remain outside the mapped labor calculations.`
    : "No supported order volume was found. Check the Sales Orders Channel values and UPH department names. Putaway volume must be mapped before Inventory / Stock can be calculated.";

  renderDepartmentSummaryTable("#actual-labor-table", calculation);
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
    `${calculation.salesCount.toLocaleString()} orders have a Start Date of ${dateLabel}. This is the raw start-date workload; the recommendation section below separately schedules Pick/Pack against their SLA deadlines. ${calculation.unsupportedChannelUnits.toLocaleString()} units remain outside mapped labor calculations.`;
  renderDepartmentSummaryTable("#daily-labor-table", calculation);
  renderDailySchedule(selectedDate);
}


// Staff settings are stored locally in this browser, separate from imported workbooks.
function loadStaffSettings() {
  try {
    const saved = JSON.parse(localStorage.getItem(STAFF_STORAGE_KEY) || "null");
    if (saved && typeof saved === "object") {
      staffSettings = {
        general: { ...staffSettings.general, ...(saved.general || {}) },
        daily: saved.daily || {},
        productiveHours: Number(saved.productiveHours) > 0 ? Number(saved.productiveHours) : 7.2
      };
    }
  } catch (error) { console.warn("Staff settings could not be restored:", error); }
}
function saveStaffSettings() {
  localStorage.setItem(STAFF_STORAGE_KEY, JSON.stringify(staffSettings));
}
function staffDepartmentCategory(value) {
  const name = String(value ?? "").trim().toLowerCase().replace(/[_-]+/g, " ").replace(/\s+/g, " ");
  if (!name || /^(total|grand total|overall)$/.test(name)) return null;
  if (name === "inventory / stock" || name === "inventory" || name === "stock" || name.startsWith("putaway")) return "Inventory / Stock";
  if (name === "packing" || name.startsWith("packing ")) return "Packing";
  if (name === "picking" || (name.startsWith("picking ") && !name.includes("wave"))) return "Picking";
  if (name === "receiving") return "Receiving";
  if (name === "returns" || name.startsWith("returns ")) return "Returns";
  return null;
}
function importStaffFromShiftWorkbook() {
  const workbook = importedWorkbooks.shiftSchedule;
  const status = document.getElementById("staff-import-status");
  if (!workbook) {
    if (status) status.textContent = "Import the Shift Schedule workbook on the Imports page first.";
    return;
  }
  const preferredNames = ["Staffing List", "Shift Summary"];
  const orderedSheets = [...preferredNames.filter(name => workbook.sheets[name]), ...workbook.sheetNames.filter(name => !preferredNames.includes(name))];
  const headcountNames = ["Headcount", "Staff on Hand", "Staff", "Employees", "Employee Count", "Staff Count", "Total Headcount", "Total Staff"];
  let selected = null;
  for (const sheetName of orderedSheets) {
    const rows = rowsAsObjects(workbook.sheets[sheetName] || []);
    if (!rows.length) continue;
    const first = rows[0];
    const hasDepartment = ["Department", "Department Name", "Work Area"].some(name => Object.prototype.hasOwnProperty.call(first, normalizeHeader(name)));
    const hasHeadcount = headcountNames.some(name => Object.prototype.hasOwnProperty.call(first, normalizeHeader(name)));
    if (hasDepartment && hasHeadcount) { selected = {sheetName,rows}; break; }
  }
  if (!selected) {
    if (status) status.textContent = "Could not find a staffing sheet with Department and Headcount columns. Check the workbook preview.";
    return;
  }
  const totals = Object.fromEntries(STAFF_DEPARTMENTS.map(name => [name, 0]));
  const matched = new Set();
  selected.rows.forEach(row => {
    const department = staffDepartmentCategory(valueFrom(row, "Department", "Department Name", "Work Area"));
    const countValue = valueFrom(row, ...headcountNames);
    if (!department || String(countValue).trim() === "") return;
    const count = numberValue(countValue);
    if (count < 0) return;
    totals[department] += count;
    matched.add(department);
  });
  if (!matched.size) {
    if (status) status.textContent = "A staffing sheet was found, but none of its department names matched the five planning departments.";
    return;
  }
  matched.forEach(department => { staffSettings.general[department] = totals[department]; });
  staffSettings.staffImport = {fileName: workbook.fileName, sheetName: selected.sheetName, importedAt: new Date().toISOString(), departments: [...matched]};
  saveStaffSettings();
  renderStaffPage();
  updateDailyDashboard();
  if (status) status.textContent = `Imported ${matched.size} departments from ${workbook.fileName} · ${selected.sheetName}. Daily overrides were preserved.`;
}
function currentStaff(date, department) {
  const override = staffSettings.daily?.[date]?.[department];
  return override !== undefined && override !== "" ? Math.max(0, numberValue(override)) : Math.max(0, numberValue(staffSettings.general[department]));
}
function renderStaffPage() {
  const importStatus = document.getElementById("staff-import-status");
  const importButton = document.getElementById("import-staff-button");
  if (importButton) importButton.disabled = !importedWorkbooks.shiftSchedule;
  if (importStatus && !staffSettings.staffImport) importStatus.textContent = importedWorkbooks.shiftSchedule ? "Shift Schedule workbook loaded. Import department headcount below." : "No Shift Schedule workbook loaded yet. Import it on the Imports page first.";
  const generalBody = document.getElementById("general-staff-rows");
  const dailyBody = document.getElementById("daily-staff-rows");
  if (!generalBody || !dailyBody) return;
  generalBody.replaceChildren();
  STAFF_DEPARTMENTS.forEach(department => {
    const row = generalBody.insertRow();
    row.insertCell().textContent = department;
    const cell = row.insertCell();
    const input = document.createElement("input");
    input.type = "number"; input.min = "0"; input.step = "1"; input.value = staffSettings.general[department] ?? 0;
    input.className = "staff-number-input";
    input.setAttribute("aria-label", department + " general staff");
    input.addEventListener("change", () => {
      staffSettings.general[department] = Math.max(0, numberValue(input.value));
      saveStaffSettings(); renderStaffPage(); updateDailyDashboard();
    });
    cell.appendChild(input);
  });
  const dateInput = document.getElementById("staff-work-date");
  if (dateInput && !dateInput.value) dateInput.value = dailyDateInput?.value || new Date().toISOString().slice(0,10);
  const date = dateInput?.value || "";
  dailyBody.replaceChildren();
  STAFF_DEPARTMENTS.forEach(department => {
    const row = dailyBody.insertRow();
    row.insertCell().textContent = department;
    const cell = row.insertCell();
    const input = document.createElement("input");
    input.type = "number"; input.min = "0"; input.step = "1"; input.placeholder = "Use baseline";
    input.value = staffSettings.daily?.[date]?.[department] ?? "";
    input.className = "staff-number-input";
    input.setAttribute("aria-label", department + " staff on " + date);
    input.addEventListener("change", () => {
      staffSettings.daily[date] ||= {};
      if (input.value === "") delete staffSettings.daily[date][department];
      else staffSettings.daily[date][department] = Math.max(0, numberValue(input.value));
      if (Object.keys(staffSettings.daily[date]).length === 0) delete staffSettings.daily[date];
      saveStaffSettings(); renderStaffPage(); updateDailyDashboard();
    });
    cell.appendChild(input);
    row.insertCell().textContent = String(staffSettings.general[department] ?? 0);
  });
  const hoursInput = document.getElementById("productive-hours");
  if (hoursInput) {
    hoursInput.value = staffSettings.productiveHours;
    hoursInput.onchange = () => {
      staffSettings.productiveHours = Math.max(0, Math.min(24, numberValue(hoursInput.value)));
      saveStaffSettings(); updateDailyDashboard();
    };
  }
}
document.getElementById("import-staff-button")?.addEventListener("click", importStaffFromShiftWorkbook);
document.getElementById("staff-work-date")?.addEventListener("change", renderStaffPage);
document.getElementById("analysis-date")?.addEventListener("change", () => {
  const staffDate = document.getElementById("staff-work-date");
  if (staffDate) staffDate.value = dailyDateInput.value;
  renderStaffPage();
});

function schedulePickPackWork() {
  const raw = calculateActualLabor();
  if (!raw.ready) return { ready:false, allocations:new Map(), unscheduled:0, reasons:["Import Sales Orders and UPH Values."] };
  const salesRows = allWorkbookRowsAsObjects("salesOrders");
  const uphRows = allWorkbookRowsAsObjects("uphValues");
  const rates = new Map();
  uphRows.forEach(row => {
    const client = String(valueFrom(row,"Client ID")).trim().toLowerCase();
    const dept = String(valueFrom(row,"Department")).trim().toLowerCase();
    const rate = numberValue(valueFrom(row,"UPH Goal"));
    if (client && dept && rate > 0 && !rates.has(client+"|"+dept)) rates.set(client+"|"+dept,rate);
  });
  const tasks = [];
  const reasons = [];
  salesRows.forEach(row => {
    const channel = channelCategory(valueFrom(row,"Channel"));
    if (!["Retail","Web","Wholesale","Wholesale+VAS"].includes(channel)) return;
    const client = String(valueFrom(row,"Client ID")).trim();
    const channelName = channel === "Wholesale+VAS" ? "Wholesale" : channel;
    [["Picking "+channelName,numberValue(valueFrom(row,"Picked Units")),"SLA Pick"],["Packing "+channelName,numberValue(valueFrom(row,"Packed Units")),"SLA Pack"]].forEach(([activity,units,sla]) => {
      if (units <= 0) return;
      const category = activity.startsWith("Picking") ? "Picking" : "Packing";
      const rate = rates.get(client.toLowerCase()+"|"+activity.toLowerCase());
      const start = dateKey(valueFrom(row,"Start Date"));
      const deadline = dateKey(valueFrom(row,sla));
      if (!rate) { reasons.push(category+" has missing UPH for client "+client); return; }
      if (!start || !deadline) { reasons.push(category+" has a missing Start Date or "+sla+" deadline"); return; }
      if (deadline < start) { reasons.push(category+" has a deadline before its Start Date"); return; }
      tasks.push({category,units,hours:units/rate,start,deadline,orderId:String(valueFrom(row,"Order ID")).trim()});
    });
  });
  tasks.sort((a,b)=>a.deadline.localeCompare(b.deadline) || a.start.localeCompare(b.start));
  const allocations = new Map();
  let unscheduled = 0;
  tasks.forEach(task => {
    let remaining = task.hours;
    const end = new Date(task.deadline+"T12:00:00");
    const start = new Date(task.start+"T12:00:00");
    for (let day = new Date(end); day >= start && remaining > 0.000001; day.setDate(day.getDate()-1)) {
      const date = day.toISOString().slice(0,10);
      const staff = currentStaff(date,task.category);
      const capacity = staff * staffSettings.productiveHours;
      const key = date+"|"+task.category;
      const existing = allocations.get(key) || {hours:0,units:0,orders:new Set(),capacity};
      const available = Math.max(0,capacity-existing.hours);
      const assigned = Math.min(remaining,available);
      if (assigned > 0) {
        existing.hours += assigned;
        existing.units += task.units * assigned/task.hours;
        existing.orders.add(task.orderId);
        existing.capacity = capacity;
        allocations.set(key,existing);
        remaining -= assigned;
      }
    }
    if (remaining > 0.000001) unscheduled += remaining;
  });
  return {ready:true,allocations,unscheduled,reasons:[...new Set(reasons)],taskCount:tasks.length};
}
function renderDailySchedule(date) {
  const body = document.querySelector("#schedule-table tbody");
  const summary = document.getElementById("schedule-summary");
  const note = document.getElementById("schedule-note");
  if (!body || !summary || !note) return;
  body.replaceChildren(); summary.replaceChildren();
  const plan = schedulePickPackWork();
  if (!plan.ready) { note.textContent = plan.reasons.join(" "); return; }
  ["Picking","Packing"].forEach(department => {
    const allocation = plan.allocations.get(date+"|"+department) || {hours:0,units:0,orders:new Set(),capacity:currentStaff(date,department)*staffSettings.productiveHours};
    const remaining = Math.max(0,allocation.capacity-allocation.hours);
    const status = allocation.hours > allocation.capacity + 0.0001 ? "Over capacity" : allocation.hours > 0 ? "Scheduled" : allocation.capacity > 0 ? "Capacity available" : "No staff entered";
    const row = body.insertRow();
    [department,allocation.hours.toFixed(2),allocation.capacity.toFixed(2),remaining.toFixed(2),status].forEach(value => row.insertCell().textContent=value);
  });
  const scheduled = ["Picking","Packing"].reduce((sum,dept)=>sum+(plan.allocations.get(date+"|"+dept)?.hours || 0),0);
  const totalCapacity = ["Picking","Packing"].reduce((sum,dept)=>sum+currentStaff(date,dept)*staffSettings.productiveHours,0);
  const cards = [["RECOMMENDED PICK/PACK HOURS",scheduled.toFixed(2)],["PICK/PACK CAPACITY",totalCapacity.toFixed(2)],["HOURS WITHOUT CAPACITY",plan.unscheduled.toFixed(2)]];
  cards.forEach(([label,value])=>{const card=document.createElement("div");card.className="schedule-stat";const small=document.createElement("small");small.textContent=label;const strong=document.createElement("strong");strong.textContent=value;card.append(small,strong);summary.append(card);});
  note.textContent = "Pick/Pack work is allocated backward from each SLA deadline, no earlier than Start Date, using remaining daily staff capacity. Orders may be split across days in this workload estimate. Receiving, Returns, and Putaway are shown in the raw Start Date analysis above but are not yet allocated across days because their deadline rule has not been defined. " + (plan.reasons.length ? "Items needing review: "+plan.reasons.slice(0,5).join("; ")+". " : "") + "Unscheduled hours are workload that could not fit before its deadline.";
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
  if (importKey === "shiftSchedule") renderStaffPage();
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
      if (importKey === "shiftSchedule") renderStaffPage();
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
