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
const workbookRowsCache = new WeakMap();
const laborCalculationCache = new Map();
let schedulePlanCache = null;
function invalidateAnalysisCaches() {
  laborCalculationCache.clear();
  schedulePlanCache = null;
}
const STAFF_DEPARTMENTS = ["Inventory / Stock", "Picking", "Packing", "Receiving", "Returns"];
const STAFF_STORAGE_KEY = "labor-intelligence-staff-v1";
const SLA_STORAGE_KEY = "labor-intelligence-sla-v1";
const DEFAULT_SLA_SETTINGS = [
  { department:"Ecom", type:"cutoff", before:0, after:1, cutoff:"2:00 PM" },
  { department:"Web", type:"cutoff", before:0, after:1, cutoff:"2:00 PM" },
  { department:"Dropship", type:"fixed", days:1 },
  { department:"Returns", type:"fixed", days:2 },
  { department:"Receiving", type:"fixed", days:2 },
  { department:"Wholesale", type:"fixed", days:2 },
  { department:"Wholesale+VAS", type:"fixed", days:3 },
  { department:"VAS", type:"fixed", days:1 }
];
let slaSettings = DEFAULT_SLA_SETTINGS.map(item => ({...item}));
let staffSettings = { general: Object.fromEntries(STAFF_DEPARTMENTS.map(name => [name, { experienced: 0, new: 0 }])), daily: {}, productiveHours: 7.2, shiftHours: 8, newEmployeeProductivity: 50 };
let activePreview = null;
let dataPageNeedsRender = true;

const DB_NAME = "labor-intelligence-imports";
const DB_VERSION = 1;
const STORE_NAME = "workbooks";

// The displayed text of a date cell often omits the time, which the SLA cutoff
// needs, so add it back to any date that has one.
function readWorkbook(buffer) {
  const workbook = XLSX.read(buffer, { type: "array", cellNF: true });
  Object.values(workbook.Sheets).forEach(sheet => {
    Object.entries(sheet).forEach(([address, cell]) => {
      if (address.startsWith("!") || cell.t !== "n" || !cell.z || !XLSX.SSF.is_date(cell.z)) return;
      if (cell.v < 1) return;
      const fraction = cell.v - Math.floor(cell.v);
      if (fraction <= 0) return;
      const totalSeconds = Math.round(fraction * 86400) % 86400;
      const hour24 = Math.floor(totalSeconds / 3600);
      const minute = Math.floor((totalSeconds % 3600) / 60);
      const second = totalSeconds % 60;
      const hour12 = hour24 % 12 || 12;
      const suffix = hour24 >= 12 ? "PM" : "AM";
      const secondsText = second ? ":" + String(second).padStart(2, "0") : "";
      const time = hour12 + ":" + String(minute).padStart(2, "0") + secondsText + " " + suffix;
      const date = XLSX.SSF.parse_date_code(Math.floor(cell.v));
      if (!date) return;
      cell.w = date.m + "/" + date.d + "/" + date.y + " " + time;
    });
  });
  return workbook;
}

async function restoreSavedImports() {
  try {
    const saved = await readSavedWorkbooks();
    const restoreErrors = [];
    for (const [importKey, entry] of Object.entries(saved)) {
      if (!importDefinitions[importKey] || !entry?.buffer) continue;
      try {
        const parsed = readWorkbook(entry.buffer);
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
        invalidateAnalysisCaches();
        const selectedSheet = chooseSheet(importKey);
        workbook.recordCount = allWorkbookRowsAsObjects(importKey).length;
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
  document.getElementById("page-title").textContent = ({imports:"Imports",weekly:"Weekly Workload",data:"Data",staff:"Staff",sla:"SLA Information"})[target] || "Dashboard";
  if (target === "data" && dataPageNeedsRender) {
    renderDataPage();
    dataPageNeedsRender = false;
  }
  if (target === "weekly") { syncWeeklyWeekFromDashboard(); renderWeeklyWorkload(); }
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
history.replaceState(null, "", `${location.pathname}${location.search}#dashboard`);
showPage("dashboard");
loadStaffSettings();
renderStaffPage();
loadSlaSettings();
renderSlaPage();


function loadSlaSettings() {
  try {
    const saved = JSON.parse(localStorage.getItem(SLA_STORAGE_KEY) || "null");
    if (!Array.isArray(saved)) return;
    const byName = new Map(saved.map(item => [String(item.department || "").toLowerCase(), item]));
    slaSettings = DEFAULT_SLA_SETTINGS.map(defaultItem => {
      const item = byName.get(defaultItem.department.toLowerCase());
      if (!item) return {...defaultItem};
      if (defaultItem.type === "cutoff") return {
        ...defaultItem,
        before: Math.max(0, numberValue(item.before)),
        after: Math.max(0, numberValue(item.after))
      };
      return {...defaultItem, days: Math.max(0, numberValue(item.days))};
    });
  } catch (error) {
    console.warn("SLA settings could not be restored:", error);
    slaSettings = DEFAULT_SLA_SETTINGS.map(item => ({...item}));
  }
}
function saveSlaSettings() {
  localStorage.setItem(SLA_STORAGE_KEY, JSON.stringify(slaSettings));
  invalidateAnalysisCaches();
  updateDailyDashboard();
  dataPageNeedsRender = true;
  const status = document.getElementById("sla-save-status");
  if (status) status.textContent = "Changes saved in this browser.";
}
function renderSlaPage() {
  const body = document.getElementById("sla-settings-rows");
  if (!body) return;
  body.replaceChildren();
  slaSettings.forEach((item, index) => {
    const row = body.insertRow();
    row.insertCell().textContent = item.department;
    const valueCell = row.insertCell();
    if (item.type === "cutoff") {
      const wrapper = document.createElement("div");
      wrapper.className = "sla-cutoff-inputs";
      [["before","Before 2:00 PM"],["after","After 2:00 PM"]].forEach(([key,label]) => {
        const group = document.createElement("label");
        group.textContent = label;
        const input = document.createElement("input");
        input.type = "number"; input.min = "0"; input.step = "1";
        input.value = item[key]; input.setAttribute("aria-label", item.department + " " + label + " SLA days");
        input.addEventListener("change", () => {
          slaSettings[index][key] = Math.max(0, Math.floor(numberValue(input.value)));
          input.value = slaSettings[index][key];
          saveSlaSettings();
        });
        group.append(input); wrapper.append(group);
      });
      valueCell.append(wrapper);
      const ruleCell = row.insertCell();
      const describe = () => ruleCell.textContent = `${item.before} day(s) if announced before 2:00 PM; ${item.after} day(s) from 2:00 PM.`;
      describe();
      wrapper.addEventListener("change", describe);
    } else {
      const input = document.createElement("input");
      input.className = "sla-days-input";
      input.type = "number"; input.min = "0"; input.step = "1"; input.value = item.days;
      input.setAttribute("aria-label", item.department + " SLA days");
      input.addEventListener("change", () => {
        slaSettings[index].days = Math.max(0, Math.floor(numberValue(input.value)));
        input.value = slaSettings[index].days;
        saveSlaSettings();
        describe();
      });
      valueCell.append(input);
      const ruleCell = row.insertCell();
      const describe = () => ruleCell.textContent = item.days + (item.days === 1 ? " day" : " days");
      describe();
    }
  });
}
document.getElementById("sla-reset-defaults")?.addEventListener("click", () => {
  slaSettings = DEFAULT_SLA_SETTINGS.map(item => ({...item}));
  saveSlaSettings();
  renderSlaPage();
  const status = document.getElementById("sla-save-status");
  if (status) status.textContent = "Default SLA values restored and saved in this browser.";
});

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

// Analysis combines every relevant worksheet. Preview selection never limits calculations.
// Sales rows are deduplicated only when the entire normalized row is identical:
// an Order ID can legitimately appear on multiple rows (for example, line items).
function allWorkbookRowsAsObjects(importKey) {
  const workbook = importedWorkbooks[importKey];
  if (!workbook) return [];
  const cached = workbookRowsCache.get(workbook);
  if (cached?.[importKey]) return cached[importKey];
  const combined = [];
  const seen = new Set();
  for (const sheetName of workbook.sheetNames) {
    const sheetRows = workbook.sheets[sheetName] || [];
    const headers = (sheetRows[0] || []).map(normalizeHeader);
    // Ignore unrelated worksheets instead of interpreting summary/report tabs as records.
    if (importKey === "salesOrders"
        && !["order id", "client id", "channel"].every(header => headers.includes(header))) continue;
    if (importKey === "uphValues"
        && !["client id", "uph goal"].every(header => headers.includes(header))) continue;
    const rows = rowsAsObjects(sheetRows);
    for (const row of rows) {
      // Department-specific UPH tabs often encode the department in the tab name.
      if (importKey === "uphValues" && !String(valueFrom(row, "Department")).trim()
          && !/^all departments( flat)?$/i.test(sheetName.trim())) {
        row.department = sheetName.trim();
      }
      let identity = "";
      if (importKey === "salesOrders") {
        identity = JSON.stringify(Object.keys(row).sort().map(key => [key, row[key]]));
      } else if (importKey === "uphValues") {
        identity = [
          String(valueFrom(row, "Client ID")).trim().toLowerCase(),
          String(valueFrom(row, "Department")).trim().toLowerCase(),
          String(valueFrom(row, "Tier")).trim().toLowerCase(),
          String(valueFrom(row, "UPH Goal")).trim()
        ].join("|");
      }
      if (identity && seen.has(identity)) continue;
      if (identity) seen.add(identity);
      combined.push(row);
    }
  }
  const nextCache = cached || {};
  nextCache[importKey] = combined;
  workbookRowsCache.set(workbook, nextCache);
  return combined;
}

function valueFrom(row, ...names) {
  for (const name of names) {
    const key = normalizeHeader(name);
    if (Object.prototype.hasOwnProperty.call(row, key)) return row[key];
  }
  return "";
}

function normalizeUPHDepartment(value) { return String(value ?? "").trim().toLowerCase().replace(/[^a-z0-9]/g, ""); }
function buildUPHRateIndex(rows) {
  const index = new Map();
  rows.forEach(row => {
    const client = String(valueFrom(row, "Client ID")).trim().toLowerCase();
    const department = normalizeUPHDepartment(valueFrom(row, "Department"));
    const rate = numberValue(valueFrom(row, "UPH Goal"));
    const tier = String(valueFrom(row, "Tier", "Client Tier", "UPH Tier")).trim().toLowerCase();
    if (!client || !department || !(rate > 0)) return;
    const key = client + "|" + department;
    if (!index.has(key)) index.set(key, { allRates: new Set(), tierRates: new Map() });
    const entry = index.get(key); entry.allRates.add(rate);
    if (tier) { if (!entry.tierRates.has(tier)) entry.tierRates.set(tier, new Set()); entry.tierRates.get(tier).add(rate); }
  });
  return index;
}
function resolveUPHRate(index, clientValue, departmentValue, sourceRow) {
  const client = String(clientValue ?? "").trim().toLowerCase();
  const department = normalizeUPHDepartment(departmentValue);
  const entry = index.get(client + "|" + department);
  if (!entry) return { rate: null, status: "missing", reason: "No UPH row matches this client and activity." };
  const requestedTier = String(valueFrom(sourceRow || {}, "Tier", "Client Tier", "UPH Tier")).trim().toLowerCase();
  if (requestedTier) {
    const tierRates = entry.tierRates.get(requestedTier);
    if (!tierRates?.size) return { rate: null, status: "tier-missing", reason: "No UPH row matches the order's tier." };
    if (tierRates.size > 1) return { rate: null, status: "ambiguous", reason: "Multiple UPH Goals exist for this client, activity, and tier." };
    return { rate: [...tierRates][0], status: "matched", reason: "" };
  }
  if (entry.allRates.size > 1) return { rate: null, status: "ambiguous", reason: "Multiple tier-specific UPH Goals exist, but this source row has no tier to select one." };
  return { rate: [...entry.allRates][0], status: "matched", reason: "" };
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
  if (["web", "ecom", "e com", "e commerce", "ecommerce", "web order"].includes(channel)) return "Web";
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

// Cancelled orders need no labor. A Cancel Date counts only if it looks like a
// real date, so placeholders such as "N/A" or "0" do not drop live orders.
function isCancelledOrder(row) {
  if (/^\s*cancel/i.test(String(valueFrom(row, "Status")))) return true;
  const text = String(valueFrom(row, "Cancel Date")).trim();
  if (!/^(\d{5}(\.\d+)?$|\d{1,4}[-/]\d{1,2}[-/]\d{1,4})/.test(text)) return false;
  const key = dateKey(text);
  return key > "1901" && !key.endsWith("-00");
}

// Deadline from the SLA Information page, used when the order has no SLA date
// of its own. Days are calendar days counted from the announced (Create) date.
function slaRuleDeadline(row, ruleName) {
  const rule = slaSettings.find(item => item.department === ruleName);
  if (!rule) return "";
  const announced = String(valueFrom(row, "Date Announced", "Announced Date", "Date Announced to Warehouse", "Create Date")).trim();
  const start = dateKey(valueFrom(row, "Start Date"));
  const from = dateKey(announced) || start;
  if (!from) return "";
  let days = rule.days;
  if (rule.type === "cutoff") {
    // With no time on the date, assume before the cutoff (the earlier deadline).
    const time = announced.match(/\b(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?\b/i);
    let hour = time ? Number(time[1]) : 0;
    if (time?.[3]) hour = (hour % 12) + (time[3].toUpperCase() === "PM" ? 12 : 0);
    // Exactly 2:00 PM and later use the after-cutoff value.
    const afterCutoff = !!time && hour >= 14;
    days = afterCutoff ? rule.after : rule.before;
  }
  const date = new Date(from + "T12:00:00");
  date.setDate(date.getDate() + days);
  return localDateKey(date);
}

function calculateActualLabor(workDate = null) {
  const cacheKey = workDate || "__all__";
  if (laborCalculationCache.has(cacheKey)) return laborCalculationCache.get(cacheKey);
  const allSalesRows = allWorkbookRowsAsObjects("salesOrders");
  const uphRows = allWorkbookRowsAsObjects("uphValues");
  if (!allSalesRows.length) return { ready: false, reason: "Sales Orders workbook is not loaded or contains no readable data rows. Weekly workload cannot be counted without Sales Orders." };
  // Sales Orders alone are enough to show order counts and units. If UPH Values
  // are missing, show workload with labor hours marked as unknown.
  const datedRows = workDate ? allSalesRows.filter(row => dateKey(valueFrom(row, "Start Date")) === workDate) : allSalesRows;
  const salesRows = datedRows.filter(row => !isCancelledOrder(row));

  const uphRateIndex = buildUPHRateIndex(uphRows);

  const departments = new Map();
  const activeOrders = new Set(salesRows.map(row => `${String(valueFrom(row, "Order ID")).trim()}|${String(valueFrom(row, "Client ID")).trim().toLowerCase()}`).filter(key => key !== "|")).size;
  let unsupportedChannelUnits = 0;
  const addWork = (department, client, units, order, slaField, ruleName) => {
    if (!units || units <= 0) return;
    if (!departments.has(department)) departments.set(department, {
      department, units: 0, matchedUnits: 0, unmatchedUnits: 0,
      hours: 0, clientsMissingRate: new Set(), orderWork: []
    });
    const item = departments.get(department);
    item.units += units;
    const match = resolveUPHRate(uphRateIndex, client, department, order);
    const rate = match.rate;
    item.orderWork.push({
      orderId: String(valueFrom(order, "Order ID")).trim(),
      startDate: dateKey(valueFrom(order, "Start Date")),
      clientId: String(client || "").trim(),
      activity: department,
      units,
      slaDeadline: (slaField && dateKey(valueFrom(order, slaField))) || slaRuleDeadline(order, ruleName),
      uph: rate || null,
      rateMatchStatus: match.status,
      rateMatchReason: match.reason,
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
    if (channel === "Retail" || channel === "Web" || channel === "Wholesale" || channel === "Wholesale+VAS") {
      const pickPackChannel = channel === "Wholesale+VAS" ? "Wholesale" : channel;
      // Retail has no row on the SLA page, so it needs dates in the workbook.
      const isEcom = /^\s*e[\s_-]*com/i.test(String(valueFrom(row, "Channel")));
      const ruleName = isEcom ? "Ecom" : channel;
      addWork(`Picking ${pickPackChannel}`, client, picked, row, "SLA Pick", ruleName);
      addWork(`Packing ${pickPackChannel}`, client, packed, row, "SLA Pack", ruleName);
      return;
    }

    // Returns and receiving use the order's total units and their own UPH standards.
    if (channel === "Returns Web" || channel === "Returns Wholesale") {
      const returnUnits = numberValue(valueFrom(row, "Total Units"));
      // Returns work has two labor activities: Returns processing and Putaway Returns.
      addWork(channel, client, returnUnits, row, "", "Returns");
      addWork("Putaway Returns", client, returnUnits, row, "", "Returns");
      return;
    }
    if (channel === "Receiving") {
      const receivingUnits = numberValue(valueFrom(row, "Total Units"));
      // Receiving orders also create a separate Putaway Receiving workload.
      addWork("Receiving", client, receivingUnits, row, "", "Receiving");
      addWork("Putaway Receiving", client, receivingUnits, row, "", "Receiving");
      return;
    }

    const unmappedTotalUnits = numberValue(valueFrom(row, "Total Units"));
    unsupportedChannelUnits += unmappedTotalUnits > 0 ? unmappedTotalUnits : Math.max(picked, packed);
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
  const result = {
    ready: true, items, totalHours, unmatchedUnits, totalUnits, activeOrders, unsupportedChannelUnits,
    salesCount: activeOrders,
    uphCount: uphRows.length,
    // Order-level records preserve separate Pick and Pack SLA timestamps alongside hours.
    orderLaborDetails: items.flatMap(item => item.orderWork.map(work => ({
      department: item.department,
      ...work
    })))
  };
  laborCalculationCache.set(cacheKey, result);
  return result;
}

function calculateForecastLabor(workDate) {
  const forecastRows = allWorkbookRowsAsObjects("forecastVolume");
  const uphRows = allWorkbookRowsAsObjects("uphValues");
  const hours = new Map(STAFF_DEPARTMENTS.map(name => [name, 0]));
  let unmatchedUnits = 0;
  if (!forecastRows.length) return { ready: false, hours, unmatchedUnits, rows: 0 };
  const uphRateIndex = buildUPHRateIndex(uphRows);
  const add = (client, activity, units, category, sourceRow) => {
    if (!(units > 0)) return;
    const match = resolveUPHRate(uphRateIndex, client, activity, sourceRow);
    if (match.rate) hours.set(category, (hours.get(category) || 0) + units / match.rate);
    else unmatchedUnits += units;
  };
  forecastRows.forEach(row => {
    if (dateKey(valueFrom(row, "Date", "Forecast Date")) !== workDate) return;
    const client = String(valueFrom(row, "Client ID")).trim();
    const channel = channelCategory(valueFrom(row, "Channel", "Business Unit", "Sales Channel"));
    const units = numberValue(valueFrom(row, "Volume (Units)", "Volume", "Forecast Volume", "Units"));
    if (!(units > 0)) return;
    if (["Retail", "Web", "Wholesale", "Wholesale+VAS"].includes(channel)) {
      const name = channel === "Wholesale+VAS" ? "Wholesale" : channel;
      add(client, "Picking " + name, units, "Picking", row);
      add(client, "Packing " + name, units, "Packing", row);
    } else if (channel === "Receiving") {
      add(client, "Receiving", units, "Receiving", row);
      add(client, "Putaway Receiving", units, "Inventory / Stock", row);
    } else if (channel === "Returns Web" || channel === "Returns Wholesale") {
      add(client, channel, units, "Returns", row);
      add(client, "Putaway Returns", units, "Inventory / Stock", row);
    } else {
      unmatchedUnits += units;
    }
  });
  return { ready: true, hours, unmatchedUnits, rows: forecastRows.length };
}

function renderLaborHoursChart(containerId, categories, series, description) {
  const container = document.getElementById(containerId);
  if (!container) return;
  const width = 960, height = 350, left = 62, right = 22, top = 18, bottom = 76;
  const plotW = width - left - right, plotH = height - top - bottom;
  const values = series.flatMap(item => item.values);
  const maxValue = Math.max(1, ...values);
  const step = maxValue / 4;
  const roundedMax = Math.ceil(maxValue / step) * step;
  const y = value => top + plotH - (value / roundedMax) * plotH;
  const groupW = plotW / Math.max(1, categories.length);
  const barW = Math.min(34, groupW / (series.length + 1));
  let svg = `<svg class="labor-chart-svg" viewBox="0 0 ${width} ${height}" role="img" aria-label="${description}">`;
  for (let tick = 0; tick <= 4; tick++) {
    const value = roundedMax * tick / 4, yy = y(value);
    svg += `<line class="labor-chart-grid" x1="${left}" y1="${yy}" x2="${width-right}" y2="${yy}"></line><text class="labor-chart-tick" x="${left-10}" y="${yy+4}" text-anchor="end">${value.toFixed(value < 10 ? 1 : 0)}</text>`;
  }
  svg += `<text class="labor-chart-axis-title" transform="translate(16 ${top+plotH/2}) rotate(-90)" text-anchor="middle">Labor hours</text>`;
  categories.forEach((category, index) => {
    const center = left + groupW * (index + .5);
    series.forEach((item, seriesIndex) => {
      const value = Number(item.values[index] || 0);
      const barHeight = Math.max(0, (value / roundedMax) * plotH);
      const x = center + (seriesIndex - (series.length - 1) / 2) * (barW + 5) - barW / 2;
      svg += `<rect class="labor-chart-bar ${item.className}" x="${x}" y="${y(value)}" width="${barW}" height="${barHeight}" rx="4"><title>${category}: ${item.label} ${value.toFixed(2)} hours</title></rect>`;
    });
    svg += `<text class="labor-chart-category" x="${center}" y="${top+plotH+25}" text-anchor="middle">${category}</text>`;
  });
  svg += "</svg>";
  const legend = series.map(item => `<span class="labor-chart-legend-item"><i class="labor-chart-swatch ${item.className}"></i>${item.label}</span>`).join("");
  container.innerHTML = `<div class="labor-chart-legend">${legend}</div>${svg}`;
}

function renderDepartmentSummaryTable(tableSelector, calculation) {
  const body = document.querySelector(`${tableSelector} tbody`);
  if (!body) return;
  body.replaceChildren();
  const byDepartment = new Map(calculation.items.map(item => [item.department, item]));
  const rows = [
    { name: "Inventory / Stock" },
    { name: "Picking" },
    { name: "Packing" },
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
  const departments = ["Inventory / Stock", "Picking", "Packing", "Receiving", "Returns"];
  const actualByDept = new Map(calculation.items.map(item => [item.department, item.hours]));
  const forecast = calculateForecastLabor(selectedDate);
  renderLaborHoursChart("daily-labor-chart", departments, [
    { label: "Actual", className: "actual", values: departments.map(name => actualByDept.get(name) || 0) },
    { label: "Forecast", className: "forecast", values: departments.map(name => forecast.hours.get(name) || 0) },
    { label: "Capacity", className: "capacity", values: departments.map(name => currentCapacity(selectedDate, name)) }
  ], "Daily labor hours by department: actual, forecast, and available capacity.");
  document.getElementById("daily-chart-note").textContent = forecast.ready
    ? (forecast.unmatchedUnits ? `Forecast includes ${forecast.unmatchedUnits.toLocaleString()} units without a matching UPH rate.` : "Forecast labor is calculated from forecast volume and client-specific UPH Goals.")
    : "Import Forecasted Volume to display projected labor hours.";
  renderDepartmentSummaryTable("#daily-labor-table", calculation);
  renderDailySchedule(selectedDate);
}


function isoWeekStart(weekValue) {
  const match = String(weekValue || "").match(/^(\d{4})-W(\d{2})$/);
  if (!match) return "";
  const year = Number(match[1]), week = Number(match[2]);
  const jan4 = new Date(year, 0, 4);
  const monday = new Date(jan4);
  monday.setDate(jan4.getDate() - ((jan4.getDay() + 6) % 7) + (week - 1) * 7);
  return `${monday.getFullYear()}-${String(monday.getMonth()+1).padStart(2,"0")}-${String(monday.getDate()).padStart(2,"0")}`;
}
function localDateKey(date) {
  return `${date.getFullYear()}-${String(date.getMonth()+1).padStart(2,"0")}-${String(date.getDate()).padStart(2,"0")}`;
}
function currentIsoWeekValue() {
  const now = new Date();
  const day = new Date(now.getFullYear(),now.getMonth(),now.getDate());
  day.setDate(day.getDate() + 4 - (day.getDay() || 7));
  const yearStart = new Date(day.getFullYear(),0,1);
  const week = Math.ceil((((day-yearStart)/86400000)+1)/7);
  return `${day.getFullYear()}-W${String(week).padStart(2,"0")}`;
}
function dataCell(row,value) {
  const cell=row.insertCell();
  cell.textContent=value===null||value===undefined||value===""?"—":String(value);
  return cell;
}
function displayNumber(value,digits=2) {
  return Number(value||0).toLocaleString(undefined,{minimumFractionDigits:digits,maximumFractionDigits:digits});
}
function orderTypeOf(row) {
  return String(valueFrom(row,"Sales Order Type","Sale Order Type","Order Type","Order Type Name","SO Type","Channel","Sales Channel")||"Unclassified").trim();
}
function clientNameOf(row) {
  return String(valueFrom(row,"Client Name","Customer Name","Client","Client ID","Customer ID")||"Unknown client").trim();
}
function announcedDateOf(row) {
  return dateKey(valueFrom(row,"Date Announced","Announced Date","Date Announced to Warehouse","Create Date"));
}

function aggregateSalesOrderRows(rows) {
  const groups = new Map();
  rows.forEach((source, index) => {
    const id = String(valueFrom(source, "Order ID")).trim();
    const client = String(valueFrom(source, "Client ID")).trim();
    const channel = String(valueFrom(source, "Channel")).trim();
    const key = id ? `${id}|${client.toLowerCase()}` : `__row_${index}`;
    if (!groups.has(key)) {
      groups.set(key, {...source});
      return;
    }
    const target = groups.get(key);
    ["Total Units", "Picked Units", "Packed Units"].forEach(field => {
      const current = valueFrom(target, field);
      const incoming = valueFrom(source, field);
      if (String(incoming).trim() !== "") {
        target[normalizeHeader(field)] = numberValue(current) + numberValue(incoming);
      }
    });
    const existingChannel = String(valueFrom(target, "Channel")).trim();
    if (channel && !existingChannel.split(", ").includes(channel)) {
      target.channel = existingChannel ? existingChannel + ", " + channel : channel;
    }
    Object.entries(source).forEach(([field, value]) => {
      if ((target[field] === undefined || String(target[field]).trim() === "") && String(value ?? "").trim() !== "") {
        target[field] = value;
      }
    });
  });
  return [...groups.values()];
}
let loadAllOrderRows = null;
function renderDataPage() {
  loadAllOrderRows = null;
  const orderBody=document.querySelector("#data-orders-table tbody");
  const detailBody=document.querySelector("#data-calculations-table tbody");
  const sourceTable=document.getElementById("data-source-table");
  if(!orderBody||!detailBody||!sourceTable) return;
  const sales=aggregateSalesOrderRows(allWorkbookRowsAsObjects("salesOrders").filter(row=>!isCancelledOrder(row)));
  const uph=allWorkbookRowsAsObjects("uphValues");
  if(!sales.length){
    document.getElementById("data-order-count").textContent="0";
    document.getElementById("data-total-volume").textContent="—";
    document.getElementById("data-total-hours").textContent=uph.length?"0.00":"UPH missing";
    document.getElementById("data-unmatched-units").textContent="—";
    orderBody.replaceChildren();
    const row=orderBody.insertRow();const cell=row.insertCell();cell.colSpan=16;cell.className="empty-state";
    cell.textContent="Import Sales Orders to display the order register. UPH Values are only needed to calculate labor hours.";
    detailBody.replaceChildren();const detailRow=detailBody.insertRow();const detailCell=detailRow.insertCell();detailCell.colSpan=10;detailCell.className="empty-state";detailCell.textContent="Import Sales Orders to display order-level activity.";
    sourceTable.replaceChildren();const sourceRow=sourceTable.insertRow();const sourceCell=sourceRow.insertCell();sourceCell.className="empty-state";sourceCell.textContent="Import Sales Orders to inspect source fields.";
    document.getElementById("data-visible-count").textContent="";
    return;
  }
  const calculation=calculateActualLabor();
  if(!calculation.ready)return;
  const volumeOf=row=>numberValue(valueFrom(row,"Total Units","Volume","Volume Units","Order Volume","Units"));
  const totalVolume=sales.reduce((sum,row)=>sum+volumeOf(row),0);
  document.getElementById("data-order-count").textContent=sales.length.toLocaleString();
  document.getElementById("data-total-volume").textContent=totalVolume.toLocaleString(undefined,{maximumFractionDigits:2});
  document.getElementById("data-total-hours").textContent=uph.length?displayNumber(calculation.totalHours):"UPH missing";
  document.getElementById("data-unmatched-units").textContent=uph.length?calculation.unmatchedUnits.toLocaleString(undefined,{maximumFractionDigits:2}):"UPH missing";
  const sourceById=new Map();
  sales.forEach(row=>{
    const id=String(valueFrom(row,"Order ID")).trim();
    const key=id+"|"+String(valueFrom(row,"Client ID")).trim().toLowerCase();
    if(id&&!sourceById.has(key))sourceById.set(key,row);
  });
  const orderLabor=new Map();
  calculation.orderLaborDetails.forEach(item=>{
    const id=String(item.orderId||"").trim();
    const key=id+"|"+String(item.clientId||"").trim().toLowerCase();
    if(!orderLabor.has(key))orderLabor.set(key,{hoursByDept:{},unmatched:0,total:0});
    const group=orderLabor.get(key);
    if(item.laborHours!==null&&item.laborHours!==undefined){
      group.hoursByDept[item.department]=(group.hoursByDept[item.department]||0)+item.laborHours;
      group.total+=item.laborHours;
    }else group.unmatched+=item.units||0;
  });
  const typeFilter=document.getElementById("data-type-filter");
  const types=[...new Set(sales.map(orderTypeOf))].sort((a,b)=>a.localeCompare(b));
  const previousType=typeFilter.value;
  typeFilter.replaceChildren(new Option("All order types",""),...types.map(type=>new Option(type,type)));
  if(types.includes(previousType))typeFilter.value=previousType;
  const search=document.getElementById("data-search").value.trim().toLowerCase();
  const chosenType=typeFilter.value;
  const visible=sales.filter(row=>{
    const text=[valueFrom(row,"Order ID"),orderTypeOf(row),clientNameOf(row),valueFrom(row,"Client ID"),valueFrom(row,"Status"),announcedDateOf(row),dateKey(valueFrom(row,"Start Date"))].join(" ").toLowerCase();
    return (!search||text.includes(search))&&(!chosenType||orderTypeOf(row)===chosenType);
  });
  const orderRenderLimit = 250;
  let orderOffset = 0;
  const renderedOrders = [];
  orderBody.replaceChildren();
  const appendOrderRows = () => {
  const batch = visible.slice(orderOffset, orderOffset + orderRenderLimit);
  batch.forEach((source,index)=>{
    const id=String(valueFrom(source,"Order ID")).trim();
    const orderKey=id+"|"+String(valueFrom(source,"Client ID")).trim().toLowerCase();
    const labor=orderLabor.get(orderKey)||{hoursByDept:{},unmatched:0,total:0};
    const row=orderBody.insertRow();
    if(labor.unmatched>0)row.classList.add("has-unmatched");
    const values=[
      id||"(row "+(index+1)+")",orderTypeOf(source),clientNameOf(source),announcedDateOf(source),
      dateKey(valueFrom(source,"Start Date")),valueFrom(source,"Status"),
      volumeOf(source).toLocaleString(undefined,{maximumFractionDigits:2}),
      numberValue(valueFrom(source,"Picked Units")).toLocaleString(),
      numberValue(valueFrom(source,"Packed Units")).toLocaleString(),
      displayNumber(labor.hoursByDept.Picking||0),displayNumber(labor.hoursByDept.Packing||0),
      displayNumber(labor.hoursByDept["Inventory / Stock"]||0),displayNumber(labor.hoursByDept.Receiving||0),
      displayNumber(labor.hoursByDept.Returns||0),displayNumber(labor.total),
      (labor.unmatched||0).toLocaleString(undefined,{maximumFractionDigits:2})
    ];
    values.forEach(value=>dataCell(row,value));
    renderedOrders.push(source);
  });
  orderOffset += batch.length;
  document.getElementById("data-visible-count").textContent="Showing "+renderedOrders.length.toLocaleString()+" of "+visible.length.toLocaleString()+" matching orders ("+sales.length.toLocaleString()+" total).";
  };
  appendOrderRows();
  loadAllOrderRows = () => { while (orderOffset < visible.length) appendOrderRows(); };
  const orderWrap = document.querySelector("#data-orders-table").closest(".data-table-wrap");
  if (orderWrap) orderWrap.onscroll = () => {
    if (orderWrap.scrollTop + orderWrap.clientHeight >= orderWrap.scrollHeight - 120 && orderOffset < visible.length) appendOrderRows();
  }
  detailBody.replaceChildren();
  const visibleIds=new Set(renderedOrders.map(row=>String(valueFrom(row,"Order ID")).trim()+"|"+String(valueFrom(row,"Client ID")).trim().toLowerCase()));
  let detailCount=0;
  const detailRenderLimit = 500;
  calculation.orderLaborDetails.some(item=>{
    if(!visibleIds.has(String(item.orderId||"").trim()+"|"+String(item.clientId||"").trim().toLowerCase()))return false;
    if(detailCount >= detailRenderLimit) return true;
    const source=sourceById.get(String(item.orderId||"").trim()+"|"+String(item.clientId||"").trim().toLowerCase())||{};
    const row=detailBody.insertRow();
    if(item.laborHours===null||item.laborHours===undefined)row.classList.add("has-unmatched");
    [
      item.orderId,orderTypeOf(source),clientNameOf(source),announcedDateOf(source),
      (item.activity||item.department),item.units.toLocaleString(undefined,{maximumFractionDigits:2}),
      item.uph===null?"Missing":displayNumber(item.uph),item.laborHours===null?"—":displayNumber(item.laborHours),
      item.slaDeadline||"—",item.uph===null?(item.rateMatchReason||"UPH missing"):"Matched"
    ].forEach(value=>dataCell(row,value));
    detailCount++;
    return false;
  });
  if(!detailCount){const row=detailBody.insertRow();const cell=row.insertCell();cell.colSpan=10;cell.className="empty-state";cell.textContent="No mapped labor activity found for the selected orders.";}
  const workbook=importedWorkbooks.salesOrders;
  const sheetName=workbook?.sheetNames?.find(name=>(workbook.sheets[name]||[]).length>0);
  const rawRows=sheetName?workbook.sheets[sheetName]:[];
  const headers=(rawRows[0]||[]).map(value=>String(value??"").trim());
  sourceTable.replaceChildren();
  if(headers.length){
    const head=sourceTable.createTHead().insertRow();
    headers.forEach(label=>{const th=document.createElement("th");th.textContent=label||"(blank header)";head.appendChild(th);});
    const body=sourceTable.createTBody();
    let sourceOffset = 1;
    const appendSourceRows = () => {
      const end = Math.min(rawRows.length, sourceOffset + 200);
      for (; sourceOffset < end; sourceOffset++) {
        const values = rawRows[sourceOffset];
        if(!values.some(value=>value!==null&&value!==""))continue;
        const row=body.insertRow();
        headers.forEach((_,i)=>dataCell(row,values[i]??""));
      }
    };
    appendSourceRows();
    const sourceWrap = sourceTable.closest(".data-table-wrap");
    if(sourceWrap) sourceWrap.onscroll = () => {
      if(sourceWrap.scrollTop + sourceWrap.clientHeight >= sourceWrap.scrollHeight - 120 && sourceOffset < rawRows.length) appendSourceRows();
    }
  }else{
    const row=sourceTable.insertRow();const cell=row.insertCell();cell.className="empty-state";cell.textContent="No source columns found.";
  }
}
function csvSafe(value) {
  const text = String(value ?? "");
  const normalized = text.trimStart();
  const numericNegative = /^-(?:\d+(?:\.\d*)?|\.\d+)$/.test(normalized);
  const formulaLike = /^[=+@]/.test(normalized)
    || (normalized.startsWith("-") && !numericNegative);
  return formulaLike ? "'" + text : text;
}
function exportDataCsv() {
  renderDataPage();
  const table=document.getElementById("data-orders-table");
  if(!table||!table.tHead)return;
  loadAllOrderRows?.();
  const rows=[...table.tHead.rows,...table.tBodies[0].rows].filter(row=>!row.querySelector(".empty-state"));
  const csv=rows.map(row=>[...row.cells].map(cell=>'"'+csvSafe(cell.textContent).replace(/"/g,'""')+'"').join(",")).join("\r\n");
  const blob=new Blob(["\uFEFF"+csv],{type:"text/csv;charset=utf-8"});
  const url=URL.createObjectURL(blob);
  const link=document.createElement("a");
  link.href=url;link.download="labor-intelligence-order-labor.csv";link.click();
  URL.revokeObjectURL(url);
}
document.getElementById("data-search")?.addEventListener("input",renderDataPage);
document.getElementById("data-type-filter")?.addEventListener("change",renderDataPage);
document.getElementById("data-export")?.addEventListener("click",exportDataCsv);

function renderWeeklyWorkload() {
  const weekInput = document.getElementById("workload-week");
  const empty = document.getElementById("weekly-workload-empty");
  const results = document.getElementById("weekly-workload-results");
  if (!weekInput || !empty || !results) return;
  const mondayKey = isoWeekStart(weekInput.value);
  if (!mondayKey) return;
  const monday = new Date(mondayKey+"T12:00:00");
  const days = [];
  for (let i=0;i<7;i++) {
    const date = new Date(monday);
    date.setDate(monday.getDate()+i);
    days.push(localDateKey(date));
  }
  const sunday = new Date(monday);
  sunday.setDate(monday.getDate()+6);
  const range = `${monday.toLocaleDateString(undefined,{month:"short",day:"numeric",year:"numeric"})} – ${sunday.toLocaleDateString(undefined,{month:"short",day:"numeric",year:"numeric"})}`;
  document.getElementById("weekly-range-title").textContent = range;
  const salesRows = allWorkbookRowsAsObjects("salesOrders");
  const uphRows = allWorkbookRowsAsObjects("uphValues");
  const calculations = days.map(date => calculateActualLabor(date));
  const notReady = calculations.find(item => !item.ready);
  if (notReady) {
    empty.hidden=false; results.hidden=true;
    empty.querySelector("strong").textContent="Weekly calculation is missing source data";
    const salesFile = importedWorkbooks.salesOrders?.fileName || "not loaded";
    const uphFile = importedWorkbooks.uphValues?.fileName || "not loaded";
    empty.querySelector("p").textContent =
      `Sales Orders: ${salesRows.length.toLocaleString()} rows (${salesFile}) · UPH Values: ${uphRows.length.toLocaleString()} rows (${uphFile}). ${notReady.reason}`;
    return;
  }
  const names=["Inventory / Stock","Picking","Packing","Receiving","Returns"];
  const totals=new Map(names.map(name=>[name,{units:0,hours:0,unmatchedUnits:0}]));
  let totalHours=0, unmatchedUnits=0, activeOrders=0, unsupportedUnits=0;
  calculations.forEach(calc=>{
    totalHours+=calc.totalHours;
    unmatchedUnits+=calc.unmatchedUnits;
    activeOrders+=calc.activeOrders;
    unsupportedUnits+=calc.unsupportedChannelUnits||0;
    calc.items.forEach(item=>{
      const target=totals.get(item.department);
      if(target){target.units+=item.units;target.hours+=item.hours;target.unmatchedUnits+=item.unmatchedUnits;}
    });
  });
  empty.hidden=true; results.hidden=false;
  document.getElementById("weekly-total-hours").textContent=uphRows.length ? totalHours.toLocaleString(undefined,{maximumFractionDigits:2}) : "—";
  document.getElementById("weekly-order-count").textContent=activeOrders.toLocaleString();
  document.getElementById("weekly-unmatched-units").textContent=uphRows.length ? unmatchedUnits.toLocaleString(undefined,{maximumFractionDigits:2}) : "UPH missing";
  document.getElementById("weekly-workload-subtitle").textContent=`Workload with a Start Date from ${range}.`;
  document.getElementById("weekly-calculation-note").textContent=(uphRows.length ? "Labor hours use matched client-specific UPH Goals. " : "UPH Values are not available, so order volume is shown but labor hours cannot yet be calculated. ") + `Picking uses Picked Units, Packing uses Packed Units, and Receiving/Returns plus Putaway use Total Units. Putaway is grouped under Inventory / Stock. ${unsupportedUnits.toLocaleString()} units remain outside the mapped labor calculations.`;
  const deptBody=document.querySelector("#weekly-department-table tbody");
  deptBody.replaceChildren();
  names.forEach(name=>{
    const item=totals.get(name),row=deptBody.insertRow();
    [name,item.units.toLocaleString(undefined,{maximumFractionDigits:2}),item.hours.toLocaleString(undefined,{minimumFractionDigits:2,maximumFractionDigits:2}),item.unmatchedUnits.toLocaleString(undefined,{maximumFractionDigits:2})].forEach(value=>row.insertCell().textContent=value);
  });
  const forecastByDay = days.map(date => calculateForecastLabor(date));
  const dailyActualHours = calculations.map(calc => calc.totalHours || 0);
  const dailyForecastHours = forecastByDay.map(item => [...item.hours.values()].reduce((sum, value) => sum + value, 0));
  const dailyCapacityHours = days.map(date => STAFF_DEPARTMENTS.reduce((sum, dept) => sum + currentCapacity(date, dept), 0));
  renderLaborHoursChart("weekly-labor-chart", ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"], [
    { label: "Actual", className: "actual", values: dailyActualHours },
    { label: "Forecast", className: "forecast", values: dailyForecastHours },
    { label: "Capacity", className: "capacity", values: dailyCapacityHours }
  ], "Weekly labor hours by day: actual, forecast, and available capacity.");
  const weeklyForecastNote = document.getElementById("weekly-chart-note");
  if (weeklyForecastNote) weeklyForecastNote.textContent = forecastByDay.some(item => item.ready)
    ? "Forecast labor is estimated from daily forecast volume and client-specific UPH Goals. Capacity uses each day's staff availability."
    : "Import Forecasted Volume to display projected labor hours. Capacity reflects entered staffing levels.";
  const dailyBody=document.querySelector("#weekly-daily-table tbody");
  dailyBody.replaceChildren();
  calculations.forEach((calc,index)=>{
    const byDept=new Map(calc.items.map(item=>[item.department,item]));
    const row=dailyBody.insertRow();
    const date=new Date(days[index]+"T12:00:00");
    const values=[date.toLocaleDateString(undefined,{weekday:"short",month:"short",day:"numeric"}),...names.map(name=>(byDept.get(name)?.hours||0).toFixed(2)),calc.totalHours.toFixed(2)];
    values.forEach(value=>row.insertCell().textContent=value);
  });
}
function isoWeekValueForDate(dateValue) {
  if (!dateValue) return currentIsoWeekValue();
  const parts = dateValue.split("-").map(Number);
  if (parts.length !== 3 || parts.some(value => !Number.isFinite(value))) return currentIsoWeekValue();
  const day = new Date(parts[0], parts[1]-1, parts[2], 12);
  day.setDate(day.getDate() + 4 - (day.getDay() || 7));
  const yearStart = new Date(day.getFullYear(),0,1,12);
  const week = Math.ceil((((day-yearStart)/86400000)+1)/7);
  return `${day.getFullYear()}-W${String(week).padStart(2,"0")}`;
}
const weeklyInput=document.getElementById("workload-week");
function syncWeeklyWeekFromDashboard() {
  if (!weeklyInput) return;
  weeklyInput.value=isoWeekValueForDate(dailyDateInput?.value);
}
if(weeklyInput){
  syncWeeklyWeekFromDashboard();
  weeklyInput.addEventListener("change",renderWeeklyWorkload);
}
dailyDateInput?.addEventListener("change", () => {
  syncWeeklyWeekFromDashboard();
  renderWeeklyWorkload();
});

// Staff settings are stored locally in this browser, separate from imported workbooks.
function normalizeStaffCounts(source) {
  const out = Object.fromEntries(STAFF_DEPARTMENTS.map((d) => [d, { experienced: 0, new: 0 }]));
  STAFF_DEPARTMENTS.forEach((d) => {
    const v = source?.[d];
    if (v && typeof v === "object")
      out[d] = {
        experienced: Math.max(0, numberValue(v.experienced ?? 0)),
        new: Math.max(0, numberValue(v.new ?? 0)),
      };
    else if (v !== undefined && v !== null && v !== "")
      out[d].experienced = Math.max(0, numberValue(v));
  });
  return out;
}
function normalizeDailyStaffOverrides(source) {
  const daily = {};
  Object.entries(source || {}).forEach(([date, departments]) => {
    const normalizedDepartments = {};
    STAFF_DEPARTMENTS.forEach(department => {
      const value = departments?.[department];
      if (value === undefined || value === null) return;
      const normalized = {};
      if (typeof value === "object") {
        ["experienced", "new"].forEach(kind => {
          if (value[kind] !== undefined && value[kind] !== null && value[kind] !== "") {
            normalized[kind] = Math.max(0, numberValue(value[kind]));
          }
        });
      } else if (value !== "") {
        normalized.experienced = Math.max(0, numberValue(value));
      }
      if (Object.keys(normalized).length) normalizedDepartments[department] = normalized;
    });
    if (Object.keys(normalizedDepartments).length) daily[date] = normalizedDepartments;
  });
  return daily;
}
function loadStaffSettings() {
  try {
    const saved = JSON.parse(localStorage.getItem(STAFF_STORAGE_KEY) || "null");
    if (saved && typeof saved === "object") {
      const daily = normalizeDailyStaffOverrides(saved.daily);
      staffSettings = {
        general: normalizeStaffCounts(saved.general),
        daily,
        productiveHours: 7.2,
        shiftHours: 8,
        newEmployeeProductivity: Number.isFinite(Number(saved.newEmployeeProductivity))
          ? Math.max(0, Math.min(100, Number(saved.newEmployeeProductivity)))
          : 50,
      };
    }
  } catch (e) {
    console.warn("Staff settings could not be restored:", e);
  }
}
function saveStaffSettings() {
  localStorage.setItem(STAFF_STORAGE_KEY, JSON.stringify(staffSettings));
  schedulePlanCache = null;
}
function staffDepartmentCategory(value) {
  const n = String(value ?? "")
    .trim()
    .toLowerCase()
    .replace(/[_-]+/g, " ")
    .replace(/\s+/g, " ");
  if (!n || /^(total|grand total|overall)$/.test(n)) return null;
  if (n === "inventory / stock" || n === "inventory" || n === "stock" || n.startsWith("putaway"))
    return "Inventory / Stock";
  if (n === "packing" || n.startsWith("packing ")) return "Packing";
  if (n === "picking" || (n.startsWith("picking ") && !n.includes("wave"))) return "Picking";
  if (n === "receiving") return "Receiving";
  if (n === "returns" || n.startsWith("returns ")) return "Returns";
  return null;
}
function importStaffFromShiftWorkbook() {
  const w = importedWorkbooks.shiftSchedule,
    status = document.getElementById("staff-import-status");
  if (!w) {
    if (status)
      status.textContent = "Import the Shift Schedule workbook on the Imports page first.";
    return;
  }
  const preferred = ["Staffing List", "Shift Summary"],
    ordered = [
      ...preferred.filter((n) => w.sheets[n]),
      ...w.sheetNames.filter((n) => !preferred.includes(n)),
    ],
    heads = [
      "Headcount",
      "Staff on Hand",
      "Staff",
      "Employees",
      "Employee Count",
      "Staff Count",
      "Total Headcount",
      "Total Staff",
    ];
  let selected = null;
  for (const sheetName of ordered) {
    const rows = rowsAsObjects(w.sheets[sheetName] || []);
    if (!rows.length) continue;
    const first = rows[0];
    if (
      ["Department", "Department Name", "Work Area"].some((n) =>
        Object.hasOwn(first, normalizeHeader(n)),
      ) &&
      heads.some((n) => Object.hasOwn(first, normalizeHeader(n)))
    ) {
      selected = { sheetName, rows };
      break;
    }
  }
  if (!selected) {
    if (status)
      status.textContent =
        "Could not find a staffing sheet with Department and Headcount columns. Check the workbook preview.";
    return;
  }
  const totals = Object.fromEntries(STAFF_DEPARTMENTS.map((n) => [n, 0])),
    matched = new Set();
  selected.rows.forEach((row) => {
    const d = staffDepartmentCategory(valueFrom(row, "Department", "Department Name", "Work Area")),
      v = valueFrom(row, ...heads);
    if (!d || String(v).trim() === "") return;
    const count = numberValue(v);
    if (count < 0) return;
    totals[d] += count;
    matched.add(d);
  });
  if (!matched.size) {
    if (status)
      status.textContent =
        "A staffing sheet was found, but none of its department names matched the five planning departments.";
    return;
  }
  matched.forEach((d) => (staffSettings.general[d] = { experienced: totals[d], new: 0 }));
  staffSettings.staffImport = {
    fileName: w.fileName,
    sheetName: selected.sheetName,
    importedAt: new Date().toISOString(),
    departments: [...matched],
  };
  saveStaffSettings();
  renderStaffPage();
  updateDailyDashboard();
  if (status)
    status.textContent = `Imported ${matched.size} departments from ${w.fileName} · ${selected.sheetName}. Imported headcount starts in Experienced; adjust New employees as needed.`;
}
function currentStaff(date, department) {
  const o = staffSettings.daily?.[date]?.[department] || {},
    base = staffSettings.general?.[department] || { experienced: 0, new: 0 };
  return {
    experienced: Math.max(0, numberValue(o.experienced ?? base.experienced)),
    new: Math.max(0, numberValue(o.new ?? base.new)),
  };
}
function currentCapacity(date, department) {
  const s = currentStaff(date, department);
  return (s.experienced + (s.new * staffSettings.newEmployeeProductivity) / 100) * 7.2;
}
function staffInput(value, placeholder, label, onChange) {
  const i = document.createElement("input");
  i.type = "number";
  i.min = "0";
  i.step = "1";
  i.value = value ?? "";
  i.placeholder = placeholder || "";
  i.className = "staff-number-input";
  i.setAttribute("aria-label", label);
  i.addEventListener("change", () => onChange(i.value));
  return i;
}
function renderStaffPage() {
  const status = document.getElementById("staff-import-status"),
    button = document.getElementById("import-staff-button");
  if (button) button.disabled = !importedWorkbooks.shiftSchedule;
  if (status && !staffSettings.staffImport)
    status.textContent = importedWorkbooks.shiftSchedule
      ? "Shift Schedule workbook loaded. Import department headcount below."
      : "No Shift Schedule workbook loaded yet. Import it on the Imports page first.";
  const general = document.getElementById("general-staff-rows"),
    daily = document.getElementById("daily-staff-rows"),
    summary = document.getElementById("staff-capacity-summary");
  if (!general || !daily) return;
  general.replaceChildren();
  let generalTotal = 0;
  STAFF_DEPARTMENTS.forEach((d) => {
    const row = general.insertRow();
    row.insertCell().textContent = d;
    const c = staffSettings.general[d] || { experienced: 0, new: 0 };
    [
      ["experienced", "Experienced"],
      ["new", "New"],
    ].forEach(([k, label]) => {
      const cell = row.insertCell();
      cell.appendChild(
        staffInput(c[k], "0", d + " " + label + " employees", (v) => {
          staffSettings.general[d][k] = Math.max(0, numberValue(v));
          saveStaffSettings();
          renderStaffPage();
          updateDailyDashboard();
        }),
      );
    });
    const cap =
      (numberValue(c.experienced) +
        (numberValue(c.new) * staffSettings.newEmployeeProductivity) / 100) *
      7.2;
    generalTotal += cap;
    row.insertCell().textContent = cap.toFixed(2) + " hrs";
  });
  const dateInput = document.getElementById("staff-work-date");
  if (dateInput && !dateInput.value)
    dateInput.value = dailyDateInput?.value || new Date().toISOString().slice(0, 10);
  const date = dateInput?.value || "";
  daily.replaceChildren();
  let dailyTotal = 0;
  STAFF_DEPARTMENTS.forEach((d) => {
    const row = daily.insertRow();
    row.insertCell().textContent = d;
    const o = staffSettings.daily?.[date]?.[d] || {},
      base = staffSettings.general[d] || { experienced: 0, new: 0 };
    [
      ["experienced", "Experienced"],
      ["new", "New"],
    ].forEach(([k, label]) => {
      const cell = row.insertCell();
      cell.appendChild(
        staffInput(o[k] ?? "", "Use baseline", d + " " + label + " employees on " + date, (v) => {
          staffSettings.daily[date] ||= {};
          staffSettings.daily[date][d] ||= {};
          if (v === "") delete staffSettings.daily[date][d][k];
          else staffSettings.daily[date][d][k] = Math.max(0, numberValue(v));
          if (!Object.keys(staffSettings.daily[date][d]).length)
            delete staffSettings.daily[date][d];
          if (!Object.keys(staffSettings.daily[date]).length) delete staffSettings.daily[date];
          saveStaffSettings();
          renderStaffPage();
          updateDailyDashboard();
        }),
      );
    });
    row.insertCell().textContent = String(base.experienced);
    row.insertCell().textContent = String(base.new);
    const cap = currentCapacity(date, d);
    dailyTotal += cap;
    row.insertCell().textContent = cap.toFixed(2) + " hrs";
  });
  if (summary) {
    summary.replaceChildren();
    [
      ["GENERAL DAILY CAPACITY", generalTotal],
      ["CAPACITY ON " + (date || "SELECTED DATE"), dailyTotal],
    ].forEach(([label, value]) => {
      const card = document.createElement("div");
      card.className = "schedule-stat";
      const small = document.createElement("small"),
        strong = document.createElement("strong");
      small.textContent = label;
      strong.textContent = value.toFixed(2) + " hrs";
      card.append(small, strong);
      summary.append(card);
    });
  }
  const p = document.getElementById("new-employee-productivity");
  if (p) {
    p.value = staffSettings.newEmployeeProductivity;
    p.onchange = () => {
      staffSettings.newEmployeeProductivity = Math.max(0, Math.min(100, numberValue(p.value)));
      saveStaffSettings();
      renderStaffPage();
      updateDailyDashboard();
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
  if (schedulePlanCache) return schedulePlanCache;
  const raw = calculateActualLabor();
  if (!raw.ready) return {
    ready:false, allocations:new Map(), unscheduled:0, scheduledHours:0,
    weekendHours:0, unscheduledByDept:new Map(),
    reasons:["Import Sales Orders and UPH Values to build a schedule."]
  };

  const tasks = [];
  const reasons = [];
  const unscheduledByDept = new Map();
  const addUnscheduled = (department, hours) => {
    if (!(hours > 0)) return;
    unscheduledByDept.set(department, (unscheduledByDept.get(department) || 0) + hours);
  };

  (raw.orderLaborDetails || []).forEach(item => {
    const department = item.department;
    const hours = Number(item.laborHours);
    if (!(hours > 0)) {
      if (item.units > 0 && (item.laborHours === null || item.laborHours === undefined)) {
        reasons.push(department + " has work without a matching client/department UPH for order " + (item.orderId || "(unknown)") + ".");
      }
      return;
    }
    const start = item.startDate;
    if (!start) {
      reasons.push(department + " has labor with no usable Start Date (order " + (item.orderId || "(unknown)") + ").");
      addUnscheduled(department, hours);
      return;
    }

    const deadline = item.slaDeadline;
    if (!deadline) {
      reasons.push(department + " has no SLA deadline for order " + (item.orderId || "(unknown)") + ".");
      addUnscheduled(department, hours);
      return;
    }
    if (deadline < start) {
      reasons.push(department + " has an SLA deadline before its Start Date for order " + (item.orderId || "(unknown)") + ".");
      addUnscheduled(department, hours);
      return;
    }

    tasks.push({ department, hours, start, deadline, orderId: item.orderId || "" });
  });

  // Earliest-deadline work is handled first. Within each deadline group,
  // larger jobs are placed first so small jobs do not fragment capacity.
  tasks.sort((a,b) =>
    a.deadline.localeCompare(b.deadline) ||
    a.start.localeCompare(b.start) ||
    b.hours-a.hours ||
    a.department.localeCompare(b.department)
  );

  const allocations = new Map();
  let scheduledHours = 0;
  let weekendHours = 0;
  const dayOfWeek = key => new Date(key + "T12:00:00").getDay();
  const dateRange = (start, end) => {
    const dates = [];
    const cursor = new Date(start + "T12:00:00");
    const last = new Date(end + "T12:00:00");
    for (; cursor <= last; cursor.setDate(cursor.getDate()+1)) {
      dates.push(localDateKey(cursor));
    }
    return dates;
  };
  const usedHours = (date, department) => allocations.get(date + "|" + department)?.hours || 0;
  const utilization = (date, department) => {
    const capacity = currentCapacity(date, department);
    return capacity > 0 ? usedHours(date, department) / capacity : Infinity;
  };
  const allocateOnDate = (task, date, remaining) => {
    const key = date + "|" + task.department;
    const capacity = currentCapacity(date, task.department);
    const existing = allocations.get(key) || {hours:0,orders:new Set(),capacity};
    const assigned = Math.min(remaining, Math.max(0, capacity-existing.hours));
    if (assigned <= 0.000001) return 0;
    existing.hours += assigned;
    existing.orders.add(task.orderId);
    existing.capacity = capacity;
    allocations.set(key, existing);
    scheduledHours += assigned;
    if (dayOfWeek(date) === 0 || dayOfWeek(date) === 6) weekendHours += assigned;
    return assigned;
  };

  tasks.forEach(task => {
    let remaining = task.hours;
    const eligibleDates = dateRange(task.start, task.deadline);
    const weekdays = eligibleDates.filter(date => dayOfWeek(date) !== 0 && dayOfWeek(date) !== 6);
    const weekends = eligibleDates.filter(date => dayOfWeek(date) === 0 || dayOfWeek(date) === 6);

    // First use weekdays, balancing toward the least-loaded department-days.
    // Weekend capacity is considered only if weekday capacity cannot fit it.
    [weekdays, weekends].forEach(dateGroup => {
      while (remaining > 0.000001) {
      const candidates = dateGroup
        .filter(date => currentCapacity(date,task.department)-usedHours(date,task.department) > 0.000001)
        .sort((a,b) => utilization(a,task.department)-utilization(b,task.department) || a.localeCompare(b));
      if (!candidates.length) break;
      const date = candidates[0];
      const currentUse = utilization(date,task.department);
      const nextUse = candidates.length > 1 ? utilization(candidates[1],task.department) : Infinity;
      const capacity = currentCapacity(date,task.department);
      const available = Math.max(0,capacity-usedHours(date,task.department));
      const toNextLevel = Number.isFinite(nextUse) && nextUse > currentUse + 0.000001
        ? (nextUse-currentUse)*capacity
        : remaining/candidates.length;
      const balancedChunk = Math.min(remaining,available,Math.max(0.01,toNextLevel));
      const assigned = allocateOnDate(task,date,balancedChunk);
      if (assigned <= 0.000001) break;
      remaining -= assigned;
    }
    });
    if (remaining > 0.000001) addUnscheduled(task.department, remaining);
  });

  const unscheduled = [...unscheduledByDept.values()].reduce((sum,value)=>sum+value,0);
  schedulePlanCache = {
    ready:true, allocations, unscheduled, scheduledHours, weekendHours,
    unscheduledByDept, reasons:[...new Set(reasons)],
    taskCount:tasks.length
  };
  return schedulePlanCache;
}

function renderDailySchedule(date) {
  const body = document.querySelector("#schedule-table tbody");
  const summary = document.getElementById("schedule-summary");
  const note = document.getElementById("schedule-note");
  if (!body || !summary || !note) return;
  body.replaceChildren();
  summary.replaceChildren();

  const plan = schedulePickPackWork();
  if (!plan.ready) {
    note.textContent = plan.reasons.join(" ");
    return;
  }

  STAFF_DEPARTMENTS.forEach(department => {
    const allocation = plan.allocations.get(date + "|" + department);
    const required = allocation?.hours || 0;
    const capacity = currentCapacity(date, department);
    const remaining = capacity-required;

    let status = required === 0
      ? (capacity > 0 ? "No scheduled workload" : "No staff entered")
      : remaining >= -0.0001 ? "Within capacity" : "Capacity exceeded";

    const row = body.insertRow();
    [
      department,
      required.toFixed(2),
      capacity.toFixed(2),
      remaining >= 0 ? remaining.toFixed(2) + " available" : Math.abs(remaining).toFixed(2) + " over",
      status
    ].forEach(value => row.insertCell().textContent=value);
  });

  const cards = [
    ["SCHEDULED HOURS", plan.scheduledHours.toFixed(2)],
    ["UNSCHEDULED HOURS", plan.unscheduled.toFixed(2)],
    ["WEEKEND PLAN HOURS", plan.weekendHours.toFixed(2)],
    ["SLA TASKS IN PLAN", String(plan.taskCount)]
  ];
  cards.forEach(([label,value]) => {
    const card=document.createElement("div");
    card.className="schedule-stat";
    const small=document.createElement("small");
    const strong=document.createElement("strong");
    small.textContent=label;
    strong.textContent=value;
    card.append(small,strong);
    summary.append(card);
  });

  const weekendText = plan.weekendHours > 0.01
    ? " Weekend work is used only after eligible weekday capacity is exhausted."
    : " No weekend capacity is currently needed for scheduled SLA work.";
  const issueText = plan.reasons.length
    ? " Data needing attention: " + plan.reasons.slice(0,6).join(" ") 
    : "";
  note.textContent =
    "Summary metrics above cover the full loaded order plan; the table shows allocations for the selected date. Work is scheduled between its Start Date and its SLA deadline. The optimizer prioritizes weekdays, then balances work toward the least-utilized eligible days. " +
    weekendText.trim() + issueText +
    (plan.unscheduled > 0.01
      ? " " + plan.unscheduled.toFixed(2) + " labor hours could not be placed within the available capacity and date constraints."
      : " All labor hours with valid UPH and date information fit within the current schedule.");
}

function alignDashboardDateWithAvailableWork() {
  const input = document.getElementById("analysis-date");
  if (!input) return;
  const rows = allWorkbookRowsAsObjects("salesOrders").filter(row => !isCancelledOrder(row));
  const availableDates = [...new Set(rows
    .map(row => dateKey(valueFrom(row, "Start Date")))
    .filter(Boolean))].sort();
  if (!availableDates.length) return;
  // Keep the user's selected date when it actually has work.
  if (input.value && rows.some(row => dateKey(valueFrom(row, "Start Date")) === input.value)) return;
  const today = localDateKey(new Date());
  const nextDate = availableDates.find(date => date >= today);
  // Prefer the next scheduled work date; if all work is historical, show the latest work date.
  input.value = nextDate || availableDates[availableDates.length - 1];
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
  alignDashboardDateWithAvailableWork();
  updateDailyDashboard();
  // Keep the weekly report in sync when imports finish restoring or change
  // while the user is already viewing the Weekly Workload page.
  renderWeeklyWorkload();
  // Heavy report pages are rendered only when opened.
  dataPageNeedsRender = true;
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
  const previewBatchSize = 200;
  let previewOffset = 0;
  document.getElementById("import-preview-caption").textContent = `Showing rows as you scroll · ${records.length.toLocaleString()} total rows · ${workbook.fileName}. All rows remain available for calculations.`;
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
  const previewWrap = table.closest(".table-wrap");
  const appendPreviewRows = () => {
    const end = Math.min(records.length, previewOffset + previewBatchSize);
    for (; previewOffset < end; previewOffset++) {
      const record = records[previewOffset];
      const tr = tbody.insertRow();
      headers.forEach((_, index) => {
        const td = tr.insertCell();
        td.textContent = String(record[index] ?? "");
      });
    }
  };
  appendPreviewRows();
  if (previewWrap) {
    previewWrap.onscroll = () => {
      if (previewWrap.scrollTop + previewWrap.clientHeight >= previewWrap.scrollHeight - 100) appendPreviewRows();
    };
  }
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
  workbook.recordCount = allWorkbookRowsAsObjects(importKey).length;
  card.querySelector(".import-records").textContent = `${workbook.recordCount.toLocaleString()} records across valid worksheets`;
  setImportMessage(card, missing.length
    ? `Workbook loaded · Missing columns: ${missing.join(", ")}`
    : "Workbook loaded · Required headers recognized", missing.length > 0);
  if (removeButton) removeButton.hidden = false;
  activePreview = { importKey, sheetName: selectedSheet };
  if (selectedSheet) renderPreview(importKey, selectedSheet);
  updateDashboard();
  if (importKey === "shiftSchedule") renderStaffPage();
}

function chooseSheet(importKey, requestedSheet, sourceWorkbook = importedWorkbooks[importKey]) {
  const workbook = sourceWorkbook;
  const definition = importDefinitions[importKey];
  if (!workbook) return;
  if (requestedSheet && workbook.sheets[requestedSheet]) return requestedSheet;

  // Prefer the configured sheet only when it actually contains the required headers.
  const preferred = definition.preferredSheet;
  if (preferred && workbook.sheets[preferred]
      && inspectSheet(workbook.sheets[preferred], definition.required).missing.length === 0) {
    return preferred;
  }

  // Otherwise select the first valid sheet; never silently accept an invalid first tab.
  return workbook.sheetNames.find(name =>
    inspectSheet(workbook.sheets[name], definition.required).missing.length === 0
  );
}

async function loadImportFile(importKey, file) {
  if (!file) return;
  const card = document.querySelector(`[data-import="${importKey}"]`);
  const fileInput = card.querySelector(".import-file-input");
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
    const parsed = readWorkbook(buffer);
    const sheets = {};
    parsed.SheetNames.forEach(name => {
      sheets[name] = XLSX.utils.sheet_to_json(parsed.Sheets[name], {
        header: 1,
        defval: "",
        raw: false
      });
    });
    const workbook = { fileName: file.name, sheetNames: parsed.SheetNames, sheets, recordCount: 0 };
    const selectedSheet = chooseSheet(importKey, undefined, workbook);
    const validation = selectedSheet
      ? inspectSheet(sheets[selectedSheet], importDefinitions[importKey].required)
      : { missing: importDefinitions[importKey].required, records: [] };
    if (!selectedSheet || validation.missing.length) {
      throw new Error("No worksheet contains all required columns: " + validation.missing.join(", "));
    }
    // Preserve the previous saved workbook unless the new one validates and saves.
    await saveWorkbook(importKey, file.name, buffer);
    importedWorkbooks[importKey] = workbook;
    invalidateAnalysisCaches();
    workbook.recordCount = allWorkbookRowsAsObjects(importKey).length;
    renderImportCard(importKey, workbook, selectedSheet);
    fileInput.value = "";
  } catch (error) {
    console.error(error);
    fileInput.value = "";
    setImportMessage(card, error.message || "Could not save or read this file. The previous saved workbook was kept.", true);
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
    workbook.recordCount = allWorkbookRowsAsObjects(importKey).length;
    card.querySelector(".import-records").textContent = `${workbook.recordCount.toLocaleString()} records across valid worksheets`;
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
