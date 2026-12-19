const fileInput = document.getElementById("file-input");
const dropZone = document.getElementById("drop-zone");
const sheetSelect = document.getElementById("sheet-select");
const importMessage = document.getElementById("import-message");
let workbookData = null;

// Simple client-side page navigation. The URL hash makes sections linkable.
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

  const titles = {
    overview: "Dashboard",
    data: "Data Center",
    validation: "Data Validation",
    analysis: "Labor Analysis",
    staffing: "Staffing Planner",
    ai: "AI Intelligence",
    forecast: "Forecasting",
    reports: "Reports"
  };
  document.getElementById("page-title").textContent = titles[target];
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

function setMessage(message, isError = false) {
  if (!importMessage) return;
  importMessage.textContent = message;
  importMessage.style.color = isError ? "#b34e32" : "";
}

function showSheet(sheetName) {
  if (!workbookData || !workbookData.sheets[sheetName]) return;
  const rows = workbookData.sheets[sheetName];
  const headers = rows.length ? rows[0].map((value, index) => String(value ?? "").trim() || `Column ${index + 1}`) : [];
  const bodyRows = rows.slice(1).filter(row => row.some(cell => cell !== null && cell !== ""));
  document.getElementById("row-count").textContent = bodyRows.length.toLocaleString();
  document.getElementById("column-count").textContent = headers.length.toLocaleString();
  document.getElementById("data-row-count").textContent = bodyRows.length.toLocaleString();
  document.getElementById("data-column-count").textContent = headers.length.toLocaleString();
  document.getElementById("preview-count").textContent = `${bodyRows.length.toLocaleString()} records`;
  document.getElementById("preview-caption").textContent = `Showing a sample from “${sheetName}”.`;
  document.getElementById("mapping-status").textContent = headers.length ? "Ready to map" : "No headers";

  const table = document.getElementById("preview-table");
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
    th.textContent = header;
    headerRow.appendChild(th);
  });

  const tbody = table.createTBody();
  bodyRows.slice(0, 10).forEach(dataRow => {
    const tr = tbody.insertRow();
    headers.forEach((_, index) => {
      const td = tr.insertCell();
      td.textContent = String(dataRow[index] ?? "");
    });
  });
  if (!bodyRows.length) {
    const row = tbody.insertRow();
    const cell = row.insertCell();
    cell.colSpan = headers.length;
    cell.className = "empty-state";
    cell.textContent = "No data rows found beneath the first row.";
  }
}

async function loadFile(file) {
  if (!file) return;
  const extension = file.name.split(".").pop().toLowerCase();
  if (!["xlsx", "xls", "csv"].includes(extension)) {
    setMessage("Please choose an Excel workbook (.xlsx or .xls) or a CSV file.", true);
    return;
  }
  if (typeof XLSX === "undefined") {
    setMessage("The spreadsheet reader did not load. Check your internet connection and refresh the page.", true);
    return;
  }

  try {
    setMessage("Reading workbook locally…");
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
    const sheets = {};
    workbook.SheetNames.forEach(name => {
      sheets[name] = XLSX.utils.sheet_to_json(workbook.Sheets[name], {
        header: 1,
        defval: "",
        raw: false
      });
    });
    workbookData = { name: file.name, sheets };

    document.getElementById("file-status").textContent = "Workbook loaded";
    document.getElementById("file-detail").textContent = file.name;
    document.getElementById("sheet-count").textContent = workbook.SheetNames.length;

    sheetSelect.replaceChildren();
    workbook.SheetNames.forEach(name => {
      const option = document.createElement("option");
      option.value = name;
      option.textContent = name;
      sheetSelect.appendChild(option);
    });
    sheetSelect.disabled = false;
    showSheet(workbook.SheetNames[0]);
    setMessage(`Successfully read “${file.name}”. Choose a worksheet to preview its data.`);
  } catch (error) {
    console.error(error);
    setMessage("We couldn't read that file. Check that it is a valid Excel or CSV workbook.", true);
  }
}

if (fileInput) fileInput.addEventListener("change", event => loadFile(event.target.files[0]));
if (sheetSelect) sheetSelect.addEventListener("change", event => showSheet(event.target.value));

if (dropZone) {
  ["dragenter", "dragover"].forEach(eventName => dropZone.addEventListener(eventName, event => {
    event.preventDefault();
    dropZone.classList.add("dragover");
  }));
  ["dragleave", "drop"].forEach(eventName => dropZone.addEventListener(eventName, event => {
    event.preventDefault();
    dropZone.classList.remove("dragover");
  }));
  dropZone.addEventListener("drop", event => loadFile(event.dataTransfer.files[0]));
}
