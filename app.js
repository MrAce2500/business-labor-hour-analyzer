const fileInput = document.getElementById("file-input");
const dropZone = document.getElementById("drop-zone");
const sheetSelect = document.getElementById("sheet-select");
const importMessage = document.getElementById("import-message");
let workbookData = null;

function setMessage(message, isError = false) {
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
  document.getElementById("preview-count").textContent = `${bodyRows.length.toLocaleString()} records`;
  document.getElementById("preview-caption").textContent = `Showing a sample from “${sheetName}”.`;
  document.getElementById("mapping-status").textContent = headers.length ? "Ready to map" : "No headers";
  const table = document.getElementById("preview-table");
  table.replaceChildren();
  if (!headers.length) {
    const row = table.insertRow();
    const cell = row.insertCell();
    cell.colSpan = 1;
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
      const value = dataRow[index];
      td.textContent = value instanceof Date ? value.toLocaleDateString() : String(value ?? "");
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

fileInput.addEventListener("change", event => loadFile(event.target.files[0]));
sheetSelect.addEventListener("change", event => showSheet(event.target.value));

["dragenter", "dragover"].forEach(eventName => dropZone.addEventListener(eventName, event => {
  event.preventDefault();
  dropZone.classList.add("dragover");
}));
["dragleave", "drop"].forEach(eventName => dropZone.addEventListener(eventName, event => {
  event.preventDefault();
  dropZone.classList.remove("dragover");
}));
dropZone.addEventListener("drop", event => loadFile(event.dataTransfer.files[0]));
