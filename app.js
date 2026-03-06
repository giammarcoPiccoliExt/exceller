const fileInput = document.getElementById("fileInput");
const sheetSelect = document.getElementById("sheetSelect");
const dataTable = document.getElementById("dataTable");
const statusEl = document.getElementById("status");
const downloadXlsxBtn = document.getElementById("downloadXlsxBtn");

let workbook = null;
let uploadedFileName = "output.xlsx";
let currentSheetName = "";
let currentHeaderRowIndex = -1;
let currentColumnIndexes = [];
let currentHeaders = [];
let currentRows = [];

fileInput.addEventListener("change", handleFileUpload);
sheetSelect.addEventListener("change", () => {
  if (!workbook || !sheetSelect.value) return;
  loadSheet(sheetSelect.value);
});
downloadXlsxBtn.addEventListener("click", downloadCurrentTableAsXlsx);

function handleFileUpload(event) {
  const file = event.target.files?.[0];
  if (!file) return;
  uploadedFileName = file.name;

  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const data = new Uint8Array(e.target.result);
      workbook = XLSX.read(data, { type: "array" });
      populateSheets(workbook.SheetNames);
      statusEl.textContent = `Loaded: ${file.name}. Select a sheet.`;
    } catch (error) {
      statusEl.textContent = "Could not read the file. Make sure it is a valid Excel file.";
      sheetSelect.disabled = true;
      downloadXlsxBtn.disabled = true;
      dataTable.innerHTML = "";
      console.error(error);
    }
  };

  reader.onerror = () => {
    statusEl.textContent = "Failed to read file.";
  };

  reader.readAsArrayBuffer(file);
}

function populateSheets(sheetNames) {
  sheetSelect.innerHTML = "";

  const placeholder = document.createElement("option");
  placeholder.value = "";
  placeholder.textContent = "Select a sheet";
  sheetSelect.appendChild(placeholder);

  sheetNames.forEach((name, index) => {
    const option = document.createElement("option");
    option.value = name;
    option.textContent = name;
    if (index === 0) option.selected = true;
    sheetSelect.appendChild(option);
  });

  sheetSelect.disabled = false;
  loadSheet(sheetNames[0]);
}

function loadSheet(sheetName) {
  currentSheetName = sheetName;
  const sheet = workbook.Sheets[sheetName];
  const ref = sheet["!ref"];

  if (!ref) {
    currentHeaders = [];
    currentRows = [];
    currentHeaderRowIndex = -1;
    currentColumnIndexes = [];
    dataTable.innerHTML = "";
    statusEl.textContent = `Sheet "${sheetName}" has no written rows.`;
    downloadXlsxBtn.disabled = true;
    return;
  }

  const range = XLSX.utils.decode_range(ref);
  const writtenRowIndexes = [];

  for (let row = range.s.r; row <= range.e.r; row += 1) {
    let hasData = false;
    for (let col = range.s.c; col <= range.e.c; col += 1) {
      const cellAddress = XLSX.utils.encode_cell({ r: row, c: col });
      const cell = sheet[cellAddress];
      if (!cell) continue;

      if (cell.f || String(cell.v ?? "").trim() !== "") {
        hasData = true;
        break;
      }
    }
    if (hasData) writtenRowIndexes.push(row);
  }

  if (writtenRowIndexes.length === 0) {
    currentHeaders = [];
    currentRows = [];
    currentHeaderRowIndex = -1;
    currentColumnIndexes = [];
    dataTable.innerHTML = "";
    statusEl.textContent = `Sheet "${sheetName}" has no written rows.`;
    downloadXlsxBtn.disabled = true;
    return;
  }

  currentHeaderRowIndex = writtenRowIndexes[0];
  currentColumnIndexes = [];
  for (let col = range.s.c; col <= range.e.c; col += 1) {
    currentColumnIndexes.push(col);
  }

  const headerValues = currentColumnIndexes.map((colIndex, index) => {
    const cell = sheet[XLSX.utils.encode_cell({ r: currentHeaderRowIndex, c: colIndex })];
    const text = String(getCellDisplayValue(cell)).trim();
    return text || `Column ${index + 1}`;
  });
  currentHeaders = headerValues;

  currentRows = writtenRowIndexes.slice(1).map((rowIndex) => {
    const originalCells = [];
    const values = currentColumnIndexes.map((colIndex) => {
      const cell = sheet[XLSX.utils.encode_cell({ r: rowIndex, c: colIndex })];
      const displayValue = getCellDisplayValue(cell);
      originalCells.push({
        hasFormula: Boolean(cell?.f),
        formula: cell?.f ?? "",
        originalDisplay: displayValue,
      });
      return displayValue;
    });

    return {
      sourceRowIndex: rowIndex,
      values,
      originalCells,
      numericValue: "",
    };
  });

  renderTable();
  downloadXlsxBtn.disabled = false;
  statusEl.textContent = `Sheet "${sheetName}": ${currentRows.length} written row(s) loaded.`;
}

function renderTable() {
  dataTable.innerHTML = "";

  if (currentHeaders.length === 0) return;

  const thead = document.createElement("thead");
  const headerTr = document.createElement("tr");

  currentHeaders.forEach((header) => {
    const th = document.createElement("th");
    th.textContent = header;
    headerTr.appendChild(th);
  });

  const numericTh = document.createElement("th");
  numericTh.textContent = "Numeric Value";
  headerTr.appendChild(numericTh);

  thead.appendChild(headerTr);
  dataTable.appendChild(thead);

  const tbody = document.createElement("tbody");

  currentRows.forEach((row, rowIndex) => {
    const tr = document.createElement("tr");

    row.values.forEach((value, colIndex) => {
      const td = document.createElement("td");
      const input = document.createElement("input");
      input.type = "text";
      input.value = value;
      input.addEventListener("input", (e) => {
        currentRows[rowIndex].values[colIndex] = e.target.value;
      });
      td.appendChild(input);
      tr.appendChild(td);
    });

    const numericTd = document.createElement("td");
    numericTd.className = "numeric";
    const numericInput = document.createElement("input");
    numericInput.type = "number";
    numericInput.step = "any";
    numericInput.value = row.numericValue;
    numericInput.placeholder = "0";
    numericInput.addEventListener("input", (e) => {
      currentRows[rowIndex].numericValue = e.target.value;
    });
    numericTd.appendChild(numericInput);
    tr.appendChild(numericTd);

    tbody.appendChild(tr);
  });

  dataTable.appendChild(tbody);
}

function downloadCurrentTableAsXlsx() {
  if (currentHeaders.length === 0 || !currentSheetName) return;

  const clonedData = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
  const outputWorkbook = XLSX.read(clonedData, { type: "array" });
  const outputSheet = outputWorkbook.Sheets[currentSheetName];

  const numericColIndex = currentColumnIndexes[currentColumnIndexes.length - 1] + 1;

  setSheetCell(outputSheet, currentHeaderRowIndex, numericColIndex, {
    t: "s",
    v: "Numeric Value",
  });

  currentRows.forEach((row) => {
    row.values.forEach((editedValue, colPos) => {
      const colIndex = currentColumnIndexes[colPos];
      const original = row.originalCells[colPos];

      if (original.hasFormula && editedValue === original.originalDisplay) {
        return;
      }

      const cellObject = toEditableCellObject(editedValue);
      setSheetCell(outputSheet, row.sourceRowIndex, colIndex, cellObject);
    });

    const numericInput = String(row.numericValue ?? "").trim();
    if (numericInput === "") {
      clearSheetCell(outputSheet, row.sourceRowIndex, numericColIndex);
    } else {
      setSheetCell(outputSheet, row.sourceRowIndex, numericColIndex, {
        t: "n",
        v: Number(numericInput),
      });
    }
  });

  updateSheetRef(outputSheet, currentHeaderRowIndex, numericColIndex, currentRows);

  const outputName = buildOutputFileName(uploadedFileName);
  XLSX.writeFile(outputWorkbook, outputName);
  statusEl.textContent = `Downloaded: ${outputName}`;
}

function getCellDisplayValue(cell) {
  if (!cell) return "";
  if (cell.w !== undefined && cell.w !== null) return String(cell.w);
  if (cell.v !== undefined && cell.v !== null) return String(cell.v);
  if (cell.f) return `=${cell.f}`;
  return "";
}

function toEditableCellObject(editedValue) {
  const text = String(editedValue ?? "");
  if (text.trim() === "") {
    return { t: "s", v: "" };
  }

  if (text.startsWith("=") && text.length > 1) {
    return { t: "n", f: text.slice(1) };
  }

  const numeric = Number(text);
  if (!Number.isNaN(numeric) && text.trim() !== "") {
    return { t: "n", v: numeric };
  }

  return { t: "s", v: text };
}

function setSheetCell(sheet, rowIndex, colIndex, cellObject) {
  const addr = XLSX.utils.encode_cell({ r: rowIndex, c: colIndex });
  sheet[addr] = cellObject;
}

function clearSheetCell(sheet, rowIndex, colIndex) {
  const addr = XLSX.utils.encode_cell({ r: rowIndex, c: colIndex });
  delete sheet[addr];
}

function updateSheetRef(sheet, headerRowIndex, numericColIndex, rows) {
  const currentRef = sheet["!ref"] || XLSX.utils.encode_range({
    s: { r: headerRowIndex, c: 0 },
    e: { r: headerRowIndex, c: numericColIndex },
  });
  const range = XLSX.utils.decode_range(currentRef);

  range.s.r = Math.min(range.s.r, headerRowIndex);
  range.s.c = Math.min(range.s.c, 0);
  range.e.c = Math.max(range.e.c, numericColIndex);

  const maxRow = rows.reduce((max, row) => Math.max(max, row.sourceRowIndex), headerRowIndex);
  range.e.r = Math.max(range.e.r, maxRow);

  sheet["!ref"] = XLSX.utils.encode_range(range);
}

function buildOutputFileName(originalFileName) {
  const dotIndex = originalFileName.lastIndexOf(".");
  const base = dotIndex > 0 ? originalFileName.slice(0, dotIndex) : originalFileName;
  return `${base}_edited.xlsx`;
}