const MAX_FILE_SIZE = 100 * 1024 * 1024;
const ACCEPTED_EXTENSIONS = new Set(["xlsx", "xls", "csv", "tsv", "txt"]);
const PARQUET_WASM_URL = "https://cdn.jsdelivr.net/npm/parquet-wasm@0.6.1/esm/parquet_wasm_bg.wasm";

const fileInput = document.querySelector("#file-input");
const dropzone = document.querySelector("#dropzone");
const fileCard = document.querySelector("#file-card");
const fileName = document.querySelector("#file-name");
const fileMeta = document.querySelector("#file-meta");
const preview = document.querySelector("#preview");
const previewTitle = document.querySelector("#preview-title");
const previewTable = document.querySelector("#preview-table");
const previewNote = document.querySelector("#preview-note");
const rowCount = document.querySelector("#row-count");
const status = document.querySelector("#status");
const statusText = document.querySelector("#status-text");
const convertButton = document.querySelector("#convert-button");
const buttonLabel = document.querySelector("#button-label");
const buttonArrow = document.querySelector("#button-arrow");
const spinner = document.querySelector("#spinner");

let currentFile = null;
let currentData = null;
let xlsxPromise = null;
let parquetPromise = null;

fileInput.addEventListener("change", () => {
  const [file] = fileInput.files;
  if (file) void loadFile(file);
});

dropzone.addEventListener("keydown", (event) => {
  if (event.target !== dropzone || !["Enter", " "].includes(event.key)) return;
  event.preventDefault();
  fileInput.click();
});

for (const eventName of ["dragenter", "dragover"]) {
  dropzone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropzone.classList.add("is-dragging");
  });
}

for (const eventName of ["dragleave", "drop"]) {
  dropzone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropzone.classList.remove("is-dragging");
  });
}

dropzone.addEventListener("drop", (event) => {
  const [file] = event.dataTransfer?.files ?? [];
  if (file) void loadFile(file);
});

document.querySelector("#remove-file").addEventListener("click", () => {
  currentFile = null;
  currentData = null;
  fileInput.value = "";
  fileCard.hidden = true;
  preview.hidden = true;
  convertButton.disabled = true;
  setStatus("Tus archivos nunca salen de tu dispositivo.");
});

convertButton.addEventListener("click", () => {
  void convertFile();
});

function setStatus(message, kind = "") {
  statusText.textContent = message;
  status.classList.toggle("is-error", kind === "error");
  status.classList.toggle("is-success", kind === "success");
}

function getExtension(name) {
  return name.includes(".") ? name.split(".").pop().toLowerCase() : "";
}

function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  const units = ["KB", "MB", "GB"];
  let value = bytes / 1024;
  let unitIndex = 0;
  while (value >= 1024 && unitIndex < units.length - 1) {
    value /= 1024;
    unitIndex += 1;
  }
  return `${value.toLocaleString("es", { maximumFractionDigits: 1 })} ${units[unitIndex]}`;
}

async function loadFile(file) {
  const extension = getExtension(file.name);
  if (!ACCEPTED_EXTENSIONS.has(extension)) {
    setStatus("Formato no compatible. Elige un archivo Excel, CSV, TSV o TXT.", "error");
    return;
  }
  if (file.size > MAX_FILE_SIZE) {
    setStatus("El archivo supera el límite de 100 MB. Elige uno más pequeño.", "error");
    return;
  }

  setStatus("Leyendo y analizando el archivo…");
  convertButton.disabled = true;
  try {
    const parsed = extension === "xlsx" || extension === "xls"
      ? await parseExcel(file)
      : await parseDelimitedFile(file, extension);

    currentFile = file;
    currentData = parsed;
    fileName.textContent = file.name;
    fileMeta.textContent = `${formatBytes(file.size)} · ${parsed.rows.length.toLocaleString("es")} filas · ${parsed.headers.length} columnas${parsed.sheetName ? ` · Hoja: ${parsed.sheetName}` : ""}`;
    fileCard.hidden = false;
    renderPreview(parsed);
    preview.hidden = false;
    convertButton.disabled = false;
    setStatus("Archivo listo para convertir.");
  } catch (error) {
    console.error("No se pudo leer el archivo:", error);
    convertButton.disabled = !currentData;
    setStatus(error instanceof Error ? error.message : "No se pudo leer el archivo.", "error");
  }
}

async function parseExcel(file) {
  const XLSX = await loadXlsx();
  const workbook = XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: true });
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null, blankrows: false });
    if (matrix.length > 0) {
      return matrixToRecords(matrix, sheetName);
    }
  }
  throw new Error("El archivo Excel no contiene ninguna hoja con datos.");
}

async function loadXlsx() {
  if (!xlsxPromise) {
    xlsxPromise = new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
      script.onload = () => {
        if (window.XLSX) resolve(window.XLSX);
        else reject(new Error("No se pudo inicializar la librería para archivos Excel."));
      };
      script.onerror = () => reject(new Error("No se pudo cargar el lector Excel. Revisa tu conexión a internet e inténtalo de nuevo."));
      document.head.append(script);
    }).catch((error) => {
      xlsxPromise = null;
      throw error;
    });
  }
  return xlsxPromise;
}

async function parseDelimitedFile(file, extension) {
  const text = (await file.text()).replace(/^\uFEFF/, "");
  const delimiter = extension === "tsv" ? "\t" : detectDelimiter(text);
  if (extension === "txt" && delimiter === null) {
    const matrix = text.split(/\r\n|\n|\r/).filter((line) => line.length > 0).map((line) => [line]);
    return matrixToRecords(matrix);
  }
  return matrixToRecords(parseDelimitedText(text, delimiter));
}

function detectDelimiter(text) {
  const candidates = [",", ";", "\t", "|"];
  const sampleLine = text.split(/\r\n|\n|\r/, 1)[0] ?? "";
  const counts = candidates.map((delimiter) => {
    let count = 0;
    let quoted = false;
    for (let index = 0; index < sampleLine.length; index += 1) {
      if (sampleLine[index] === '"') {
        if (quoted && sampleLine[index + 1] === '"') index += 1;
        else quoted = !quoted;
      } else if (sampleLine[index] === delimiter && !quoted) {
        count += 1;
      }
    }
    return count;
  });
  const maxCount = Math.max(...counts);
  return maxCount === 0 ? null : candidates[counts.indexOf(maxCount)];
}

function parseDelimitedText(text, delimiter) {
  if (!text.trim()) throw new Error("El archivo está vacío.");
  const records = [];
  let row = [];
  let cell = "";
  let quoted = false;
  for (let index = 0; index < text.length; index += 1) {
    const character = text[index];
    if (character === '"') {
      if (quoted && text[index + 1] === '"') {
        cell += '"';
        index += 1;
      } else {
        quoted = !quoted;
      }
    } else if (character === delimiter && !quoted) {
      row.push(cell);
      cell = "";
    } else if ((character === "\n" || character === "\r") && !quoted) {
      if (character === "\r" && text[index + 1] === "\n") index += 1;
      row.push(cell);
      if (row.some((value) => value.trim() !== "")) records.push(row);
      row = [];
      cell = "";
    } else {
      cell += character;
    }
  }
  if (quoted) throw new Error("El archivo contiene un campo de texto entre comillas sin cerrar.");
  row.push(cell);
  if (row.some((value) => value.trim() !== "")) records.push(row);
  return records;
}

function matrixToRecords(matrix, sheetName = "") {
  const nonEmptyRows = matrix.filter((row) => Array.isArray(row) && row.some((value) => value !== null && value !== undefined && String(value).trim() !== ""));
  if (nonEmptyRows.length < 2) throw new Error("No se encontraron encabezados y filas de datos en el archivo.");

  const rawHeaders = nonEmptyRows[0];
  const usedHeaders = new Set();
  const headers = rawHeaders.map((header, index) => {
    const baseName = String(header ?? "").trim() || `Columna ${index + 1}`;
    let uniqueName = baseName;
    let suffix = 2;
    while (usedHeaders.has(uniqueName)) {
      uniqueName = `${baseName}_${suffix}`;
      suffix += 1;
    }
    usedHeaders.add(uniqueName);
    return uniqueName;
  });
  const rows = nonEmptyRows.slice(1).map((values) => {
    const row = Object.create(null);
    for (let index = 0; index < headers.length; index += 1) {
      const value = values[index] ?? null;
      row[headers[index]] = value instanceof Date && !Number.isNaN(value.valueOf())
        ? value.toISOString()
        : value === "" ? null : value;
    }
    return row;
  });
  if (rows.length === 0) throw new Error("El archivo no contiene filas para convertir.");
  inferColumnTypes(rows, headers);
  return { headers, rows, sheetName };
}

function inferColumnTypes(rows, headers) {
  for (const header of headers) {
    const values = rows.map((row) => row[header]).filter((value) => value !== null && value !== undefined && value !== "");
    if (values.length === 0) {
      for (const row of rows) row[header] = "";
      continue;
    }

    if (values.every((value) => typeof value === "boolean" || (typeof value === "string" && /^(true|false)$/i.test(value)))) {
      for (const row of rows) {
        if (row[header] !== null && row[header] !== undefined && row[header] !== "") row[header] = row[header] === true || String(row[header]).toLowerCase() === "true";
      }
      continue;
    }

    if (values.every((value) => typeof value === "number" || (typeof value === "string" && /^[-+]?(?:(?:0|[1-9]\d*)(?:\.\d*)?|\.\d+)(?:e[-+]?\d+)?$/i.test(value.trim())))) {
      const numbers = values.map(Number);
      if (numbers.every(Number.isFinite) && values.every((value, index) => !Number.isInteger(numbers[index]) || Number.isSafeInteger(numbers[index]))) {
        for (const row of rows) {
          if (row[header] !== null && row[header] !== undefined && row[header] !== "") row[header] = Number(row[header]);
        }
        continue;
      }
    }

    for (const row of rows) {
      if (row[header] !== null && row[header] !== undefined && row[header] !== "") row[header] = String(row[header]);
    }
  }
}

function renderPreview(data) {
  previewTitle.textContent = data.sheetName ? `Datos detectados · ${data.sheetName}` : "Datos detectados";
  rowCount.textContent = `${data.rows.length.toLocaleString("es")} filas · ${data.headers.length} columnas`;
  previewTable.replaceChildren();

  const head = document.createElement("thead");
  const headerRow = document.createElement("tr");
  for (const header of data.headers) {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = header;
    headerRow.append(cell);
  }
  head.append(headerRow);
  previewTable.append(head);

  const body = document.createElement("tbody");
  for (const row of data.rows.slice(0, 5)) {
    const tableRow = document.createElement("tr");
    for (const header of data.headers) {
      const cell = document.createElement("td");
      cell.textContent = row[header] === null || row[header] === undefined ? "—" : String(row[header]);
      tableRow.append(cell);
    }
    body.append(tableRow);
  }
  previewTable.append(body);
  previewNote.textContent = data.rows.length > 5 ? `Mostrando 5 de ${data.rows.length.toLocaleString("es")} filas.` : "Se convertirán todas las filas del archivo.";
}

async function loadParquet() {
  if (!parquetPromise) {
    parquetPromise = Promise.all([
      import("https://esm.sh/apache-arrow@18.1.0"),
      import("https://cdn.jsdelivr.net/npm/parquet-wasm@0.6.1/esm/+esm"),
    ]).then(async ([arrow, parquet]) => {
      await parquet.default(PARQUET_WASM_URL);
      return { arrow, parquet };
    }).catch((error) => {
      parquetPromise = null;
      throw error;
    });
  }
  return parquetPromise;
}

async function convertFile() {
  if (!currentFile || !currentData) return;
  setBusy(true);
  setStatus("Preparando el archivo Parquet…");
  try {
    const { arrow, parquet } = await loadParquet();
    const arrowTable = arrow.tableFromJSON(currentData.rows);
    const wasmTable = parquet.Table.fromIPCStream(arrow.tableToIPC(arrowTable, "stream"));
    const writerProperties = new parquet.WriterPropertiesBuilder()
      .setCompression(parquet.Compression.ZSTD)
      .build();
    const output = parquet.writeParquet(wasmTable, writerProperties);
    const blob = new Blob([output], { type: "application/vnd.apache.parquet" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `${currentFile.name.replace(/\.[^.]+$/, "") || "datos"}.parquet`;
    document.body.append(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    setStatus(`¡Listo! Se descargó ${link.download}.`, "success");
  } catch (error) {
    console.error("No se pudo convertir a Parquet:", error);
    setStatus(error instanceof Error ? error.message : "Ocurrió un error al convertir el archivo.", "error");
  } finally {
    setBusy(false);
  }
}

function setBusy(isBusy) {
  convertButton.disabled = isBusy || !currentData;
  buttonLabel.textContent = isBusy ? "Convirtiendo…" : "Convertir a Parquet";
  buttonArrow.hidden = isBusy;
  spinner.hidden = !isBusy;
}
