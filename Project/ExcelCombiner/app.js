const fileInput = document.getElementById("fileInput");
    const dropzone = document.getElementById("dropzone");
    const combineButton = document.getElementById("combineButton");
    const clearButton = document.getElementById("clearButton");
    const outputName = document.getElementById("outputName");
    const worksheetSelect = document.getElementById("worksheetSelect");
    const itemColumn = document.getElementById("itemColumn");
    const quantityColumn = document.getElementById("quantityColumn");
    const revenueColumn = document.getElementById("revenueColumn");
    const statusEl = document.getElementById("status");
    const fileList = document.getElementById("fileList");
    const preview = document.getElementById("preview");
    const fileCount = document.getElementById("fileCount");
    const rowCount = document.getElementById("rowCount");
    const duplicateCount = document.getElementById("duplicateCount");

    let selectedFiles = [];
    let workbookInfoCache = new Map();
    let previewRequestId = 0;
    let worksheetRequestId = 0;

    function isExcelFile(file) {
      const name = file.name.toLowerCase();
      return name.endsWith(".xlsx") &&
        !name.startsWith("~$") &&
        !name.startsWith("combined_output") &&
        !name.startsWith("combined_ouput");
    }

    function setStatus(message, isError = false) {
      statusEl.textContent = message;
      statusEl.classList.toggle("error", isError);
    }

    function hasWorksheetChoice() {
      return selectedFiles.length > 0 && worksheetSelect.value !== "";
    }

    function updateControls() {
      clearButton.disabled = selectedFiles.length === 0;
      combineButton.disabled = !hasWorksheetChoice();
    }

    function renderSelectedFiles() {
      fileCount.textContent = selectedFiles.length;
      rowCount.textContent = "0";
      duplicateCount.textContent = "0";
      updateControls();
      worksheetSelect.disabled = selectedFiles.length === 0;
      preview.innerHTML = "";

      fileList.innerHTML = selectedFiles.map((file) => {
        const kb = Math.max(1, Math.round(file.size / 1024));
        const displayName = file.webkitRelativePath || file.name;
        return `<div class="file-row"><strong>${escapeHtml(displayName)}</strong><span>${kb.toLocaleString()} KB</span></div>`;
      }).join("");

      if (selectedFiles.length) {
        setStatus(`${selectedFiles.length} Excel file${selectedFiles.length === 1 ? "" : "s"} selected. Choose a worksheet to preview and combine.`);
      } else {
        setStatus("Select `.xlsx` files to begin.");
      }
    }

    function escapeHtml(value) {
      return value.replace(/[&<>"']/g, (char) => ({
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        '"': "&quot;",
        "'": "&#39;"
      })[char]);
    }

    function formatCellValue(value) {
      if (value instanceof Date) {
        return value.toLocaleDateString();
      }
      if (value === undefined || value === null) {
        return "";
      }
      return String(value);
    }

    function normalizeRowValue(value) {
      if (value instanceof Date) {
        return value.toISOString();
      }
      if (value === undefined || value === null) {
        return "";
      }
      return String(value).trim();
    }

    function normalizeKey(value) {
      return normalizeRowValue(value).toLowerCase();
    }

    function toNumber(value) {
      if (typeof value === "number") {
        return Number.isFinite(value) ? value : 0;
      }

      const cleaned = String(value ?? "")
        .replace(/[$,%\s,]/g, "")
        .replace(/^\((.*)\)$/, "-$1");
      const parsed = Number(cleaned);
      return Number.isFinite(parsed) ? parsed : 0;
    }

    function columnLetterToIndex(columnLetter) {
      const letters = columnLetter.trim().toUpperCase();
      if (!/^[A-Z]+$/.test(letters)) {
        return -1;
      }

      return letters.split("").reduce((total, letter) => (
        total * 26 + letter.charCodeAt(0) - 64
      ), 0) - 1;
    }

    function getHeaderByColumn(headers, columnLetter, columnName) {
      const index = columnLetterToIndex(columnLetter);
      if (index < 0 || index >= headers.length) {
        throw new Error(`${columnName} column ${columnLetter.toUpperCase()} was not found in the workbook.`);
      }
      return headers[index];
    }

    function getCombineMode() {
      return document.querySelector('input[name="combineMode"]:checked').value;
    }

    function uniqueHeader(headers, baseName) {
      if (!headers.includes(baseName)) {
        return baseName;
      }

      let counter = 2;
      while (headers.includes(`${baseName} ${counter}`)) {
        counter += 1;
      }
      return `${baseName} ${counter}`;
    }

    function makeFileName(value) {
      const cleaned = value.trim() || "combined_output.xlsx";
      return cleaned.toLowerCase().endsWith(".xlsx") ? cleaned : `${cleaned}.xlsx`;
    }

    function getFileCacheKey(file) {
      return [
        file.webkitRelativePath || file.name,
        file.size,
        file.lastModified
      ].join("|");
    }

    async function getWorkbookInfo(file) {
      const key = getFileCacheKey(file);
      if (!workbookInfoCache.has(key)) {
        const buffer = await file.arrayBuffer();
        workbookInfoCache.set(key, XLSX.read(buffer, {
          type: "array",
          bookSheets: true
        }));
      }
      return workbookInfoCache.get(key);
    }

    async function getWorkbookForSheet(file, sheetName, sheetRows) {
      const buffer = await file.arrayBuffer();
      return XLSX.read(buffer, {
        type: "array",
        cellDates: true,
        sheets: sheetName,
        sheetRows
      });
    }

    function getSelectedSheetName(file, workbookInfo) {
      if (!worksheetSelect.value) {
        return null;
      }

      if (worksheetSelect.value === "__first__") {
        return workbookInfo.SheetNames[0];
      }

      if (!workbookInfo.SheetNames.includes(worksheetSelect.value)) {
        throw new Error(`Worksheet "${worksheetSelect.value}" was not found in ${file.name}.`);
      }

      return worksheetSelect.value;
    }

    // Bound browser-memory consumption before reading workbook contents.
    const MAX_FILES = 500;
    const MAX_FILE_BYTES = 50 * 1024 * 1024;
    const MAX_TOTAL_BYTES = 250 * 1024 * 1024;
    const MAX_RANGE_CELLS = 5000000;

    function checkSheetRange(sheet) {
      const ref = sheet?.["!fullref"] || sheet?.["!ref"];
      if (!ref) return;
      const range = XLSX.utils.decode_range(ref);
      const cells = (range.e.r - range.s.r + 1) * (range.e.c - range.s.c + 1);
      if (!Number.isSafeInteger(cells) || cells < 1 || cells > MAX_RANGE_CELLS) {
        throw new Error("Worksheet is too large or has an excessive used range. Split it into smaller files.");
      }
    }

    function pickFiles(fileListValue) {
      const incoming = Array.from(fileListValue).filter(isExcelFile);
      if (incoming.length > MAX_FILES || incoming.some(file => file.size > MAX_FILE_BYTES)
          || incoming.reduce((sum, file) => sum + file.size, 0) > MAX_TOTAL_BYTES) {
        setStatus("Select at most 500 Excel files, up to 50 MB each and 250 MB total.", true);
        return;
      }
      workbookInfoCache = new Map();
      selectedFiles = Array.from(fileListValue)
        .filter(isExcelFile)
        .sort((a, b) => {
          const aName = a.webkitRelativePath || a.name;
          const bName = b.webkitRelativePath || b.name;
          return aName.localeCompare(bName);
        });
      renderSelectedFiles();
      renderWorksheetOptions();
      renderPreview();
    }

    async function renderWorksheetOptions() {
      const requestId = worksheetRequestId + 1;
      worksheetRequestId = requestId;
      const previousValue = worksheetSelect.value;

      worksheetSelect.innerHTML = '<option value="">Choose a worksheet...</option><option value="__first__">First worksheet in each file</option>';

      if (!selectedFiles.length) {
        worksheetSelect.disabled = true;
        updateControls();
        return;
      }

      worksheetSelect.disabled = true;

      try {
        const sheetNames = new Set();
        for (const file of selectedFiles) {
          const workbookInfo = await getWorkbookInfo(file);
          workbookInfo.SheetNames.forEach((sheetName) => sheetNames.add(sheetName));
        }

        if (requestId !== worksheetRequestId) {
          return;
        }

        Array.from(sheetNames).sort().forEach((sheetName) => {
          const option = document.createElement("option");
          option.value = sheetName;
          option.textContent = sheetName;
          worksheetSelect.appendChild(option);
        });

        if (Array.from(worksheetSelect.options).some((option) => option.value === previousValue)) {
          worksheetSelect.value = previousValue;
        }

        worksheetSelect.disabled = false;
        updateControls();
      } catch (error) {
        console.error(error);
        setStatus(`Could not read worksheet names: ${error.message}`, true);
      }
    }

    async function getWorkbookPreview(file) {
      const workbookInfo = await getWorkbookInfo(file);
      const sheetName = getSelectedSheetName(file, workbookInfo);
      if (!sheetName) {
        return {
          fileName: file.webkitRelativePath || file.name,
          sheetName: "No sheets",
          rows: []
        };
      }

      const workbook = await getWorkbookForSheet(file, sheetName, 6);
      const sheet = workbook.Sheets[sheetName];
      checkSheetRange(sheet);
      const rows = XLSX.utils.sheet_to_json(sheet, {
        header: 1,
        defval: "",
        blankrows: false
      }).slice(0, 6);

      return {
        fileName: file.webkitRelativePath || file.name,
        sheetName,
        rows
      };
    }

    function renderPreviewCard(previewData) {
      const columnCount = Math.max(...previewData.rows.map((row) => row.length), 0);
      const headers = previewData.rows[0] || [];
      const sampleRows = previewData.rows.slice(1);

      if (!columnCount) {
        return `
          <div class="preview-card">
            <div class="preview-title">
              <strong>${escapeHtml(previewData.fileName)}</strong>
              <span>${escapeHtml(previewData.sheetName)}</span>
            </div>
            <div class="status">No preview rows found.</div>
          </div>
        `;
      }

      const headerHtml = Array.from({ length: columnCount }, (_, index) => {
        const columnLetter = XLSX.utils.encode_col(index);
        const value = formatCellValue(headers[index]) || `(Column ${columnLetter})`;
        return `<th>${escapeHtml(columnLetter)}: ${escapeHtml(value)}</th>`;
      }).join("");

      const bodyHtml = sampleRows.map((row) => {
        const cells = Array.from({ length: columnCount }, (_, index) => (
          `<td title="${escapeHtml(formatCellValue(row[index]))}">${escapeHtml(formatCellValue(row[index]))}</td>`
        )).join("");
        return `<tr>${cells}</tr>`;
      }).join("");

      return `
        <div class="preview-card">
          <div class="preview-title">
            <strong>${escapeHtml(previewData.fileName)}</strong>
            <span>${escapeHtml(previewData.sheetName)}</span>
          </div>
          <div class="table-wrap">
            <table>
              <thead><tr>${headerHtml}</tr></thead>
              <tbody>${bodyHtml || `<tr><td colspan="${columnCount}">No sample rows found.</td></tr>`}</tbody>
            </table>
          </div>
        </div>
      `;
    }

    async function renderPreview() {
      const requestId = previewRequestId + 1;
      previewRequestId = requestId;

      if (!selectedFiles.length) {
        preview.innerHTML = "";
        return;
      }

      if (!hasWorksheetChoice()) {
        preview.innerHTML = '<div class="status">Choose a worksheet to load the header and sample row preview.</div>';
        return;
      }

      preview.innerHTML = '<div class="status">Loading header and sample row preview for all selected files...</div>';

      try {
        const previews = [];
        for (const file of selectedFiles) previews.push(await getWorkbookPreview(file));

        if (requestId !== previewRequestId) {
          return;
        }

        preview.innerHTML = previews.map(renderPreviewCard).join("");
      } catch (error) {
        console.error(error);
        if (requestId === previewRequestId) {
          preview.innerHTML = "";
          setStatus(`Could not preview files: ${error.message}`, true);
        }
      }
    }

    async function readWorkbookRows(file) {
      const workbookInfo = await getWorkbookInfo(file);
      const sheetName = getSelectedSheetName(file, workbookInfo);
      if (!sheetName) {
        return [];
      }

      const workbook = await getWorkbookForSheet(file, sheetName);
      const sheet = workbook.Sheets[sheetName];
      checkSheetRange(sheet);
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
      return rows.map((row) => ({
        ...row,
        "Source File": file.name
      }));
    }

    function removeExactDuplicates(allRows, headers) {
      const compareHeaders = headers.filter((header) => header !== "Source File");
      const seen = new Set();
      const rows = [];
      let duplicates = 0;

      allRows.forEach((row) => {
        const key = JSON.stringify(compareHeaders.map((header) => normalizeRowValue(row[header])));
        if (seen.has(key)) {
          duplicates += 1;
          return;
        }
        seen.add(key);
        rows.push(row);
      });

      return { rows, headers, duplicates };
    }

    function combineMatchingItems(allRows, headers) {
      const itemHeader = getHeaderByColumn(headers, itemColumn.value, "Item");
      const quantityHeader = getHeaderByColumn(headers, quantityColumn.value, "Quantity");
      const revenueHeader = getHeaderByColumn(headers, revenueColumn.value, "Revenue");
      const averageHeader = uniqueHeader(headers, `Average ${revenueHeader}`);
      const countHeader = uniqueHeader([...headers, averageHeader], "Combined Row Count");
      const outputHeaders = [...headers, averageHeader, countHeader];
      const groups = new Map();

      allRows.forEach((row) => {
        const groupKey = normalizeKey(row[itemHeader]);
        if (!groups.has(groupKey)) {
          groups.set(groupKey, {
            row: { ...row },
            quantityTotal: 0,
            revenueTotal: 0,
            revenueCount: 0,
            rowCount: 0,
            sourceFiles: new Set()
          });
        }

        const group = groups.get(groupKey);
        group.quantityTotal += toNumber(row[quantityHeader]);
        const revenue = toNumber(row[revenueHeader]);
        group.revenueTotal += revenue;
        group.revenueCount += normalizeRowValue(row[revenueHeader]) === "" ? 0 : 1;
        group.rowCount += 1;
        group.sourceFiles.add(row["Source File"]);
      });

      const rows = Array.from(groups.values()).map((group) => {
        group.row[quantityHeader] = group.quantityTotal;
        group.row[revenueHeader] = group.revenueTotal;
        group.row[averageHeader] = group.revenueCount ? group.revenueTotal / group.revenueCount : 0;
        group.row[countHeader] = group.rowCount;
        group.row["Source File"] = Array.from(group.sourceFiles).join(", ");
        return group.row;
      });

      return {
        rows,
        headers: outputHeaders,
        duplicates: allRows.length - rows.length
      };
    }

    async function combineFiles() {
      if (!hasWorksheetChoice()) {
        setStatus("Choose a worksheet before combining.", true);
        return;
      }

      combineButton.disabled = true;
      setStatus("Combining files...");

      try {
        const allRows = [];
        const headerSet = new Set();
        let totalRows = 0;
        let duplicates = 0;

        for (const file of selectedFiles) {
          const rows = await readWorkbookRows(file);
          rows.forEach((row) => {
            Object.keys(row).forEach((key) => headerSet.add(key));
          });
          for (const row of rows) allRows.push(row);
            if (allRows.length * headerSet.size > MAX_RANGE_CELLS) {
              throw new Error("Combined workbook exceeds the supported size. Combine smaller batches.");
            }
          totalRows += rows.length;
        }

        const headers = Array.from(headerSet);
        const result = getCombineMode() === "item"
          ? combineMatchingItems(allRows, headers)
          : removeExactDuplicates(allRows, headers);
        duplicates = result.duplicates;

        if (!result.rows.length) {
          setStatus("No rows found in the selected files.", true);
          return;
        }

        const worksheet = XLSX.utils.json_to_sheet(result.rows, { header: result.headers });
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "Combined");
        XLSX.writeFile(workbook, makeFileName(outputName.value));

        rowCount.textContent = totalRows.toLocaleString();
        duplicateCount.textContent = duplicates.toLocaleString();
        setStatus(`Done. Created ${result.rows.length.toLocaleString()} output row${result.rows.length === 1 ? "" : "s"}.`);
      } catch (error) {
        console.error(error);
        setStatus(`Could not combine files: ${error.message}`, true);
      } finally {
        updateControls();
      }
    }

    fileInput.addEventListener("change", (event) => {
      pickFiles(event.target.files);
    });

    dropzone.addEventListener("dragover", (event) => {
      event.preventDefault();
      dropzone.classList.add("dragging");
    });

    dropzone.addEventListener("dragleave", () => {
      dropzone.classList.remove("dragging");
    });

    dropzone.addEventListener("drop", (event) => {
      event.preventDefault();
      dropzone.classList.remove("dragging");
      pickFiles(event.dataTransfer.files);
    });

    worksheetSelect.addEventListener("change", () => {
      updateControls();
      renderPreview();
    });

    combineButton.addEventListener("click", combineFiles);

    clearButton.addEventListener("click", () => {
      selectedFiles = [];
      workbookInfoCache = new Map();
      previewRequestId += 1;
      worksheetRequestId += 1;
      fileInput.value = "";
      worksheetSelect.innerHTML = '<option value="">Choose a worksheet...</option><option value="__first__">First worksheet in each file</option>';
      worksheetSelect.disabled = true;
      renderSelectedFiles();
    });
