// --- Global State ---
const state = {
  fileA: null, // { name, type, data, headers }
  fileB: null, // { name, type, data, headers }
  comparisonResults: [], // Array of changes
  updatedFileBData: null, // Data of File B after changes are applied
};

// --- Utility Functions ---

/**
 * Shows a custom modal instead of alert().
 * @param {string} title
 * @param {string} message
 */
function showModal(title, message) {
  document.getElementById("modal-title").textContent = title;
  document.getElementById("modal-message").textContent = message;
  document.getElementById("custom-modal").style.display = "flex";
}

/**
 * Closes the custom modal.
 */
function closeModal() {
  document.getElementById("custom-modal").style.display = "none";
}

/**
 * Simple Levenshtein distance calculation for fuzzy matching.
 * Returns a similarity ratio between 0 and 1.
 * @param {string} s1
 * @param {string} s2
 * @returns {number} Similarity ratio.
 */
function getSimilarityRatio(s1, s2) {
  if (s1 === s2) return 1;
  const len1 = s1.length;
  const len2 = s2.length;
  if (len1 === 0 || len2 === 0) return 0;

  const matrix = [];
  for (let i = 0; i <= len1; i++) {
    matrix[i] = [i];
  }
  for (let j = 0; j <= len2; j++) {
    matrix[0][j] = j;
  }

  for (let i = 1; i <= len1; i++) {
    for (let j = 1; j <= len2; j++) {
      const cost = s1[i - 1] === s2[j - 1] ? 0 : 1;
      matrix[i][j] = Math.min(
        matrix[i - 1][j] + 1, // Deletion
        matrix[i][j - 1] + 1, // Insertion
        matrix[i - 1][j - 1] + cost // Substitution
      );
    }
  }

  const distance = matrix[len1][len2];
  const maxLength = Math.max(len1, len2);
  return 1 - distance / maxLength; // Normalized similarity score
}

/**
 * Normalizes a string based on user settings.
 * @param {string} str
 * @returns {string} Normalized string.
 */
function normalizeString(str) {
  let s = String(str || "").trim();
  const ignoreCase = document.getElementById("ignoreCase")?.checked ?? true;
  const normalizeWhitespace =
    document.getElementById("normalizeWhitespace")?.checked ?? true;
  const stripPunctuation =
    document.getElementById("stripPunctuation")?.checked ?? false;

  if (ignoreCase) {
    s = s.toLowerCase();
  }
  if (stripPunctuation) {
    s = s.replace(/[.,/#!$%^&*;:{}=\-_`~()]/g, "");
  }
  if (normalizeWhitespace) {
    s = s.replace(/\s+/g, " "); // Collapse multiple spaces
  }
  return s.trim();
}

// --- File Handling ---

/**
 * Reads and parses the uploaded file (XLSX or CSV).
 * @param {Event} event
 * @param {'A'|'B'} fileId
 */
async function handleFileUpload(event, fileId) {
  const file = event.target.files[0];
  if (!file) return;

  const statusEl = document.getElementById(`status${fileId}`);
  statusEl.textContent = `Processing ${file.name}...`;
  const reader = new FileReader();

  reader.onload = function (e) {
    try {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: "array" });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];

      // Convert sheet to array of JSON objects
      const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

      if (jsonData.length < 1) {
        throw new Error("File is empty or could not be parsed.");
      }

      // First row is headers
      const headers = jsonData[0]
        .map((h) => String(h || "").trim())
        .filter((h) => h.length > 0);
      const dataRows = jsonData.slice(1);

      state[`file${fileId}`] = {
        name: file.name,
        type: file.name.endsWith(".csv") ? "csv" : "xlsx",
        data: dataRows,
        headers: headers,
        rawJsonData: jsonData, // Keep raw data for re-export
      };

      statusEl.innerHTML = `✅ ${file.name} loaded. **${dataRows.length}** rows, **${headers.length}** columns.`;
      renderMappingUI();
    } catch (error) {
      console.error(`Error processing file ${fileId}:`, error);
      statusEl.innerHTML = `<span class="text-red-600">❌ Error processing file: ${error.message}</span>`;
      state[`file${fileId}`] = null;
    }
  };

  reader.onerror = () => {
    statusEl.innerHTML = `<span class="text-red-600">❌ File reading failed.</span>`;
    state[`file${fileId}`] = null;
  };

  reader.readAsArrayBuffer(file);
}

/**
 * Renders the column selection UI once both files are loaded.
 */
function renderMappingUI() {
  const { fileA, fileB } = state;
  const mappingSection = document.getElementById("mapping-section");
  const compareButton = document.getElementById("compare-button");

  if (!fileA || !fileB) {
    mappingSection.style.display = "none";
    return;
  }

  mappingSection.style.display = "block";
  compareButton.disabled = true; // Disable until mapping is selected

  // 1. Key Selection (Multi-select checkbox group)
  const renderCheckboxes = (containerId, headers, fileId, isKey) => {
    const container = document.getElementById(containerId);
    container.innerHTML = `<h4 class="font-medium mb-1 text-gray-600">${fileId} Headers (${
      isKey ? "Matching Key" : "Value Copy"
    }):</h4>`;

    headers.forEach((header, index) => {
      const id = `${fileId}-${isKey ? "key" : "value"}-${index}`;
      container.innerHTML += `
                    <div class="flex items-center space-x-2">
                        <input type="checkbox" id="${id}" data-header="${header}" data-index="${index}" class="rounded text-indigo-600" onchange="checkMappingValidity()">
                        <label for="${id}" class="text-sm">${header}</label>
                    </div>
                `;
    });
  };

  renderCheckboxes("key-selection-A", fileA.headers, "A", true);
  renderCheckboxes("key-selection-B", fileB.headers, "B", true);

  // 2. Value/Target Column Selection (Single-select dropdowns, for simplicity in a single file, but we use checkboxes for the UI to support multi)
  renderCheckboxes("value-selection-A", fileA.headers, "A", false);
  renderCheckboxes("value-selection-B", fileB.headers, "B", false);

  document.getElementById("threshold").addEventListener("input", (e) => {
    document.getElementById("threshold-value").textContent = parseFloat(
      e.target.value
    ).toFixed(2);
  });

  // Attach listeners to all new checkboxes
  document
    .querySelectorAll('#mapping-section input[type="checkbox"]')
    .forEach((cb) => {
      cb.addEventListener("change", checkMappingValidity);
    });
}

/**
 * Checks if the required columns for comparison are selected.
 */
function checkMappingValidity() {
  const getSelectedHeaders = (fileId, type) =>
    Array.from(
      document.querySelectorAll(`input[id^='${fileId}-${type}-']:checked`)
    ).map((cb) => ({
      header: cb.dataset.header,
      index: parseInt(cb.dataset.index),
    }));

  const keyA = getSelectedHeaders("A", "key");
  const keyB = getSelectedHeaders("B", "key");
  const valA = getSelectedHeaders("A", "value");
  const valB = getSelectedHeaders("B", "value");

  const isValid =
    keyA.length > 0 &&
    keyB.length > 0 &&
    valA.length === valB.length &&
    valA.length > 0;
  document.getElementById("compare-button").disabled = !isValid;

  // Simple validation: if a value is selected in A, its pair must be selected in B.
  // In the full app, we'd enforce 1:1 pairing via dedicated dropdowns, but for this demo, we check length equality.
}

/**
 * Toggles the fuzzy match options visibility.
 * @param {boolean} show
 */
function toggleFuzzyOptions(show) {
  document.getElementById("fuzzy-options").style.display = show
    ? "block"
    : "none";
  document.getElementById("threshold-value").textContent = parseFloat(
    document.getElementById("threshold").value
  ).toFixed(2);
}

// --- Core Matching Logic ---

/**
 * Main function to compare files and generate the preview.
 */
function compareFiles() {
  const compareButton = document.getElementById("compare-button");
  compareButton.textContent = "Processing... Please wait.";
  compareButton.disabled = true;

  const getSelectedHeaders = (fileId, type) =>
    Array.from(
      document.querySelectorAll(`input[id^='${fileId}-${type}-']:checked`)
    ).map((cb) => ({
      header: cb.dataset.header,
      index: parseInt(cb.dataset.index),
    }));

  const keysA = getSelectedHeaders("A", "key");
  const keysB = getSelectedHeaders("B", "key");
  const valuesA = getSelectedHeaders("A", "value");
  const valuesB = getSelectedHeaders("B", "value");

  if (
    keysA.length === 0 ||
    keysB.length === 0 ||
    valuesA.length !== valuesB.length ||
    valuesA.length === 0
  ) {
    showModal(
      "Configuration Error",
      "Please select at least one matching key from both files and ensure the number of source/target columns match."
    );
    compareButton.textContent = "3. Find Missing Values & Preview Changes";
    compareButton.disabled = false;
    return;
  }

  const matchType = document.querySelector(
    'input[name="matchType"]:checked'
  ).value;
  const threshold = parseFloat(document.getElementById("threshold").value);
  const overwrite = document.getElementById("overwrite").checked;

  // 1. Build Index/Hashmap from File A
  const indexA = new Map();
  let duplicatesA = 0;
  state.fileA.data.forEach((row, rowIndex) => {
    const keyParts = keysA.map((k) => String(row[k.index] || ""));
    const key = normalizeString(keyParts.join("|||"));
    const valueRow = { data: row, rowNum: rowIndex + 2 }; // +2 for 0-indexed data + header row

    if (indexA.has(key)) {
      indexA.get(key).push(valueRow);
      duplicatesA++;
    } else {
      indexA.set(key, [valueRow]);
    }
  });

  // 2. Scan File B and find matches
  const comparisonResults = [];
  let rowsScanned = state.fileB.data.length;
  let matchesFound = 0;

  state.fileB.data.forEach((rowB, rowIndexB) => {
    const rowBNum = rowIndexB + 2;
    const keyPartsB = keysB.map((k) => String(rowB[k.index] || ""));
    const normalizedKeyB = normalizeString(keyPartsB.join("|||"));

    let bestMatch = { row: null, confidence: 0, note: "" };

    if (matchType === "exact") {
      const matches = indexA.get(normalizedKeyB);
      if (matches && matches.length > 0) {
        bestMatch.row = matches[0].data;
        bestMatch.confidence = 1.0;
        bestMatch.note =
          matches.length > 1
            ? `Duplicate source keys (${matches.length} found). Using first match.`
            : "Exact Match";
        matchesFound++;
      }
    } else if (matchType === "fuzzy") {
      for (const [keyA, matches] of indexA.entries()) {
        const confidence = getSimilarityRatio(normalizedKeyB, keyA);
        if (confidence >= threshold && confidence > bestMatch.confidence) {
          bestMatch.row = matches[0].data;
          bestMatch.confidence = confidence;
          bestMatch.note = `Fuzzy Match. Duplicates: ${
            matches.length > 1 ? matches.length : 0
          }`;
          matchesFound++;
        }
      }
    }

    // 3. Check for potential fills
    if (bestMatch.row) {
      valuesA.forEach((valA, i) => {
        const valB = valuesB[i];
        const sourceValue = bestMatch.row[valA.index];
        const targetValue = rowB[valB.index];

        if (
          sourceValue !== undefined &&
          sourceValue !== null &&
          String(sourceValue).trim() !== ""
        ) {
          const targetValueEmpty =
            targetValue === undefined ||
            targetValue === null ||
            String(targetValue).trim() === "";

          if (
            targetValueEmpty ||
            (overwrite && String(sourceValue) !== String(targetValue))
          ) {
            comparisonResults.push({
              id: comparisonResults.length,
              rowBIndex: rowIndexB,
              rowBNum: rowBNum,
              keyMatched: keyPartsB.join(" / "),
              targetHeader: valB.header,
              targetIndex: valB.index,
              oldValue: targetValueEmpty ? "" : String(targetValue),
              newValue: String(sourceValue),
              confidence: bestMatch.confidence,
              note: bestMatch.note,
              willApply: true, // Default to true
              type: targetValueEmpty ? "FILL" : "OVERWRITE",
            });
          } else if (!targetValueEmpty && !overwrite) {
            comparisonResults.push({
              id: comparisonResults.length,
              rowBIndex: rowIndexB,
              rowBNum: rowBNum,
              keyMatched: keyPartsB.join(" / "),
              targetHeader: valB.header,
              targetIndex: valB.index,
              oldValue: String(targetValue),
              newValue: String(sourceValue),
              confidence: bestMatch.confidence,
              note: "SKIPPED: Target cell not empty and Overwrite is disabled.",
              willApply: false,
              type: "SKIP",
            });
          }
        } else {
          // Source value empty
          comparisonResults.push({
            id: comparisonResults.length,
            rowBIndex: rowIndexB,
            rowBNum: rowBNum,
            keyMatched: keyPartsB.join(" / "),
            targetHeader: valB.header,
            targetIndex: valB.index,
            oldValue:
              targetValue === undefined || targetValue === null
                ? ""
                : String(targetValue),
            newValue: "N/A",
            confidence: bestMatch.confidence,
            note: "SKIPPED: Match found, but source column value is empty.",
            willApply: false,
            type: "SKIP_SOURCE_EMPTY",
          });
        }
      });
    } else {
      // No match found
      // Optional: log "No Match" if keysB is not empty, but skipping for simplicity in preview
    }
  });

  state.comparisonResults = comparisonResults.filter(
    (r) => r.type !== "SKIP" && r.type !== "SKIP_SOURCE_EMPTY"
  ); // Only show actionable rows for clarity

  // Finalize UI
  renderPreview(rowsScanned, matchesFound, duplicatesA);
  document.getElementById("preview-section").style.display = "block";
  compareButton.textContent = "3. Find Missing Values & Preview Changes";
  compareButton.disabled = false;
  document.getElementById("download-section").style.display = "none";
  document.getElementById("apply-button").disabled =
    state.comparisonResults.length === 0;
}

/**
 * Renders the summary metrics and the paginated change preview table.
 */
function renderPreview(rowsScanned, matchesFound, duplicatesA) {
  const totalChanges = state.comparisonResults.filter(
    (r) => r.type === "FILL" || r.type === "OVERWRITE"
  ).length;
  const fills = state.comparisonResults.filter((r) => r.type === "FILL").length;
  const overwrites = state.comparisonResults.filter(
    (r) => r.type === "OVERWRITE"
  ).length;

  const summaryHtml = `
            <div class="bg-indigo-100 p-3 rounded-lg"><p class="text-xs text-indigo-700">Rows Scanned</p><p class="text-xl font-bold">${rowsScanned}</p></div>
            <div class="bg-blue-100 p-3 rounded-lg"><p class="text-xs text-blue-700">Matches Found</p><p class="text-xl font-bold">${matchesFound}</p></div>
            <div class="bg-green-100 p-3 rounded-lg"><p class="text-xs text-green-700">Total Changes</p><p class="text-xl font-bold">${totalChanges}</p></div>
            <div class="bg-yellow-100 p-3 rounded-lg"><p class="text-xs text-yellow-700">Duplicate Sources</p><p class="text-xl font-bold">${duplicatesA}</p></div>
        `;
  document.getElementById("summary-metrics").innerHTML = summaryHtml;

  const body = document.getElementById("preview-body");
  if (state.comparisonResults.length === 0) {
    body.innerHTML = `<tr><td colspan="8" class="p-4 text-center text-gray-500">No recommended fills or overwrites found.</td></tr>`;
    document.getElementById("apply-button").disabled = true;
    document.getElementById("selectAllChanges").disabled = true;
    return;
  }

  body.innerHTML = state.comparisonResults
    .map((res) => {
      const isOverwrite = res.type === "OVERWRITE";
      const color = isOverwrite ? "bg-red-50" : "bg-green-50";
      const confidenceColor =
        res.confidence < 0.9
          ? "text-orange-600 font-semibold"
          : "text-green-600";
      const confidenceText = (res.confidence * 100).toFixed(1) + "%";

      return `
                <tr class="${color} hover:bg-gray-100">
                    <td class="px-4 py-2"><input type="checkbox" data-id="${
                      res.id
                    }" class="change-checkbox rounded text-green-600" ${
        res.willApply ? "checked" : ""
      } onchange="updateApplyState(${res.id}, this.checked)"></td>
                    <td class="px-4 py-2 text-center text-gray-700">${
                      res.rowBNum
                    }</td>
                    <td class="px-4 py-2 text-gray-700">${res.keyMatched}</td>
                    <td class="px-4 py-2 text-gray-700 font-medium">${
                      res.targetHeader
                    }</td>
                    <td class="px-4 py-2 text-red-500 line-through">${
                      res.oldValue
                    }</td>
                    <td class="px-4 py-2 text-green-600 font-semibold">${
                      res.newValue
                    }</td>
                    <td class="px-4 py-2 ${confidenceColor}">${confidenceText}</td>
                    <td class="px-4 py-2 text-xs text-gray-500">${res.note}</td>
                </tr>
            `;
    })
    .join("");

  document.getElementById("selectAllChanges").checked = true;
  document.getElementById("selectAllChanges").disabled = false;
  document.getElementById("apply-button").disabled = false;
}

/**
 * Updates the state when a user checks/unchecks a row.
 * @param {number} id
 * @param {boolean} checked
 */
function updateApplyState(id, checked) {
  const result = state.comparisonResults.find((r) => r.id === id);
  if (result) {
    result.willApply = checked;
  }
  // Update select all checkbox state
  const allChecked = Array.from(
    document.querySelectorAll(".change-checkbox")
  ).every((cb) => cb.checked);
  document.getElementById("selectAllChanges").checked = allChecked;
}

/**
 * Toggles all row selection checkboxes.
 */
function toggleSelectAll() {
  const checked = document.getElementById("selectAllChanges").checked;
  document.querySelectorAll(".change-checkbox").forEach((cb) => {
    cb.checked = checked;
    updateApplyState(parseInt(cb.dataset.id), checked);
  });
}

/**
 * Applies the selected changes to a copy of File B's data.
 */
function applyChanges() {
  document.getElementById("apply-button").textContent = "Applying...";
  document.getElementById("apply-button").disabled = true;

  // Create a deep copy of the original data array for File B
  const newFileBData = state.fileB.rawJsonData.map((row) => [...row]);

  const appliedCount = state.comparisonResults.reduce((count, result) => {
    if (
      result.willApply &&
      (result.type === "FILL" || result.type === "OVERWRITE")
    ) {
      // rowBIndex is 0-indexed data row, so row index in rawJsonData is rowBIndex + 1 (0 is header)
      newFileBData[result.rowBIndex + 1][result.targetIndex] = result.newValue;
      return count + 1;
    }
    return count;
  }, 0);

  if (appliedCount === 0) {
    showModal(
      "No Changes Selected",
      "Please select at least one change to apply before preparing the download."
    );
    document.getElementById("apply-button").textContent =
      "Apply Selected Changes & Prepare Download";
    document.getElementById("apply-button").disabled = false;
    return;
  }

  state.updatedFileBData = newFileBData;

  showModal(
    "Success!",
    `${appliedCount} values were successfully applied to File B. You can now download the updated file.`
  );

  document.getElementById("apply-button").textContent = "Changes Applied!";
  document.getElementById("download-button").disabled = false;
  document.getElementById("download-section").style.display = "block";
}

/**
 * Downloads the updated File B in its original format (XLSX or CSV).
 */
function downloadUpdatedFile() {
  if (!state.updatedFileBData || !state.fileB) {
    showModal(
      "Download Error",
      "No updated data found. Please run the comparison and apply changes first."
    );
    return;
  }

  const workbook = XLSX.utils.book_new();
  const worksheet = XLSX.utils.aoa_to_sheet(state.updatedFileBData);
  XLSX.utils.book_append_sheet(workbook, worksheet, "Updated Sheet");

  const extension = state.fileB.type;
  const originalName = state.fileB.name;
  const baseName = originalName.substring(0, originalName.lastIndexOf("."));
  const newFileName = `${baseName}_UPDATED.${extension}`;

  if (extension === "xlsx") {
    XLSX.writeFile(workbook, newFileName, { type: "base64" });
  } else if (extension === "csv") {
    // Convert workbook to CSV string
    const csv = XLSX.utils.sheet_to_csv(worksheet);
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);

    const link = document.createElement("a");
    link.setAttribute("href", url);
    link.setAttribute("download", newFileName);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  }
}

// Initialize/Startup
window.onload = function () {
  console.log("Data Reconciler App Initialized.");
  // Ensure UI elements are correctly hidden/initialized
  document.getElementById("mapping-section").style.display = "none";
  document.getElementById("preview-section").style.display = "none";
  document.getElementById("download-section").style.display = "none";

  // Set up range input listener
  const thresholdInput = document.getElementById("threshold");
  const thresholdValueSpan = document.getElementById("threshold-value");
  if (thresholdInput && thresholdValueSpan) {
    thresholdInput.addEventListener("input", (e) => {
      thresholdValueSpan.textContent = parseFloat(e.target.value).toFixed(2);
    });
  }
};
