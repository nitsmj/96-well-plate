(() => {
  "use strict";

  const STORAGE_KEY = "wellplate_studio_state_v1";
  const MAX_HISTORY = 40;

  const PRESETS = [
    { rows: 2, cols: 3, name: "6-Well" },
    { rows: 3, cols: 4, name: "12-Well" },
    { rows: 4, cols: 6, name: "24-Well" },
    { rows: 6, cols: 8, name: "48-Well" },
    { rows: 8, cols: 12, name: "96-Well" },
  ];

  // ---------- Helpers ----------
  function indexToAlpha(idx) {
    let n = idx;
    let out = "";
    while (true) {
      const rem = n % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor(n / 26);
      if (n === 0) break;
      n -= 1;
    }
    return out;
  }

  function alphaToIndex(alpha) {
    const s = alpha.toUpperCase().trim();
    if (!/^[A-Z]+$/.test(s)) return -1;
    let res = 0;
    for (let i = 0; i < s.length; i++) {
      res = res * 26 + (s.charCodeAt(i) - 64);
    }
    return res - 1;
  }

  function wellId(r, c) {
    return `${indexToAlpha(r)}${c + 1}`;
  }

  function parseWellId(text) {
    const m = String(text || "").trim().toUpperCase().match(/^([A-Z]+)\s*(\d+)$/);
    if (!m) return null;
    const r = alphaToIndex(m[1]);
    const c = parseInt(m[2], 10) - 1;
    if (r < 0 || c < 0) return null;
    return { r, c };
  }

  function parseNumeric(val) {
    if (val === null || val === undefined || typeof val === "boolean") return null;
    if (typeof val === "number") return Number.isFinite(val) ? val : null;
    const s = String(val).trim().replace(/,/g, "");
    if (!s) return null;
    const n = Number(s);
    return Number.isFinite(n) ? n : null;
  }

  function formatNum(val, decimals = 4) {
    if (val === null || val === undefined || !Number.isFinite(val)) return "-";
    let str = val.toFixed(decimals);
    if (str.includes(".")) {
      str = str.replace(/\.?0+$/, "");
    }
    return str === "-0" ? "0" : str;
  }

  function createEmptyWell() {
    return {
      role: "empty",
      label: "",
      concentration: "",
      unit: "",
      rawValue: "",
      subtractBlank: false,
    };
  }

  function cloneState(obj) {
    return JSON.parse(JSON.stringify(obj));
  }

  function stringToPastelHue(str) {
    let hash = 0;
    for (let i = 0; i < str.length; i++) {
      hash = str.charCodeAt(i) + ((hash << 5) - hash);
    }
    return Math.abs(hash) % 360;
  }

  // ---------- Application State ----------
  let state = {
    title: "Assay Plate 1",
    notes: "",
    rows: 8,
    cols: 12,
    plateLabel: "96-Well",
    colorMode: "role",
    wells: {},
  };

  let selectedIds = new Set(["A1"]);
  let anchorCoord = { r: 0, c: 0 };
  let isDraggingPlate = false;
  let dragStartCoord = null;

  let history = [];
  let toastTimer = null;

  // Excel modal state
  let excelWorkbook = null;
  let activeSheetIdx = 0;
  let excelSelection = null; // { r1, c1, r2, c2 }
  let isDraggingExcel = false;
  let excelDragStart = null;

  // ---------- DOM Elements ----------
  const el = {
    plateTitle: document.getElementById("plateTitle"),
    plateNotes: document.getElementById("plateNotes"),
    plateHeading: document.getElementById("plateHeading"),
    plateGrid: document.getElementById("plateGrid"),
    presetButtons: document.getElementById("presetButtons"),
    btnCustomLayoutToggle: document.getElementById("btnCustomLayoutToggle"),
    customLayoutBox: document.getElementById("customLayoutBox"),
    customRows: document.getElementById("customRows"),
    customCols: document.getElementById("customCols"),
    customWellsCount: document.getElementById("customWellsCount"),
    btnApplyCustomLayout: document.getElementById("btnApplyCustomLayout"),
    colorModeSelect: document.getElementById("colorModeSelect"),
    blankSummaryText: document.getElementById("blankSummaryText"),
    selectionBadge: document.getElementById("selectionBadge"),
    inspectorEmpty: document.getElementById("inspectorEmpty"),
    inspectorForm: document.getElementById("inspectorForm"),
    selectedWellsText: document.getElementById("selectedWellsText"),
    roleButtons: document.getElementById("roleButtons"),
    inpLabel: document.getElementById("inpLabel"),
    inpConc: document.getElementById("inpConc"),
    inpUnit: document.getElementById("inpUnit"),
    inpRaw: document.getElementById("inpRaw"),
    chkSubtractBlank: document.getElementById("chkSubtractBlank"),
    liveCalcBox: document.getElementById("liveCalcBox"),
    wellsTableBody: document.getElementById("wellsTableBody"),
    replicatesTableBody: document.getElementById("replicatesTableBody"),
    chkPopulatedOnly: document.getElementById("chkPopulatedOnly"),
    btnUndo: document.getElementById("btnUndo"),
    toast: document.getElementById("toast"),
    // Excel modal
    excelModal: document.getElementById("excelModal"),
    excelFileName: document.getElementById("excelFileName"),
    sheetTabs: document.getElementById("sheetTabs"),
    sheetPreviewTable: document.getElementById("sheetPreviewTable"),
    excelRangeInput: document.getElementById("excelRangeInput"),
    excelTargetField: document.getElementById("excelTargetField"),
    excelStartWell: document.getElementById("excelStartWell"),
    chkExcelStripHeaders: document.getElementById("chkExcelStripHeaders"),
    chkExcelMarkSample: document.getElementById("chkExcelMarkSample"),
    excelMappingPreview: document.getElementById("excelMappingPreview"),
    // Paste modal
    pasteModal: document.getElementById("pasteModal"),
    pasteTextarea: document.getElementById("pasteTextarea"),
    pasteTargetField: document.getElementById("pasteTargetField"),
    pasteStartWell: document.getElementById("pasteStartWell"),
    chkPasteStripHeaders: document.getElementById("chkPasteStripHeaders"),
    pastePreviewStatus: document.getElementById("pastePreviewStatus"),
  };

  // ---------- Notifications & Persistence ----------
  function showToast(msg, isError = false) {
    el.toast.textContent = msg;
    el.toast.classList.toggle("error", isError);
    el.toast.classList.remove("hidden");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.toast.classList.add("hidden"), 3400);
  }

  function saveToLocalStorage() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (_err) {
      // Ignore storage quota issues
    }
    if (typeof chrome !== "undefined" && chrome.storage && chrome.storage.local) {
      try {
        chrome.storage.local.set({ [STORAGE_KEY]: state });
      } catch (_err) {
        // Ignore storage errors
      }
    }
  }

  async function loadPersistedState() {
    if (typeof chrome !== "undefined" && chrome.storage && chrome.storage.local) {
      try {
        const res = await chrome.storage.local.get(STORAGE_KEY);
        const saved = res && res[STORAGE_KEY];
        if (saved && Number.isInteger(saved.rows) && Number.isInteger(saved.cols) && saved.wells) {
          state = saved;
          return;
        }
      } catch (_err) {
        // Fall back to localStorage
      }
    }
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return;
      const parsed = JSON.parse(raw);
      if (parsed && Number.isInteger(parsed.rows) && Number.isInteger(parsed.cols) && parsed.wells) {
        state = parsed;
      }
    } catch (_err) {
      // Ignore corrupted state
    }
  }

  function pushHistory() {
    history.push(cloneState(state));
    if (history.length > MAX_HISTORY) history.shift();
    el.btnUndo.disabled = history.length === 0;
  }

  function undo() {
    if (history.length === 0) return;
    state = history.pop();
    el.btnUndo.disabled = history.length === 0;
    pruneSelection();
    saveToLocalStorage();
    renderAll();
    showToast("Undid last change");
  }

  function getWell(id) {
    if (!state.wells[id]) {
      state.wells[id] = createEmptyWell();
    }
    return state.wells[id];
  }

  function getOrderedWellIds() {
    const ids = [];
    for (let r = 0; r < state.rows; r++) {
      for (let c = 0; c < state.cols; c++) {
        ids.push(wellId(r, c));
      }
    }
    return ids;
  }

  function pruneSelection() {
    const valid = new Set(getOrderedWellIds());
    selectedIds = new Set([...selectedIds].filter((id) => valid.has(id)));
  }

  // ---------- Analysis & Blank Subtraction ----------
  function computeAnalysis() {
    const orderedIds = getOrderedWellIds();
    const blankIds = [];
    const blankValues = [];

    for (const id of orderedIds) {
      const w = state.wells[id];
      if (!w) continue;
      if (w.role === "blank") {
        blankIds.push(id);
        const num = parseNumeric(w.rawValue);
        if (num !== null) blankValues.push(num);
      }
    }

    const blankMean =
      blankValues.length > 0
        ? blankValues.reduce((acc, v) => acc + v, 0) / blankValues.length
        : null;

    let blankSd = null;
    if (blankValues.length > 1) {
      const variance =
        blankValues.reduce((acc, v) => acc + (v - blankMean) ** 2, 0) /
        (blankValues.length - 1);
      blankSd = Math.sqrt(variance);
    } else if (blankValues.length === 1) {
      blankSd = 0;
    }

    const computed = {};
    const groups = new Map();

    for (const id of orderedIds) {
      const w = state.wells[id] || createEmptyWell();
      const rawNum = parseNumeric(w.rawValue);
      const sub = Boolean(w.subtractBlank) && w.role !== "blank";
      let corrected = null;
      if (sub && blankMean !== null && rawNum !== null) {
        corrected = rawNum - blankMean;
      }
      computed[id] = {
        ...w,
        id,
        rawNum,
        subtractBlank: sub,
        correctedNum: corrected,
      };

      const label = (w.label || "").trim();
      if (label && (rawNum !== null || corrected !== null)) {
        const key = `${w.role}||${label}||${w.concentration || ""}||${w.unit || ""}`;
        if (!groups.has(key)) {
          groups.set(key, {
            role: w.role,
            label,
            concentration: w.concentration || "",
            unit: w.unit || "",
            wells: [],
            rawVals: [],
            corrVals: [],
          });
        }
        const g = groups.get(key);
        g.wells.push(id);
        if (rawNum !== null) g.rawVals.push(rawNum);
        if (corrected !== null) g.corrVals.push(corrected);
      }
    }

    const replicates = [];
    for (const g of groups.values()) {
      const mean = (arr) => (arr.length ? arr.reduce((a, b) => a + b, 0) / arr.length : null);
      const sd = (arr, m) =>
        arr.length > 1
          ? Math.sqrt(arr.reduce((a, v) => a + (v - m) ** 2, 0) / (arr.length - 1))
          : null;

      const meanRaw = mean(g.rawVals);
      const meanCorr = mean(g.corrVals);
      replicates.push({
        ...g,
        n: Math.max(g.rawVals.length, g.corrVals.length),
        meanRaw,
        sdRaw: meanRaw !== null ? sd(g.rawVals, meanRaw) : null,
        meanCorrected: meanCorr,
        sdCorrected: meanCorr !== null ? sd(g.corrVals, meanCorr) : null,
      });
    }

    return {
      blankIds,
      blankNumericCount: blankValues.length,
      blankMean,
      blankSd,
      wells: computed,
      replicates,
    };
  }

  // ---------- Plate Layout Switching ----------
  function setLayout(newRows, newCols, label) {
    const r = Math.max(1, Math.min(32, parseInt(newRows, 10) || 8));
    const c = Math.max(1, Math.min(48, parseInt(newCols, 10) || 12));
    if (r === state.rows && c === state.cols && label === state.plateLabel) return;

    pushHistory();
    state.rows = r;
    state.cols = c;
    state.plateLabel = label || `${r * c}-Well`;
    pruneSelection();
    if (selectedIds.size === 0) selectedIds.add("A1");
    saveToLocalStorage();
    renderAll();
    showToast(`Switched to ${state.plateLabel} (${r} × ${c})`);
  }

  // ---------- Selection Logic ----------
  function selectRectangle(r1, c1, r2, c2, additive = false) {
    const minR = Math.min(r1, r2);
    const maxR = Math.max(r1, r2);
    const minC = Math.min(c1, c2);
    const maxC = Math.max(c1, c2);
    if (!additive) selectedIds.clear();
    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        selectedIds.add(wellId(r, c));
      }
    }
  }

  function updateSelectionVisuals() {
    const cells = el.plateGrid.querySelectorAll(".well-cell");
    cells.forEach((cell) => {
      cell.classList.toggle("selected", selectedIds.has(cell.dataset.id));
    });
    renderInspector();
  }

  // ---------- Rendering ----------
  function renderLayoutControls() {
    el.plateTitle.value = state.title || "";
    el.plateNotes.value = state.notes || "";
    el.colorModeSelect.value = state.colorMode || "role";
    el.plateHeading.textContent = `${state.plateLabel} Plate (${state.rows} × ${state.cols} = ${state.rows * state.cols} wells)`;

    let matchedPreset = false;
    el.presetButtons.querySelectorAll(".pill[data-rows]").forEach((btn) => {
      const pr = parseInt(btn.dataset.rows, 10);
      const pc = parseInt(btn.dataset.cols, 10);
      const isActive = pr === state.rows && pc === state.cols;
      btn.classList.toggle("active", isActive);
      if (isActive) matchedPreset = true;
    });
    el.btnCustomLayoutToggle.classList.toggle("active", !matchedPreset);
    if (!matchedPreset) {
      el.customRows.value = state.rows;
      el.customCols.value = state.cols;
      el.customWellsCount.textContent = `(${state.rows * state.cols} wells)`;
    }
  }

  function renderBlankBar(analysis) {
    if (analysis.blankIds.length === 0) {
      el.blankSummaryText.innerHTML =
        'No blank wells marked. Select wells and click <strong>Mark as Blank</strong>.';
      return;
    }
    const listStr =
      analysis.blankIds.length <= 10
        ? analysis.blankIds.join(", ")
        : `${analysis.blankIds.slice(0, 10).join(", ")} (+${analysis.blankIds.length - 10} more)`;
    const meanStr =
      analysis.blankMean !== null
        ? `<strong>${formatNum(analysis.blankMean)}</strong>`
        : "<em>enter raw values in blank wells</em>";
    const sdStr =
      analysis.blankSd !== null ? ` (SD: ${formatNum(analysis.blankSd)})` : "";
    el.blankSummaryText.innerHTML = `Marked Blanks (${analysis.blankIds.length}): <strong>${listStr}</strong> &nbsp;|&nbsp; Mean Blank: ${meanStr}${sdStr}`;
  }

  function renderPlateGrid(analysis) {
    const grid = el.plateGrid;
    grid.innerHTML = "";
    grid.classList.toggle("compact", state.cols > 12 || state.rows > 8);
    grid.style.gridTemplateColumns = `28px repeat(${state.cols}, minmax(44px, 1fr))`;

    // Heatmap range
    let minVal = Infinity;
    let maxVal = -Infinity;
    if (state.colorMode === "heatmap") {
      for (const w of Object.values(analysis.wells)) {
        const v = w.correctedNum !== null ? w.correctedNum : w.rawNum;
        if (v !== null) {
          if (v < minVal) minVal = v;
          if (v > maxVal) maxVal = v;
        }
      }
    }

    // Corner select-all button
    const corner = document.createElement("div");
    corner.className = "plate-corner";
    corner.textContent = "ALL";
    corner.title = "Select all wells";
    corner.addEventListener("click", () => {
      selectRectangle(0, 0, state.rows - 1, state.cols - 1, false);
      updateSelectionVisuals();
    });
    grid.appendChild(corner);

    // Column headers
    for (let c = 0; c < state.cols; c++) {
      const hdr = document.createElement("div");
      hdr.className = "hdr-col";
      hdr.textContent = String(c + 1);
      hdr.title = `Select column ${c + 1}`;
      hdr.addEventListener("click", (e) => {
        selectRectangle(0, c, state.rows - 1, c, e.ctrlKey || e.metaKey);
        anchorCoord = { r: 0, c };
        updateSelectionVisuals();
      });
      grid.appendChild(hdr);
    }

    // Rows & wells
    for (let r = 0; r < state.rows; r++) {
      const rowLetter = indexToAlpha(r);
      const rHdr = document.createElement("div");
      rHdr.className = "hdr-row";
      rHdr.textContent = rowLetter;
      rHdr.title = `Select row ${rowLetter}`;
      rHdr.addEventListener("click", (e) => {
        selectRectangle(r, 0, r, state.cols - 1, e.ctrlKey || e.metaKey);
        anchorCoord = { r, c: 0 };
        updateSelectionVisuals();
      });
      grid.appendChild(rHdr);

      for (let c = 0; c < state.cols; c++) {
        const id = wellId(r, c);
        const w = analysis.wells[id];

        const cell = document.createElement("div");
        cell.className = `well-cell role-${w.role}`;
        if (selectedIds.has(id)) cell.classList.add("selected");
        cell.dataset.id = id;
        cell.dataset.r = String(r);
        cell.dataset.c = String(c);

        // Optional color mode overrides
        if (state.colorMode === "label" && w.label && w.role !== "blank") {
          const hue = stringToPastelHue(w.label);
          cell.style.background = `hsl(${hue}, 70%, 93%)`;
          cell.style.borderColor = `hsl(${hue}, 55%, 58%)`;
        } else if (state.colorMode === "heatmap") {
          const v = w.correctedNum !== null ? w.correctedNum : w.rawNum;
          if (v !== null && maxVal > minVal) {
            const t = (v - minVal) / (maxVal - minVal);
            const lightness = Math.round(95 - t * 38);
            cell.style.background = `hsl(172, 68%, ${lightness}%)`;
            cell.style.borderColor = `hsl(172, 65%, ${Math.max(30, lightness - 20)}%)`;
          }
        }

        const top = document.createElement("div");
        top.className = "well-top";

        const idSpan = document.createElement("span");
        idSpan.className = "well-id";
        idSpan.textContent = id;
        top.appendChild(idSpan);

        if (w.role === "blank") {
          const b = document.createElement("span");
          b.className = "well-badge well-badge-blk";
          b.textContent = "BLK";
          top.appendChild(b);
        } else if (w.subtractBlank) {
          const b = document.createElement("span");
          b.className = "well-badge well-badge-sub";
          b.textContent = "-BLK";
          top.appendChild(b);
        }

        const body = document.createElement("div");
        body.className = "well-body";

        if (w.label) {
          const lbl = document.createElement("div");
          lbl.className = "well-label";
          lbl.textContent = w.label;
          lbl.title = w.label;
          body.appendChild(lbl);
        }

        if (w.concentration) {
          const conc = document.createElement("div");
          conc.className = "well-conc";
          conc.textContent = w.unit ? `${w.concentration} ${w.unit}` : w.concentration;
          body.appendChild(conc);
        }

        if (w.correctedNum !== null) {
          const valDiv = document.createElement("div");
          valDiv.className = "well-val corrected";
          valDiv.textContent = formatNum(w.correctedNum);
          body.appendChild(valDiv);

          if (w.rawNum !== null) {
            const rawSub = document.createElement("div");
            rawSub.className = "well-raw-sub";
            rawSub.textContent = `raw ${formatNum(w.rawNum)}`;
            body.appendChild(rawSub);
          }
        } else if (w.rawNum !== null) {
          const valDiv = document.createElement("div");
          valDiv.className = "well-val";
          valDiv.textContent = formatNum(w.rawNum);
          body.appendChild(valDiv);
        }

        cell.appendChild(top);
        cell.appendChild(body);

        cell.addEventListener("mousedown", (e) => {
          if (e.button !== 0) return;
          e.preventDefault();
          if (e.shiftKey) {
            selectRectangle(anchorCoord.r, anchorCoord.c, r, c, e.ctrlKey || e.metaKey);
            updateSelectionVisuals();
            return;
          }
          if (e.ctrlKey || e.metaKey) {
            if (selectedIds.has(id)) selectedIds.delete(id);
            else selectedIds.add(id);
            anchorCoord = { r, c };
            updateSelectionVisuals();
            return;
          }
          isDraggingPlate = true;
          dragStartCoord = { r, c };
          anchorCoord = { r, c };
          selectRectangle(r, c, r, c, false);
          updateSelectionVisuals();
        });

        cell.addEventListener("mouseenter", () => {
          if (!isDraggingPlate || !dragStartCoord) return;
          selectRectangle(dragStartCoord.r, dragStartCoord.c, r, c, false);
          updateSelectionVisuals();
        });

        cell.addEventListener("dblclick", () => {
          selectedIds = new Set([id]);
          anchorCoord = { r, c };
          updateSelectionVisuals();
          el.inpLabel.focus();
          el.inpLabel.select();
        });

        grid.appendChild(cell);
      }
    }
  }

  function renderInspector(analysisObj = null) {
    const analysis = analysisObj || computeAnalysis();
    const ids = getOrderedWellIds().filter((id) => selectedIds.has(id));
    el.selectionBadge.textContent = `${ids.length} selected`;

    if (ids.length === 0) {
      el.inspectorEmpty.classList.remove("hidden");
      el.inspectorForm.classList.add("hidden");
      return;
    }

    el.inspectorEmpty.classList.add("hidden");
    el.inspectorForm.classList.remove("hidden");

    if (ids.length <= 8) {
      el.selectedWellsText.textContent = `Wells: ${ids.join(", ")}`;
    } else {
      el.selectedWellsText.textContent = `Wells (${ids.length}): ${ids.slice(0, 6).join(", ")} … ${ids[ids.length - 1]}`;
    }

    const wells = ids.map((id) => analysis.wells[id]);
    const commonVal = (prop) => {
      const first = wells[0][prop];
      return wells.every((w) => w[prop] === first) ? first : null;
    };

    const role = commonVal("role");
    el.roleButtons.querySelectorAll(".role-btn").forEach((btn) => {
      btn.classList.toggle("active", role !== null && btn.dataset.role === role);
    });

    const lbl = commonVal("label");
    el.inpLabel.value = lbl !== null ? lbl : "";
    el.inpLabel.placeholder = lbl === null ? "(mixed labels)" : "e.g., Drug A, Vehicle Control";

    const conc = commonVal("concentration");
    el.inpConc.value = conc !== null ? conc : "";
    el.inpConc.placeholder = conc === null ? "(mixed)" : "e.g., 10, 0.5";

    const unit = commonVal("unit");
    el.inpUnit.value = unit !== null ? unit : "";

    const raw = commonVal("rawValue");
    el.inpRaw.value = raw !== null ? raw : "";
    el.inpRaw.placeholder = raw === null ? "(mixed values)" : "e.g., 0.842";

    const nonBlanks = wells.filter((w) => w.role !== "blank");
    const subChecked = nonBlanks.length > 0 && nonBlanks.every((w) => w.subtractBlank);
    const subMixed = nonBlanks.some((w) => w.subtractBlank) && !subChecked;
    el.chkSubtractBlank.disabled = nonBlanks.length === 0;
    el.chkSubtractBlank.checked = subChecked;
    el.chkSubtractBlank.indeterminate = subMixed;

    // Live calculation preview
    if (ids.length === 1) {
      const w = wells[0];
      if (w.role === "blank") {
        el.liveCalcBox.classList.remove("hidden");
        el.liveCalcBox.innerHTML = `This well contributes to Mean Blank (current mean: <strong>${formatNum(analysis.blankMean)}</strong>)`;
      } else if (w.subtractBlank) {
        el.liveCalcBox.classList.remove("hidden");
        if (analysis.blankMean === null) {
          el.liveCalcBox.innerHTML = `Waiting for Blank wells with numeric raw values.`;
        } else if (w.rawNum === null) {
          el.liveCalcBox.innerHTML = `Mean Blank (${formatNum(analysis.blankMean)}) will be subtracted once a numeric Raw Value is entered.`;
        } else {
          el.liveCalcBox.innerHTML = `Formula: ${formatNum(w.rawNum)} − ${formatNum(analysis.blankMean)} = <strong>${formatNum(w.correctedNum)}</strong>`;
        }
      } else {
        el.liveCalcBox.classList.add("hidden");
      }
    } else {
      el.liveCalcBox.classList.add("hidden");
    }
  }

  function renderTables(analysis) {
    const popOnly = el.chkPopulatedOnly.checked;
    const all = getOrderedWellIds().map((id) => analysis.wells[id]);
    const rows = popOnly
      ? all.filter(
          (w) =>
            w.role !== "empty" ||
            w.label ||
            w.concentration ||
            w.rawNum !== null ||
            w.subtractBlank
        )
      : all;

    el.wellsTableBody.innerHTML = "";
    if (rows.length === 0) {
      const tr = document.createElement("tr");
      tr.innerHTML = `<td colspan="7" style="text-align:center;color:#64748b;padding:16px;">No populated wells yet. Click wells to edit or import from Excel.</td>`;
      el.wellsTableBody.appendChild(tr);
    } else {
      for (const w of rows) {
        const tr = document.createElement("tr");
        const conc = w.concentration
          ? `${w.concentration}${w.unit ? " " + w.unit : ""}`
          : "-";
        tr.innerHTML = `
          <td><strong>${w.id}</strong></td>
          <td>${w.role.charAt(0).toUpperCase() + w.role.slice(1)}</td>
          <td>${escapeHtml(w.label || "-")}</td>
          <td>${escapeHtml(conc)}</td>
          <td class="num">${formatNum(w.rawNum)}</td>
          <td class="center">${w.subtractBlank ? "Yes" : "No"}</td>
          <td class="num corrected-cell">${formatNum(w.correctedNum)}</td>
        `;
        tr.addEventListener("click", () => {
          const coord = parseWellId(w.id);
          if (coord) anchorCoord = coord;
          selectedIds = new Set([w.id]);
          updateSelectionVisuals();
        });
        el.wellsTableBody.appendChild(tr);
      }
    }

    el.replicatesTableBody.innerHTML = "";
    if (analysis.replicates.length === 0) {
      const tr = document.createElement("tr");
      tr.innerHTML = `<td colspan="9" style="text-align:center;color:#64748b;padding:16px;">Add Sample Labels and Raw Values to see replicate mean &amp; SD statistics.</td>`;
      el.replicatesTableBody.appendChild(tr);
    } else {
      for (const g of analysis.replicates) {
        const tr = document.createElement("tr");
        const conc = g.concentration
          ? `${g.concentration}${g.unit ? " " + g.unit : ""}`
          : "-";
        tr.innerHTML = `
          <td>${g.role.charAt(0).toUpperCase() + g.role.slice(1)}</td>
          <td><strong>${escapeHtml(g.label)}</strong></td>
          <td>${escapeHtml(conc)}</td>
          <td>${escapeHtml(g.wells.join(", "))}</td>
          <td class="num">${g.n}</td>
          <td class="num">${formatNum(g.meanRaw)}</td>
          <td class="num">${formatNum(g.sdRaw)}</td>
          <td class="num corrected-cell">${formatNum(g.meanCorrected)}</td>
          <td class="num">${formatNum(g.sdCorrected)}</td>
        `;
        tr.addEventListener("click", () => {
          selectedIds = new Set(g.wells);
          updateSelectionVisuals();
        });
        el.replicatesTableBody.appendChild(tr);
      }
    }
  }

  function escapeHtml(text) {
    return String(text)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function renderAll() {
    const analysis = computeAnalysis();
    renderLayoutControls();
    renderBlankBar(analysis);
    renderPlateGrid(analysis);
    renderInspector(analysis);
    renderTables(analysis);
  }

  // ---------- Batch Update Helpers ----------
  function mutateSelectedWells(mutatorFn, recordHistory = true) {
    if (selectedIds.size === 0) {
      showToast("Select one or more wells first", true);
      return false;
    }
    if (recordHistory) pushHistory();
    for (const id of selectedIds) {
      const w = getWell(id);
      mutatorFn(w, id);
    }
    saveToLocalStorage();
    renderAll();
    return true;
  }

  // ---------- Inspector & Toolbar Events ----------
  el.inspectorForm.addEventListener("submit", (e) => e.preventDefault());

  el.plateTitle.addEventListener("input", () => {
    state.title = el.plateTitle.value;
    saveToLocalStorage();
  });

  el.plateNotes.addEventListener("input", () => {
    state.notes = el.plateNotes.value;
    saveToLocalStorage();
  });

  el.colorModeSelect.addEventListener("change", () => {
    state.colorMode = el.colorModeSelect.value;
    saveToLocalStorage();
    renderAll();
  });

  el.presetButtons.querySelectorAll(".pill[data-rows]").forEach((btn) => {
    btn.addEventListener("click", () => {
      el.customLayoutBox.classList.add("hidden");
      setLayout(btn.dataset.rows, btn.dataset.cols, btn.dataset.name);
    });
  });

  el.btnCustomLayoutToggle.addEventListener("click", () => {
    el.customLayoutBox.classList.toggle("hidden");
    el.customWellsCount.textContent = `(${(parseInt(el.customRows.value, 10) || 1) * (parseInt(el.customCols.value, 10) || 1)} wells)`;
  });

  const updateCustomCount = () => {
    const r = Math.max(1, parseInt(el.customRows.value, 10) || 1);
    const c = Math.max(1, parseInt(el.customCols.value, 10) || 1);
    el.customWellsCount.textContent = `(${r * c} wells)`;
  };
  el.customRows.addEventListener("input", updateCustomCount);
  el.customCols.addEventListener("input", updateCustomCount);

  el.btnApplyCustomLayout.addEventListener("click", () => {
    const r = Math.max(1, Math.min(32, parseInt(el.customRows.value, 10) || 1));
    const c = Math.max(1, Math.min(48, parseInt(el.customCols.value, 10) || 1));
    setLayout(r, c, `Custom ${r * c}-Well`);
  });

  // Role buttons
  el.roleButtons.querySelectorAll(".role-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      const role = btn.dataset.role;
      mutateSelectedWells((w) => {
        w.role = role;
        if (role === "blank") {
          w.subtractBlank = false;
          if (!w.label) w.label = "Blank";
        } else if (role === "empty") {
          w.subtractBlank = false;
        }
      });
    });
  });

  // Inspector inputs (push history once per focus session)
  let fieldSnapshotTaken = false;
  const attachFieldListener = (inputEl, eventName, applyFn) => {
    inputEl.addEventListener("focus", () => {
      fieldSnapshotTaken = false;
    });
    inputEl.addEventListener(eventName, () => {
      if (selectedIds.size === 0) return;
      if (!fieldSnapshotTaken) {
        pushHistory();
        fieldSnapshotTaken = true;
      }
      for (const id of selectedIds) {
        const w = getWell(id);
        applyFn(w, inputEl.value);
      }
      saveToLocalStorage();
      renderAll();
    });
  };

  attachFieldListener(el.inpLabel, "input", (w, val) => {
    w.label = val;
    if (val.trim() && w.role === "empty") w.role = "sample";
  });

  attachFieldListener(el.inpConc, "input", (w, val) => {
    w.concentration = val;
    if (val.trim() && w.role === "empty") w.role = "sample";
  });

  attachFieldListener(el.inpUnit, "change", (w, val) => {
    w.unit = val;
  });

  attachFieldListener(el.inpRaw, "input", (w, val) => {
    w.rawValue = val;
    if (val.trim() && w.role === "empty") w.role = "sample";
  });

  el.chkSubtractBlank.addEventListener("change", () => {
    const checked = el.chkSubtractBlank.checked;
    mutateSelectedWells((w) => {
      if (w.role !== "blank") {
        w.subtractBlank = checked;
      }
    });
  });

  // Quick Blank & Selection buttons
  document.getElementById("btnMarkBlank").addEventListener("click", () => {
    if (
      mutateSelectedWells((w) => {
        w.role = "blank";
        w.subtractBlank = false;
        if (!w.label) w.label = "Blank";
      })
    ) {
      showToast(`Marked ${selectedIds.size} well(s) as Blank`);
    }
  });

  document.getElementById("btnApplyBlankSub").addEventListener("click", () => {
    let applied = 0;
    if (
      mutateSelectedWells((w) => {
        if (w.role !== "blank") {
          w.subtractBlank = true;
          if (w.role === "empty" && (w.rawValue || w.label)) w.role = "sample";
          applied++;
        }
      })
    ) {
      showToast(`Blank subtraction enabled for ${applied} selected well(s)`);
    }
  });

  document.getElementById("btnRemoveBlankSub").addEventListener("click", () => {
    if (
      mutateSelectedWells((w) => {
        w.subtractBlank = false;
      })
    ) {
      showToast("Removed blank subtraction from selected wells");
    }
  });

  document.getElementById("btnApplyBlankAll").addEventListener("click", () => {
    pushHistory();
    let count = 0;
    for (const id of getOrderedWellIds()) {
      const w = state.wells[id];
      if (!w) continue;
      const hasData = w.role !== "empty" || w.label || parseNumeric(w.rawValue) !== null;
      if (hasData && w.role !== "blank") {
        w.subtractBlank = true;
        count++;
      }
    }
    saveToLocalStorage();
    renderAll();
    showToast(`Enabled blank subtraction on ${count} non-blank well(s)`);
  });

  document.getElementById("btnSelectAll").addEventListener("click", () => {
    selectRectangle(0, 0, state.rows - 1, state.cols - 1, false);
    updateSelectionVisuals();
  });

  document.getElementById("btnClearSelection").addEventListener("click", () => {
    selectedIds.clear();
    updateSelectionVisuals();
  });

  document.getElementById("btnClearSelectedWells").addEventListener("click", () => {
    mutateSelectedWells((_w, id) => {
      state.wells[id] = createEmptyWell();
    });
    showToast("Cleared selected wells");
  });

  document.getElementById("btnClearPlate").addEventListener("click", () => {
    if (!confirm("Clear all wells, labels, and measurements on this plate?")) return;
    pushHistory();
    state.wells = {};
    saveToLocalStorage();
    renderAll();
    showToast("Plate cleared");
  });

  // Serial Dilution Helper
  document.getElementById("btnApplyDilution").addEventListener("click", () => {
    const ids = getOrderedWellIds().filter((id) => selectedIds.has(id));
    if (ids.length === 0) return;
    const start = parseFloat(document.getElementById("dilStart").value);
    const factor = parseFloat(document.getElementById("dilFactor").value);
    const reps = Math.max(1, parseInt(document.getElementById("dilReplicates").value, 10) || 1);
    const unit = document.getElementById("dilUnit").value;
    if (!Number.isFinite(start) || !Number.isFinite(factor) || factor <= 0) {
      showToast("Enter a valid starting concentration and positive dilution factor", true);
      return;
    }
    pushHistory();
    ids.forEach((id, idx) => {
      const step = Math.floor(idx / reps);
      const val = start / Math.pow(factor, step);
      const w = getWell(id);
      w.concentration = formatNum(val, 6);
      w.unit = unit;
      if (w.role === "empty") w.role = "standard";
    });
    saveToLocalStorage();
    renderAll();
    showToast(`Applied serial dilution across ${ids.length} wells`);
  });

  // Bottom Table Tabs
  document.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".tab-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      const tab = btn.dataset.tab;
      document.getElementById("tabWells").classList.toggle("hidden", tab !== "wells");
      document.getElementById("tabReplicates").classList.toggle("hidden", tab !== "replicates");
    });
  });

  el.chkPopulatedOnly.addEventListener("change", () => renderAll());
  el.btnUndo.addEventListener("click", undo);

  // ---------- Matrix Import (shared by Excel Import & Paste) ----------
  function applyMatrixToPlate(matrix, { targetField, startWellStr, stripHeaders, markAsSample }) {
    if (!matrix || matrix.length === 0) {
      showToast("No cells found to import", true);
      return 0;
    }
    let cleanMatrix = matrix;
    if (stripHeaders && matrix.length > 1 && matrix[0].length > 1) {
      cleanMatrix = matrix.slice(1).map((row) => row.slice(1));
    }

    const start = parseWellId(startWellStr) || { r: 0, c: 0 };
    if (start.r >= state.rows || start.c >= state.cols) {
      showToast(`Start well ${startWellStr.toUpperCase()} is outside the current plate`, true);
      return 0;
    }

    pushHistory();
    let count = 0;
    for (let dr = 0; dr < cleanMatrix.length; dr++) {
      const targetR = start.r + dr;
      if (targetR >= state.rows) break;
      const row = cleanMatrix[dr];
      for (let dc = 0; dc < row.length; dc++) {
        const targetC = start.c + dc;
        if (targetC >= state.cols) break;
        const val = row[dc] === undefined || row[dc] === null ? "" : String(row[dc]).trim();
        const id = wellId(targetR, targetC);
        const w = getWell(id);
        w[targetField] = val;
        if (val !== "" && markAsSample && w.role === "empty") {
          w.role = "sample";
        }
        count++;
      }
    }

    saveToLocalStorage();
    renderAll();
    return count;
  }

  // ---------- Clipboard Paste (Direct Ctrl+V & Modal) ----------
  function parseDelimitedText(text) {
    const lines = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
    while (lines.length && lines[lines.length - 1].trim() === "") lines.pop();
    if (lines.length === 0) return [];
    const usesTabs = lines.some((l) => l.includes("\t"));
    const delim = usesTabs ? "\t" : ",";
    return lines.map((line) => line.split(delim).map((cell) => cell.trim()));
  }

  function getFirstSelectedWellId() {
    const ordered = getOrderedWellIds();
    for (const id of ordered) {
      if (selectedIds.has(id)) return id;
    }
    return "A1";
  }

  window.addEventListener("paste", (e) => {
    const tag = (document.activeElement && document.activeElement.tagName) || "";
    if (["INPUT", "TEXTAREA", "SELECT"].includes(tag)) return;
    if (!el.excelModal.classList.contains("hidden") || !el.pasteModal.classList.contains("hidden")) {
      return;
    }

    const text = (e.clipboardData || window.clipboardData).getData("text");
    if (!text) return;
    const matrix = parseDelimitedText(text);
    if (matrix.length === 0) return;

    e.preventDefault();
    const flatNonEmpty = matrix.flat().filter((v) => v !== "");
    const numericCount = flatNonEmpty.filter((v) => parseNumeric(v) !== null).length;
    const targetField =
      flatNonEmpty.length > 0 && numericCount >= flatNonEmpty.length * 0.5
        ? "rawValue"
        : "label";

    const startId = getFirstSelectedWellId();
    const count = applyMatrixToPlate(matrix, {
      targetField,
      startWellStr: startId,
      stripHeaders: false,
      markAsSample: true,
    });
    if (count > 0) {
      const fieldLabel = targetField === "rawValue" ? "Raw Values" : "Labels";
      showToast(`Pasted ${matrix.length}×${matrix[0].length} grid into ${fieldLabel} starting at ${startId}`);
    }
  });

  // Paste Modal
  document.getElementById("btnPasteModal").addEventListener("click", () => {
    el.pasteStartWell.value = getFirstSelectedWellId();
    el.pasteTextarea.value = "";
    el.pastePreviewStatus.textContent = "Paste Excel cells above to preview dimensions.";
    el.pasteModal.classList.remove("hidden");
    setTimeout(() => el.pasteTextarea.focus(), 40);
  });

  el.pasteTextarea.addEventListener("input", () => {
    const m = parseDelimitedText(el.pasteTextarea.value);
    if (m.length === 0) {
      el.pastePreviewStatus.textContent = "Waiting for pasted data...";
    } else {
      const maxC = Math.max(...m.map((r) => r.length));
      el.pastePreviewStatus.textContent = `Detected ${m.length} row(s) × ${maxC} column(s).`;
    }
  });

  document.getElementById("btnConfirmPaste").addEventListener("click", () => {
    const matrix = parseDelimitedText(el.pasteTextarea.value);
    const count = applyMatrixToPlate(matrix, {
      targetField: el.pasteTargetField.value,
      startWellStr: el.pasteStartWell.value,
      stripHeaders: el.chkPasteStripHeaders.checked,
      markAsSample: true,
    });
    if (count > 0) {
      el.pasteModal.classList.add("hidden");
      showToast(`Imported ${count} pasted cells into plate`);
    }
  });

  // ---------- Excel File Import Modal ----------
  function normalizeSelection(sel) {
    return {
      r1: Math.min(sel.r1, sel.r2),
      c1: Math.min(sel.c1, sel.c2),
      r2: Math.max(sel.r1, sel.r2),
      c2: Math.max(sel.c1, sel.c2),
    };
  }

  function formatExcelRange(sel) {
    if (!sel) return "";
    const n = normalizeSelection(sel);
    return `${indexToAlpha(n.c1)}${n.r1 + 1}:${indexToAlpha(n.c2)}${n.r2 + 1}`;
  }

  function parseExcelRange(str) {
    const m = String(str || "")
      .trim()
      .toUpperCase()
      .match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
    if (!m) return null;
    const c1 = alphaToIndex(m[1]);
    const r1 = parseInt(m[2], 10) - 1;
    const c2 = m[3] ? alphaToIndex(m[3]) : c1;
    const r2 = m[4] ? parseInt(m[4], 10) - 1 : r1;
    if (c1 < 0 || r1 < 0 || c2 < 0 || r2 < 0) return null;
    return normalizeSelection({ r1, c1, r2, c2 });
  }

  function autoDetectSheetRange(sheet) {
    if (!sheet || !sheet.data || sheet.data.length === 0) return null;
    const data = sheet.data;
    const R = data.length;
    const C = Math.max(...data.map((r) => r.length));

    // Try finding a contiguous numeric block matching current plate size
    for (let r = 0; r <= R - state.rows; r++) {
      for (let c = 0; c <= C - state.cols; c++) {
        let numericHits = 0;
        for (let dr = 0; dr < state.rows; dr++) {
          for (let dc = 0; dc < state.cols; dc++) {
            const val = (data[r + dr] && data[r + dr][c + dc]) ?? "";
            if (parseNumeric(val) !== null) numericHits++;
          }
        }
        if (numericHits >= Math.max(2, Math.floor(state.rows * state.cols * 0.5))) {
          return { r1: r, c1: c, r2: r + state.rows - 1, c2: c + state.cols - 1 };
        }
      }
    }

    // Fallback: bounding box of non-empty cells
    let minR = R, maxR = -1, minC = C, maxC = -1;
    for (let r = 0; r < R; r++) {
      for (let c = 0; c < data[r].length; c++) {
        if (data[r][c] !== "" && data[r][c] !== null && data[r][c] !== undefined) {
          if (r < minR) minR = r;
          if (r > maxR) maxR = r;
          if (c < minC) minC = c;
          if (c > maxC) maxC = c;
        }
      }
    }
    if (maxR < 0) return null;
    return { r1: minR, c1: minC, r2: maxR, c2: maxC };
  }

  function updateExcelSelectionUI() {
    const sel = excelSelection ? normalizeSelection(excelSelection) : null;
    el.excelRangeInput.value = sel ? formatExcelRange(sel) : "";

    el.sheetPreviewTable.querySelectorAll("td").forEach((td) => {
      const r = parseInt(td.dataset.r, 10);
      const c = parseInt(td.dataset.c, 10);
      const hit = sel && r >= sel.r1 && r <= sel.r2 && c >= sel.c1 && c <= sel.c2;
      td.classList.toggle("excel-selected", Boolean(hit));
    });

    if (!sel) {
      el.excelMappingPreview.textContent = "Drag across cells below to select the data to import";
      return;
    }
    let rowsCount = sel.r2 - sel.r1 + 1;
    let colsCount = sel.c2 - sel.c1 + 1;
    if (el.chkExcelStripHeaders.checked && rowsCount > 1 && colsCount > 1) {
      rowsCount -= 1;
      colsCount -= 1;
    }
    const startId = (el.excelStartWell.value || "A1").toUpperCase();
    el.excelMappingPreview.textContent = `Selected ${rowsCount}×${colsCount} cells (${formatExcelRange(sel)}) → Plate starting at ${startId}`;
  }

  function renderActiveSheet() {
    if (!excelWorkbook) return;
    const sheets = excelWorkbook.sheets || [];

    el.sheetTabs.innerHTML = "";
    sheets.forEach((sh, idx) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = `sheet-tab${idx === activeSheetIdx ? " active" : ""}`;
      btn.textContent = `${sh.name} (${sh.rows}×${sh.cols})`;
      btn.addEventListener("click", () => {
        activeSheetIdx = idx;
        excelSelection = autoDetectSheetRange(sheets[idx]);
        renderActiveSheet();
      });
      el.sheetTabs.appendChild(btn);
    });

    const sheet = sheets[activeSheetIdx];
    const table = el.sheetPreviewTable;
    table.innerHTML = "";

    if (!sheet || sheet.rows === 0) {
      table.innerHTML = "<tr><td style='padding:16px;'>This sheet is empty.</td></tr>";
      excelSelection = null;
      updateExcelSelectionUI();
      return;
    }

    const thead = document.createElement("thead");
    const hr = document.createElement("tr");
    const corner = document.createElement("th");
    corner.className = "corner-th";
    hr.appendChild(corner);
    for (let c = 0; c < sheet.cols; c++) {
      const th = document.createElement("th");
      th.textContent = indexToAlpha(c);
      hr.appendChild(th);
    }
    thead.appendChild(hr);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    for (let r = 0; r < sheet.rows; r++) {
      const tr = document.createElement("tr");
      const rth = document.createElement("th");
      rth.className = "row-num";
      rth.textContent = String(r + 1);
      tr.appendChild(rth);

      const row = sheet.data[r] || [];
      for (let c = 0; c < sheet.cols; c++) {
        const td = document.createElement("td");
        td.dataset.r = String(r);
        td.dataset.c = String(c);
        const val = row[c] !== undefined && row[c] !== null ? String(row[c]) : "";
        td.textContent = val;
        td.title = `${indexToAlpha(c)}${r + 1}: ${val}`;

        td.addEventListener("mousedown", (e) => {
          if (e.button !== 0) return;
          e.preventDefault();
          isDraggingExcel = true;
          excelDragStart = { r, c };
          excelSelection = { r1: r, c1: c, r2: r, c2: c };
          updateExcelSelectionUI();
        });

        td.addEventListener("mouseenter", () => {
          if (!isDraggingExcel || !excelDragStart) return;
          excelSelection = { r1: excelDragStart.r, c1: excelDragStart.c, r2: r, c2: c };
          updateExcelSelectionUI();
        });

        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    updateExcelSelectionUI();
  }

  function cleanSpreadsheetCell(val) {
    if (val === null || val === undefined) return "";
    if (typeof val === "boolean") return String(val);
    if (typeof val === "number") {
      if (!Number.isFinite(val)) return "";
      return Number.isInteger(val) ? val : Number(val.toFixed(8));
    }
    if (val instanceof Date) return val.toISOString();
    return String(val).trim();
  }

  function trimSpreadsheetMatrix(rawRows, maxRows = 200, maxCols = 50) {
    const truncated = rawRows.length > maxRows || rawRows.some((r) => r.length > maxCols);
    const bounded = rawRows.slice(0, maxRows).map((r) => r.slice(0, maxCols).map(cleanSpreadsheetCell));
    let lastRow = -1;
    let lastCol = -1;
    for (let r = 0; r < bounded.length; r++) {
      for (let c = 0; c < bounded[r].length; c++) {
        if (bounded[r][c] !== "" && bounded[r][c] !== null) {
          if (r > lastRow) lastRow = r;
          if (c > lastCol) lastCol = c;
        }
      }
    }
    if (lastRow < 0 || lastCol < 0) return { data: [], truncated };
    const trimmed = [];
    for (let r = 0; r <= lastRow; r++) {
      const row = bounded[r].slice(0, lastCol + 1);
      while (row.length <= lastCol) row.push("");
      trimmed.push(row);
    }
    return { data: trimmed, truncated };
  }

  function inspectSpreadsheetClient(file, arrayBuffer) {
    if (typeof XLSX === "undefined") {
      throw new Error("Spreadsheet parser library (XLSX) failed to load.");
    }
    const lower = (file.name || "").toLowerCase();
    if (!/\.(xlsx|xlsm|xls|csv|tsv|txt)$/.test(lower)) {
      throw new Error("Unsupported file format. Please upload .xlsx, .xlsm, .xls, .csv, or .tsv.");
    }
    const wb = XLSX.read(arrayBuffer, { type: "array", cellDates: true });
    const sheets = wb.SheetNames.map((name) => {
      const ws = wb.Sheets[name];
      const rawMatrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", raw: true });
      const { data, truncated } = trimSpreadsheetMatrix(rawMatrix, 200, 50);
      return {
        name,
        rows: data.length,
        cols: data.length > 0 ? data[0].length : 0,
        data,
        truncated,
      };
    });
    return { filename: file.name, sheets };
  }

  document.getElementById("excelFileInput").addEventListener("change", async (e) => {
    const file = e.target.files[0];
    e.target.value = "";
    if (!file) return;

    showToast("Reading spreadsheet...");
    try {
      const buf = await file.arrayBuffer();
      const data = inspectSpreadsheetClient(file, buf);
      excelWorkbook = data;
      activeSheetIdx = 0;
      el.excelFileName.textContent = `File: ${data.filename} (${data.sheets.length} sheet${data.sheets.length === 1 ? "" : "s"})`;
      el.excelStartWell.value = getFirstSelectedWellId();
      excelSelection = autoDetectSheetRange(data.sheets[0]);
      el.excelModal.classList.remove("hidden");
      renderActiveSheet();
    } catch (err) {
      showToast(`Could not read spreadsheet: ${err.message}`, true);
    }
  });

  el.excelRangeInput.addEventListener("change", () => {
    const parsed = parseExcelRange(el.excelRangeInput.value);
    if (parsed) {
      excelSelection = parsed;
      updateExcelSelectionUI();
    }
  });

  el.chkExcelStripHeaders.addEventListener("change", updateExcelSelectionUI);
  el.excelStartWell.addEventListener("input", updateExcelSelectionUI);

  document.getElementById("btnAutoDetectRange").addEventListener("click", () => {
    if (!excelWorkbook) return;
    const sheet = excelWorkbook.sheets[activeSheetIdx];
    excelSelection = autoDetectSheetRange(sheet);
    updateExcelSelectionUI();
  });

  document.getElementById("btnConfirmExcelImport").addEventListener("click", () => {
    if (!excelWorkbook || !excelSelection) {
      showToast("Please select a cell range in the sheet first", true);
      return;
    }
    const sheet = excelWorkbook.sheets[activeSheetIdx];
    const sel = normalizeSelection(excelSelection);
    const matrix = [];
    for (let r = sel.r1; r <= Math.min(sel.r2, sheet.rows - 1); r++) {
      const row = [];
      for (let c = sel.c1; c <= Math.min(sel.c2, sheet.cols - 1); c++) {
        row.push((sheet.data[r] && sheet.data[r][c]) ?? "");
      }
      matrix.push(row);
    }

    const count = applyMatrixToPlate(matrix, {
      targetField: el.excelTargetField.value,
      startWellStr: el.excelStartWell.value,
      stripHeaders: el.chkExcelStripHeaders.checked,
      markAsSample: el.chkExcelMarkSample.checked,
    });
    if (count > 0) {
      el.excelModal.classList.add("hidden");
      showToast(`Imported ${count} cells from "${sheet.name}"`);
    }
  });

  // ---------- Export PDF / CSV / Save / Load ----------
  document.getElementById("btnExportPdf").addEventListener("click", () => {
    const btn = document.getElementById("btnExportPdf");
    const prevText = btn.textContent;
    btn.disabled = true;
    btn.textContent = "Generating PDF...";
    try {
      const analysis = computeAnalysis();
      window.WellPlatePdf.exportPlatePdf(state, analysis);
      showToast("PDF report downloaded");
    } catch (err) {
      showToast(`PDF export error: ${err.message}`, true);
    } finally {
      btn.disabled = false;
      btn.textContent = prevText;
    }
  });

  document.getElementById("btnExportCsv").addEventListener("click", () => {
    const analysis = computeAnalysis();
    const lines = [["Well", "Role", "Label", "Concentration", "Unit", "Raw Value", "Subtract Blank", "Blank Mean", "Blank-Subtracted Value"]];
    for (const id of getOrderedWellIds()) {
      const w = analysis.wells[id];
      const esc = (v) => `"${String(v ?? "").replace(/"/g, '""')}"`;
      lines.push(
        [
          w.id,
          w.role,
          w.label,
          w.concentration,
          w.unit,
          w.rawNum !== null ? w.rawNum : "",
          w.subtractBlank ? "Yes" : "No",
          w.subtractBlank && analysis.blankMean !== null ? analysis.blankMean : "",
          w.correctedNum !== null ? w.correctedNum : "",
        ].map(esc).join(",")
      );
    }
    const blob = new Blob([lines.join("\n")], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${(state.title || "plate").replace(/[^A-Za-z0-9._-]+/g, "_")}.csv`;
    a.click();
    URL.revokeObjectURL(url);
    showToast("CSV exported");
  });

  document.getElementById("btnSaveJson").addEventListener("click", () => {
    const blob = new Blob([JSON.stringify(state, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${(state.title || "plate-project").replace(/[^A-Za-z0-9._-]+/g, "_")}.json`;
    a.click();
    URL.revokeObjectURL(url);
    showToast("Project JSON saved");
  });

  document.getElementById("jsonFileInput").addEventListener("change", (e) => {
    const file = e.target.files[0];
    e.target.value = "";
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsed = JSON.parse(String(reader.result));
        if (!parsed || !Number.isInteger(parsed.rows) || !Number.isInteger(parsed.cols) || !parsed.wells) {
          throw new Error("Invalid project file structure");
        }
        pushHistory();
        state = parsed;
        pruneSelection();
        saveToLocalStorage();
        renderAll();
        showToast(`Loaded "${file.name}"`);
      } catch (err) {
        showToast(`Failed to load project: ${err.message}`, true);
      }
    };
    reader.readAsText(file);
  });

  // ---------- Global Window & Keyboard Listeners ----------
  window.addEventListener("mouseup", () => {
    isDraggingPlate = false;
    dragStartCoord = null;
    isDraggingExcel = false;
    excelDragStart = null;
  });

  document.querySelectorAll("[data-close-modal]").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.getElementById(btn.dataset.closeModal).classList.add("hidden");
    });
  });

  document.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z") {
      const tag = (document.activeElement && document.activeElement.tagName) || "";
      if (!["INPUT", "TEXTAREA"].includes(tag)) {
        e.preventDefault();
        undo();
      }
      return;
    }

    if (e.key === "Escape") {
      el.excelModal.classList.add("hidden");
      el.pasteModal.classList.add("hidden");
      return;
    }

    const tag = (document.activeElement && document.activeElement.tagName) || "";
    if (["INPUT", "TEXTAREA", "SELECT"].includes(tag)) return;

    if (e.key.toLowerCase() === "b" && selectedIds.size > 0) {
      e.preventDefault();
      document.getElementById("btnMarkBlank").click();
    } else if ((e.key === "Delete" || e.key === "Backspace") && selectedIds.size > 0) {
      e.preventDefault();
      document.getElementById("btnClearSelectedWells").click();
    }
  });

  // ---------- Init ----------
  loadPersistedState().then(() => {
    pruneSelection();
    if (selectedIds.size === 0) selectedIds.add("A1");
    renderAll();
  });
})();
