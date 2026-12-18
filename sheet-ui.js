
/* Segment 3: Multi-Line Editor (Ctrl+Enter New Line), Row/Col Resizers & 60fps Touch Selection */
(() => {
  const app = window.GridApp;
  const {
    SESSION_KEY, MAX_ROWS, MAX_COLS,
    MIN_COL_WIDTH, MAX_COL_WIDTH, MIN_ROW_HEIGHT, MAX_ROW_HEIGHT,
    state, colToLetter, coordToRef, parseRangeStr, getNormRange,
    getActiveSheet, getColWidth, getRowHeight,
    notify, persistSession, pushUndo, undo, redo,
    shiftFormula, evalCell, createSheetObj
  } = app;

  const ROW_HDR_WIDTH = 48;
  const COL_HDR_HEIGHT = 26;

  const bookNameInput = document.getElementById("bookName");
  const cellRefEl = document.getElementById("cellRef");
  const fxInput = document.getElementById("fxInput");
  const gridWrap = document.getElementById("gridWrap");
  const sheetTable = document.getElementById("sheetTable");
  const gridColGroup = document.getElementById("gridColGroup");
  const gridHead = document.getElementById("gridHead");
  const gridBody = document.getElementById("gridBody");
  const selOverlay = document.getElementById("selOverlay");
  const rangeHandle = document.getElementById("rangeHandle");
  const cellEditor = document.getElementById("cellEditor");
  const sheetTabsEl = document.getElementById("sheetTabs");
  const statusCalc = document.getElementById("statusCalc");
  const findBar = document.getElementById("findBar");
  const findInput = document.getElementById("findInput");
  const vCtrlBtn = document.getElementById("vCtrl");
  const vRangeBtn = document.getElementById("vRange");
  const boldBtn = document.getElementById("boldBtn");
  const mobileCtrlTrap = document.getElementById("mobileCtrlTrap");
  const shortcutBar = document.getElementById("shortcutBar");
  const toolbarSlider = document.getElementById("toolbarSlider");

  // Cached DOM references for O(1) access
  let cellMatrix = [];
  let rowEls = [];
  let rowHeaders = [];
  let colHeaders = [];
  let colEls = [];
  let renderedSheetId = null;
  let renderedRows = 0;
  let renderedCols = 0;

  // Floating Multi-line Editor State
  let isEditing = false;
  let editingRow = 0;
  let editingCol = 0;
  let editorDirty = false;
  let lastEditSnapshot = null;

  // Unified Pointer Drag & Resize State
  let activePointerId = null;
  let dragMode = null; // "row" | "col" | "handle" | "cells" | "resize-col" | "resize-row" | null
  let lastPointerType = "touch";
  let dragMoved = false;
  let lastPointerX = 0;
  let lastPointerY = 0;
  let resizeIndex = -1;
  let resizeStartPos = 0;
  let resizeStartSize = 0;
  let activeResizerEl = null;
  let autoScrollRaf = null;

  // --- Dedicated Bottom Toolbar Slider Sync ---
  function syncSliderFromBar() {
    const maxScroll = shortcutBar.scrollWidth - shortcutBar.clientWidth;
    toolbarSlider.value = maxScroll > 0 ? Math.round((shortcutBar.scrollLeft / maxScroll) * 100) : 0;
  }

  toolbarSlider.addEventListener("input", () => {
    const maxScroll = shortcutBar.scrollWidth - shortcutBar.clientWidth;
    if (maxScroll > 0) shortcutBar.scrollLeft = (Number(toolbarSlider.value) / 100) * maxScroll;
  });

  shortcutBar.addEventListener("scroll", syncSliderFromBar, { passive: true });
  window.addEventListener("resize", syncSliderFromBar);

  // --- Dynamic Table Dimensions & Resizing ---
  function updateTotalTableWidth(sheet) {
    let totalW = ROW_HDR_WIDTH;
    for (let c = 0; c < sheet.cols; c++) totalW += getColWidth(sheet, c);
    sheetTable.style.width = `${totalW}px`;
  }

  function applyColumnWidth(c, newW) {
    const sheet = getActiveSheet();
    if (!sheet) return;
    if (!sheet.colWidths) sheet.colWidths = {};
    const clamped = Math.max(MIN_COL_WIDTH, Math.min(MAX_COL_WIDTH, Math.round(newW)));
    sheet.colWidths[c] = clamped;
    if (colEls[c]) colEls[c].style.width = `${clamped}px`;
    updateTotalTableWidth(sheet);
    updateSelectionOverlay(false);
    repositionCellEditor();
  }

  function applyRowHeight(r, newH) {
    const sheet = getActiveSheet();
    if (!sheet) return;
    if (!sheet.rowHeights) sheet.rowHeights = {};
    const clamped = Math.max(MIN_ROW_HEIGHT, Math.min(MAX_ROW_HEIGHT, Math.round(newH)));
    sheet.rowHeights[r] = clamped;
    if (rowEls[r]) rowEls[r].style.height = `${clamped}px`;
    if (rowHeaders[r]) rowHeaders[r].style.height = `${clamped}px`;
    updateSelectionOverlay(false);
    repositionCellEditor();
  }

  function autoFitColumn(c) {
    const sheet = getActiveSheet();
    let maxLen = 6;
    for (let r = 0; r < sheet.rows; r++) {
      const val = String(evalCell(sheet, r, c));
      if (!val) continue;
      for (const line of val.split("\n")) {
        if (line.length > maxLen) maxLen = line.length;
      }
    }
    applyColumnWidth(c, maxLen * 8.2 + 20);
    persistSession();
    pushUndo();
    notify(`Auto-fit Col ${colToLetter(c)}`);
  }

  function autoFitRow(r) {
    const sheet = getActiveSheet();
    let maxLines = 1;
    for (let c = 0; c < sheet.cols; c++) {
      const val = String(evalCell(sheet, r, c));
      if (!val) continue;
      const colW = getColWidth(sheet, c);
      const charsPerLine = Math.max(5, Math.floor((colW - 14) / 7.6));
      let lines = 0;
      for (const seg of val.split("\n")) {
        lines += Math.max(1, Math.ceil(seg.length / charsPerLine));
      }
      if (lines > maxLines) maxLines = lines;
    }
    applyRowHeight(r, Math.max(28, maxLines * 19 + 10));
    persistSession();
    pushUndo();
    notify(`Auto-fit Row ${r + 1}`);
  }

  // --- Selection Overlay & Formula Bar ---
  function resizeFxInput() {
    fxInput.style.height = "auto";
    fxInput.style.height = `${Math.min(76, Math.max(30, fxInput.scrollHeight))}px`;
  }

  function updateSelectionOverlay(scrollIntoView = false) {
    const sheet = getActiveSheet();
    if (!sheet || !cellMatrix.length) return;
    const { r1, r2, c1, c2 } = getNormRange();

    const startTd = cellMatrix[r1] && cellMatrix[r1][c1];
    const endTd = cellMatrix[r2] && cellMatrix[r2][c2];
    if (startTd && endTd) {
      selOverlay.style.left = `${startTd.offsetLeft}px`;
      selOverlay.style.top = `${startTd.offsetTop}px`;
      selOverlay.style.width = `${(endTd.offsetLeft + endTd.offsetWidth) - startTd.offsetLeft}px`;
      selOverlay.style.height = `${(endTd.offsetTop + endTd.offsetHeight) - startTd.offsetTop}px`;
      selOverlay.classList.toggle("single", r1 === r2 && c1 === c2);
    }

    for (let c = 0; c < colHeaders.length; c++) {
      colHeaders[c].classList.toggle("hdr-active", c >= c1 && c <= c2);
    }
    for (let r = 0; r < rowHeaders.length; r++) {
      rowHeaders[r].classList.toggle("hdr-active", r >= r1 && r <= r2);
    }

    if (scrollIntoView) {
      const focusTd = cellMatrix[state.focusRow] && cellMatrix[state.focusRow][state.focusCol];
      if (focusTd) focusTd.scrollIntoView({ block: "nearest", inline: "nearest" });
    }
    syncFormulaAndStatus();
  }

  function syncFormulaAndStatus() {
    const sheet = getActiveSheet();
    if (!sheet) return;
    const { r1, r2, c1, c2 } = getNormRange();
    const isMulti = r1 !== r2 || c1 !== c2;

    if (!isMulti) {
      cellRefEl.textContent = coordToRef(state.anchorRow, state.anchorCol);
    } else if (r1 === 0 && r2 === sheet.rows - 1) {
      cellRefEl.textContent = `${colToLetter(c1)}:${colToLetter(c2)}`;
    } else if (c1 === 0 && c2 === sheet.cols - 1) {
      cellRefEl.textContent = `${r1 + 1}:${r2 + 1}`;
    } else {
      cellRefEl.textContent = `${coordToRef(r1, c1)}:${coordToRef(r2, c2)}`;
    }

    const anchorKey = `${state.anchorRow},${state.anchorCol}`;
    if (document.activeElement !== fxInput) {
      fxInput.value = sheet.cells[anchorKey] || "";
      resizeFxInput();
    }

    const st = (sheet.styles && sheet.styles[anchorKey]) || {};
    boldBtn.classList.toggle("active", Boolean(st.b));

    if (!isMulti) {
      const v = evalCell(sheet, state.anchorRow, state.anchorCol);
      const preview = String(v).replace(/\n/g, " ↵ ");
      statusCalc.textContent = preview === "" ? coordToRef(state.anchorRow, state.anchorCol) : `${coordToRef(state.anchorRow, state.anchorCol)}: ${preview.slice(0, 22)}`;
    } else {
      let sum = 0;
      let numCount = 0;
      const keys = Object.keys(sheet.cells);
      for (let i = 0; i < keys.length; i++) {
        const parts = keys[i].split(",");
        const rr = Number(parts[0]);
        const cc = Number(parts[1]);
        if (rr >= r1 && rr <= r2 && cc >= c1 && cc <= c2) {
          const v = evalCell(sheet, rr, cc);
          if (typeof v === "number" && !isNaN(v)) {
            sum += v;
            numCount++;
          }
        }
      }
      const totalCells = (r2 - r1 + 1) * (c2 - c1 + 1);
      if (numCount > 0) {
        const rSum = Math.round(sum * 1e6) / 1e6;
        const rAvg = Math.round((sum / numCount) * 1e4) / 1e4;
        statusCalc.textContent = `SUM: ${rSum} | AVG: ${rAvg} (${totalCells})`;
      } else {
        statusCalc.textContent = `${totalCells} cells selected`;
      }
    }
  }

  function refreshCellValues() {
    const sheet = getActiveSheet();
    if (!sheet) return;
    if (!sheet.styles) sheet.styles = {};

    for (let r = 0; r < sheet.rows; r++) {
      const rowArr = cellMatrix[r];
      if (!rowArr) continue;
      for (let c = 0; c < sheet.cols; c++) {
        const td = rowArr[c];
        const key = `${r},${c}`;
        const val = evalCell(sheet, r, c);
        const text = String(val);
        if (td._txt !== text) {
          td.textContent = text;
          td._txt = text;
        }
        const st = sheet.styles[key] || {};
        const cls = [
          (typeof val === "string" && val.startsWith("#")) ? "err" : "",
          (typeof val === "number") ? "num" : "",
          st.b ? "bold" : "",
          st.a ? `align-${st.a}` : ""
        ].filter(Boolean).join(" ");
        if (td._cls !== cls) {
          td.className = cls;
          td._cls = cls;
        }
      }
    }
    updateSelectionOverlay(false);
  }

  function renderGrid(forceRebuild = false) {
    const sheet = getActiveSheet();
    if (!sheet) return;
    if (!sheet.styles) sheet.styles = {};
    if (!sheet.colWidths) sheet.colWidths = {};
    if (!sheet.rowHeights) sheet.rowHeights = {};

    if (!forceRebuild && renderedSheetId === sheet.id && renderedRows === sheet.rows && renderedCols === sheet.cols) {
      refreshCellValues();
      return;
    }

    renderedSheetId = sheet.id;
    renderedRows = sheet.rows;
    renderedCols = sheet.cols;
    updateTotalTableWidth(sheet);

    // Build <colgroup> for exact per-column widths
    gridColGroup.innerHTML = "";
    const hdrCol = document.createElement("col");
    hdrCol.style.width = `${ROW_HDR_WIDTH}px`;
    gridColGroup.appendChild(hdrCol);

    colEls = [];
    for (let c = 0; c < sheet.cols; c++) {
      const colEl = document.createElement("col");
      colEl.style.width = `${getColWidth(sheet, c)}px`;
      gridColGroup.appendChild(colEl);
      colEls.push(colEl);
    }

    // Build Header Row with Column Resize Handles
    gridHead.innerHTML = "";
    const hTr = document.createElement("tr");
    const corner = document.createElement("th");
    corner.className = "corner";
    corner.title = "Select All";
    corner.textContent = "◢";
    hTr.appendChild(corner);

    colHeaders = [];
    for (let c = 0; c < sheet.cols; c++) {
      const th = document.createElement("th");
      th.dataset.col = c;
      th.textContent = colToLetter(c);

      const resizer = document.createElement("div");
      resizer.className = "col-resizer";
      resizer.dataset.resizeCol = c;
      resizer.title = "Drag to resize column (double-tap to auto-fit)";
      th.appendChild(resizer);

      hTr.appendChild(th);
      colHeaders.push(th);
    }
    gridHead.appendChild(hTr);

    // Build Body Matrix with Row Resize Handles
    const frag = document.createDocumentFragment();
    cellMatrix = [];
    rowEls = [];
    rowHeaders = [];

    for (let r = 0; r < sheet.rows; r++) {
      const tr = document.createElement("tr");
      const rH = getRowHeight(sheet, r);
      tr.style.height = `${rH}px`;

      const rTh = document.createElement("th");
      rTh.className = "row-hdr";
      rTh.dataset.row = r;
      rTh.style.height = `${rH}px`;
      rTh.textContent = r + 1;

      const rResizer = document.createElement("div");
      rResizer.className = "row-resizer";
      rResizer.dataset.resizeRow = r;
      rResizer.title = "Drag to resize row (double-tap to auto-fit)";
      rTh.appendChild(rResizer);

      tr.appendChild(rTh);
      rowEls.push(tr);
      rowHeaders.push(rTh);

      const rowArr = [];
      for (let c = 0; c < sheet.cols; c++) {
        const td = document.createElement("td");
        td.dataset.r = r;
        td.dataset.c = c;
        td._txt = "";
        td._cls = "";
        tr.appendChild(td);
        rowArr.push(td);
      }
      cellMatrix.push(rowArr);
      frag.appendChild(tr);
    }
    gridBody.innerHTML = "";
    gridBody.appendChild(frag);
    refreshCellValues();
  }

  // --- Persistent Multi-Line Floating Cell Editor ---
  function repositionCellEditor() {
    if (!isEditing) return;
    const td = cellMatrix[editingRow] && cellMatrix[editingRow][editingCol];
    if (!td) return;
    cellEditor.style.left = `${td.offsetLeft}px`;
    cellEditor.style.top = `${td.offsetTop}px`;
    cellEditor.style.width = `${Math.max(td.offsetWidth, 120)}px`;
    cellEditor.style.height = "auto";
    cellEditor.style.height = `${Math.min(240, Math.max(td.offsetHeight, cellEditor.scrollHeight + 4))}px`;
  }

  function openCellEditor(r, c, overrideValue = null, markDirty = false, caretPos = null) {
    const sheet = getActiveSheet();
    if (!sheet) return;
    const td = cellMatrix[r] && cellMatrix[r][c];
    if (!td) return;

    editingRow = r;
    editingCol = c;
    isEditing = true;
    editorDirty = markDirty;

    const raw = sheet.cells[`${r},${c}`] || "";
    const val = overrideValue !== null ? overrideValue : raw;
    cellEditor.value = val;
    fxInput.value = val;
    resizeFxInput();

    cellEditor.style.display = "block";
    repositionCellEditor();
    cellEditor.focus({ preventScroll: true });

    const pos = caretPos !== null ? caretPos : cellEditor.value.length;
    try { cellEditor.setSelectionRange(pos, pos); } catch (_) {}
  }

  function insertNewlineInTextArea(ta) {
    const start = ta.selectionStart ?? ta.value.length;
    const end = ta.selectionEnd ?? ta.value.length;
    ta.value = ta.value.slice(0, start) + "\n" + ta.value.slice(end);
    const nextPos = start + 1;
    try { ta.setSelectionRange(nextPos, nextPos); } catch (_) {}
    return nextPos;
  }

  function commitCellEditor() {
    if (!isEditing) return;
    lastEditSnapshot = {
      r: editingRow,
      c: editingCol,
      selStart: cellEditor.selectionStart ?? cellEditor.value.length,
      selEnd: cellEditor.selectionEnd ?? cellEditor.value.length,
      time: Date.now()
    };

    isEditing = false;
    const val = cellEditor.value;
    const wasDirty = editorDirty;
    editorDirty = false;
    cellEditor.style.display = "none";

    if (!wasDirty) return;

    const sheet = getActiveSheet();
    const key = `${editingRow},${editingCol}`;
    const prev = sheet.cells[key];

    if (val === "") delete sheet.cells[key];
    else sheet.cells[key] = val;

    const lineCount = val.split("\n").length;
    if (lineCount > 1) {
      const neededH = Math.min(MAX_ROW_HEIGHT, lineCount * 19 + 10);
      if (getRowHeight(sheet, editingRow) < neededH) {
        applyRowHeight(editingRow, neededH);
      }
    }

    if (!persistSession()) {
      if (prev === undefined) delete sheet.cells[key];
      else sheet.cells[key] = prev;
    } else {
      pushUndo();
    }
    refreshCellValues();
  }

  function cancelCellEditor() {
    if (!isEditing) return;
    isEditing = false;
    editorDirty = false;
    cellEditor.style.display = "none";
    cellEditor.blur();
    syncFormulaAndStatus();
    notify("Cancelled (Esc)");
  }

  cellEditor.addEventListener("input", () => {
    editorDirty = true;
    fxInput.value = cellEditor.value;
    resizeFxInput();
    repositionCellEditor();
  });

  cellEditor.addEventListener("mousedown", () => { editorDirty = true; });
  cellEditor.addEventListener("blur", () => { commitCellEditor(); });

  cellEditor.addEventListener("beforeinput", (e) => {
    if (e.inputType === "insertLineBreak") {
      if (state.ctrlState > 0) {
        if (state.ctrlState === 1) setCtrlState(0);
        editorDirty = true;
        setTimeout(() => {
          fxInput.value = cellEditor.value;
          resizeFxInput();
          repositionCellEditor();
        }, 0);
      } else {
        e.preventDefault();
        const nextR = editingRow + 1;
        const curC = editingCol;
        commitCellEditor();
        setSingleCell(nextR, curC, true);
      }
    }
  });

  cellEditor.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      e.preventDefault();
      cancelCellEditor();
      return;
    }
    if (e.key === "Enter") {
      e.preventDefault();
      if (e.ctrlKey || e.metaKey || e.altKey || state.ctrlState > 0) {
        if (state.ctrlState === 1) setCtrlState(0);
        editorDirty = true;
        insertNewlineInTextArea(cellEditor);
        fxInput.value = cellEditor.value;
        resizeFxInput();
        repositionCellEditor();
        return;
      }
      const nextR = editingRow + 1;
      const curC = editingCol;
      commitCellEditor();
      setSingleCell(nextR, curC, true);
      return;
    }
    if (e.key === "Tab") {
      e.preventDefault();
      const curR = editingRow;
      const nextC = editingCol + (e.shiftKey ? -1 : 1);
      commitCellEditor();
      setSingleCell(curR, nextC, true);
      return;
    }

    if ((e.ctrlKey || e.metaKey) && e.key.length === 1) {
      const k = e.key.toLowerCase();
      if (!editorDirty || ["s", "d", "r", "f", "b"].includes(k)) {
        if (executeCtrlShortcut(k)) {
          e.preventDefault();
          return;
        }
      }
    }

    if (!editorDirty && ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(e.key)) {
      e.preventDefault();
      const extend = e.shiftKey || state.rangeMode;
      const r = extend ? state.focusRow : editingRow;
      const c = extend ? state.focusCol : editingCol;
      commitCellEditor();
      const move = extend ? extendSelectionTo : setSingleCell;
      if (e.key === "ArrowUp") move(r - 1, c, true);
      else if (e.key === "ArrowDown") move(r + 1, c, true);
      else if (e.key === "ArrowLeft") move(r, c - 1, true);
      else if (e.key === "ArrowRight") move(r, c + 1, true);
    }
  });

  // --- Selection Helpers ---
  function setSingleCell(r, c, scrollIntoView = true) {
    commitCellEditor();
    const sheet = getActiveSheet();
    if (!sheet) return;
    const nr = Math.max(0, Math.min(sheet.rows - 1, r));
    const nc = Math.max(0, Math.min(sheet.cols - 1, c));
    state.anchorRow = state.focusRow = nr;
    state.anchorCol = state.focusCol = nc;
    updateSelectionOverlay(scrollIntoView);
  }

  function extendSelectionTo(r, c, scrollIntoView = true) {
    commitCellEditor();
    const sheet = getActiveSheet();
    if (!sheet) return;
    state.focusRow = Math.max(0, Math.min(sheet.rows - 1, r));
    state.focusCol = Math.max(0, Math.min(sheet.cols - 1, c));
    updateSelectionOverlay(scrollIntoView);
  }

  function selectColumnRange(col, extend = false) {
    commitCellEditor();
    const sheet = getActiveSheet();
    if (!sheet) return;
    const targetCol = Math.max(0, Math.min(sheet.cols - 1, col));
    state.anchorRow = 0;
    state.focusRow = sheet.rows - 1;
    if (extend) state.focusCol = targetCol;
    else state.anchorCol = state.focusCol = targetCol;
    updateSelectionOverlay(false);
  }

  function selectRowRange(row, extend = false) {
    commitCellEditor();
    const sheet = getActiveSheet();
    if (!sheet) return;
    const targetRow = Math.max(0, Math.min(sheet.rows - 1, row));
    state.anchorCol = 0;
    state.focusCol = sheet.cols - 1;
    if (extend) state.focusRow = targetRow;
    else state.anchorRow = state.focusRow = targetRow;
    updateSelectionOverlay(false);
  }

  function promptAndSelectRange() {
    commitCellEditor();
    const sheet = getActiveSheet();
    const { r1, r2, c1, c2 } = getNormRange();
    const currentStr = `${coordToRef(r1, c1)}:${coordToRef(r2, c2)}`;
    const input = prompt("Enter cells, rows, or cols (e.g. A1:D6, 2:5, B:D):", currentStr);
    if (!input) return;
    const parsed = parseRangeStr(input, sheet.rows - 1, sheet.cols - 1);
    if (!parsed) return notify("Invalid range (use A1:C5, 2:5, or B:D)", true);

    const maxR = Math.max(parsed.start.r, parsed.end.r);
    const maxC = Math.max(parsed.start.c, parsed.end.c);
    if (maxR >= sheet.rows) sheet.rows = Math.min(MAX_ROWS, maxR + 5);
    if (maxC >= sheet.cols) sheet.cols = Math.min(MAX_COLS, maxC + 2);

    state.anchorRow = Math.min(sheet.rows - 1, parsed.start.r);
    state.anchorCol = Math.min(sheet.cols - 1, parsed.start.c);
    state.focusRow = Math.min(sheet.rows - 1, parsed.end.r);
    state.focusCol = Math.min(sheet.cols - 1, parsed.end.c);
    renderGrid();
    const nr = getNormRange();
    notify(`Selected ${coordToRef(nr.r1, nr.c1)}:${coordToRef(nr.r2, nr.c2)}`);
  }

  function selectAllCells() {
    commitCellEditor();
    const sh = getActiveSheet();
    state.anchorRow = 0;
    state.anchorCol = 0;
    state.focusRow = sh.rows - 1;
    state.focusCol = sh.cols - 1;
    updateSelectionOverlay(false);
    notify(`Selected all (${sh.rows}×${sh.cols})`);
  }

  // --- Accurate Variable-Size Pointer-to-Grid Lookup + Auto-Scroll ---
  function pointerToGridCoords(clientX, clientY) {
    const sheet = getActiveSheet();
    const wrapRect = gridWrap.getBoundingClientRect();
    const relX = clientX - wrapRect.left + gridWrap.scrollLeft;
    const relY = clientY - wrapRect.top + gridWrap.scrollTop;

    let r = sheet.rows - 1;
    let accY = COL_HDR_HEIGHT;
    for (let i = 0; i < sheet.rows; i++) {
      accY += getRowHeight(sheet, i);
      if (relY < accY) { r = i; break; }
    }
    if (relY < COL_HDR_HEIGHT) r = 0;

    let c = sheet.cols - 1;
    let accX = ROW_HDR_WIDTH;
    for (let j = 0; j < sheet.cols; j++) {
      accX += getColWidth(sheet, j);
      if (relX < accX) { c = j; break; }
    }
    if (relX < ROW_HDR_WIDTH) c = 0;

    return { r, c };
  }

  function applyPointerDrag() {
    if (!dragMode) return;

    if (dragMode === "resize-col") {
      applyColumnWidth(resizeIndex, resizeStartSize + (lastPointerX - resizeStartPos));
      return;
    }
    if (dragMode === "resize-row") {
      applyRowHeight(resizeIndex, resizeStartSize + (lastPointerY - resizeStartPos));
      return;
    }

    const { r, c } = pointerToGridCoords(lastPointerX, lastPointerY);
    if (dragMode === "row") {
      if (r !== state.focusRow) {
        dragMoved = true;
        state.focusRow = r;
        updateSelectionOverlay(false);
      }
    } else if (dragMode === "col") {
      if (c !== state.focusCol) {
        dragMoved = true;
        state.focusCol = c;
        updateSelectionOverlay(false);
      }
    } else if (dragMode === "handle" || dragMode === "cells") {
      if (r !== state.focusRow || c !== state.focusCol) {
        dragMoved = true;
        state.focusRow = r;
        state.focusCol = c;
        updateSelectionOverlay(false);
      }
    }
  }

  function stepAutoScroll() {
    if (!dragMode || dragMode === "resize-col" || dragMode === "resize-row") {
      autoScrollRaf = null;
      return;
    }
    const rect = gridWrap.getBoundingClientRect();
    const edge = 44;
    let dx = 0;
    let dy = 0;

    if (dragMode !== "col") {
      if (lastPointerY < rect.top + COL_HDR_HEIGHT + edge) dy = -10;
      else if (lastPointerY > rect.bottom - edge) dy = 10;
    }
    if (dragMode !== "row") {
      if (lastPointerX < rect.left + ROW_HDR_WIDTH + edge) dx = -12;
      else if (lastPointerX > rect.right - edge) dx = 12;
    }

    if (dx !== 0 || dy !== 0) {
      gridWrap.scrollLeft += dx;
      gridWrap.scrollTop += dy;
      applyPointerDrag();
      autoScrollRaf = requestAnimationFrame(stepAutoScroll);
    } else {
      autoScrollRaf = null;
    }
  }

  function ensureAutoScroll() {
    if (!autoScrollRaf && dragMode !== "resize-col" && dragMode !== "resize-row") {
      autoScrollRaf = requestAnimationFrame(stepAutoScroll);
    }
  }

  function endPointerDrag() {
    if (dragMode === "resize-col" || dragMode === "resize-row") {
      if (activeResizerEl) activeResizerEl.classList.remove("resizing");
      activeResizerEl = null;
      persistSession();
      pushUndo();
    }
    dragMode = null;
    activePointerId = null;
    if (autoScrollRaf) {
      cancelAnimationFrame(autoScrollRaf);
      autoScrollRaf = null;
    }
  }

  // Column Header Pointer Down (Resize Handle OR Column Selection)
  gridHead.addEventListener("pointerdown", (e) => {
    if (e.button !== 0 && e.pointerType === "mouse") return;

    const colResizer = e.target.closest(".col-resizer");
    if (colResizer) {
      e.preventDefault();
      e.stopPropagation();
      const c = Number(colResizer.dataset.resizeCol);
      activePointerId = e.pointerId;
      dragMode = "resize-col";
      resizeIndex = c;
      resizeStartPos = e.clientX;
      resizeStartSize = getColWidth(getActiveSheet(), c);
      activeResizerEl = colResizer;
      colResizer.classList.add("resizing");
      return;
    }

    if (e.target.classList.contains("corner")) {
      e.preventDefault();
      return selectAllCells();
    }
    const th = e.target.closest("th[data-col]");
    if (!th) return;
    e.preventDefault();
    const col = Number(th.dataset.col);
    const extend = e.shiftKey || state.rangeMode;
    selectColumnRange(col, extend);
    activePointerId = e.pointerId;
    dragMode = "col";
    dragMoved = false;
    lastPointerX = e.clientX;
    lastPointerY = e.clientY;
  });

  gridHead.addEventListener("dblclick", (e) => {
    const colResizer = e.target.closest(".col-resizer");
    if (colResizer) {
      e.preventDefault();
      autoFitColumn(Number(colResizer.dataset.resizeCol));
    }
  });

  // Blue Corner Handle Pointer Drag
  rangeHandle.addEventListener("pointerdown", (e) => {
    e.preventDefault();
    e.stopPropagation();
    commitCellEditor();
    activePointerId = e.pointerId;
    dragMode = "handle";
    dragMoved = false;
    lastPointerX = e.clientX;
    lastPointerY = e.clientY;
  });

  // Grid Body Pointer Down (Row Resizer + Row Header Selection + Cell Drag)
  gridBody.addEventListener("pointerdown", (e) => {
    lastPointerType = e.pointerType;
    if (e.button !== 0 && e.pointerType === "mouse") return;

    const rowResizer = e.target.closest(".row-resizer");
    if (rowResizer) {
      e.preventDefault();
      e.stopPropagation();
      const r = Number(rowResizer.dataset.resizeRow);
      activePointerId = e.pointerId;
      dragMode = "resize-row";
      resizeIndex = r;
      resizeStartPos = e.clientY;
      resizeStartSize = getRowHeight(getActiveSheet(), r);
      activeResizerEl = rowResizer;
      rowResizer.classList.add("resizing");
      return;
    }

    const rowTh = e.target.closest("th.row-hdr");
    if (rowTh) {
      e.preventDefault();
      const row = Number(rowTh.dataset.row);
      const extend = e.shiftKey || state.rangeMode;
      selectRowRange(row, extend);
      activePointerId = e.pointerId;
      dragMode = "row";
      dragMoved = false;
      lastPointerX = e.clientX;
      lastPointerY = e.clientY;
      return;
    }

    const td = e.target.closest("td[data-r]");
    if (!td) return;
    const r = Number(td.dataset.r);
    const c = Number(td.dataset.c);

    if (state.rangeMode || e.shiftKey) {
      e.preventDefault();
      extendSelectionTo(r, c, false);
      activePointerId = e.pointerId;
      dragMode = "cells";
      dragMoved = true;
      lastPointerX = e.clientX;
      lastPointerY = e.clientY;
      return;
    }

    if (e.pointerType === "mouse") {
      setSingleCell(r, c, false);
      activePointerId = e.pointerId;
      dragMode = "cells";
      dragMoved = false;
      lastPointerX = e.clientX;
      lastPointerY = e.clientY;
    }
  });

  // Double-click — Auto-fit row resizer OR open cell editor on laptop
  gridBody.addEventListener("dblclick", (e) => {
    const rowResizer = e.target.closest(".row-resizer");
    if (rowResizer) {
      e.preventDefault();
      autoFitRow(Number(rowResizer.dataset.resizeRow));
      return;
    }
    const td = e.target.closest("td[data-r]");
    if (!td) return;
    const r = Number(td.dataset.r);
    const c = Number(td.dataset.c);
    setSingleCell(r, c, false);
    openCellEditor(r, c);
  });

  window.addEventListener("pointermove", (e) => {
    if (!dragMode || e.pointerId !== activePointerId) return;
    e.preventDefault();
    lastPointerX = e.clientX;
    lastPointerY = e.clientY;
    applyPointerDrag();
    ensureAutoScroll();
  }, { passive: false });

  window.addEventListener("pointerup", (e) => {
    if (e.pointerId === activePointerId) endPointerDrag();
  });

  window.addEventListener("pointercancel", (e) => {
    if (e.pointerId === activePointerId) endPointerDrag();
  });

  // Cell Click — Laptop: select only | Mobile/Touch: select & open editor immediately
  gridBody.addEventListener("click", (e) => {
    if (dragMoved) {
      dragMoved = false;
      return;
    }
    const td = e.target.closest("td[data-r]");
    if (!td) return;
    if (e.shiftKey || state.rangeMode) return;

    const r = Number(td.dataset.r);
    const c = Number(td.dataset.c);
    setSingleCell(r, c, false);

    if (lastPointerType !== "mouse") {
      openCellEditor(r, c);
    }
  });

  cellRefEl.addEventListener("click", promptAndSelectRange);

  // --- Multi-Line Formula Bar Input ---
  fxInput.addEventListener("focus", () => {
    if (isEditing) commitCellEditor();
    resizeFxInput();
  });

  fxInput.addEventListener("input", resizeFxInput);

  fxInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      if (e.ctrlKey || e.metaKey || e.altKey || state.ctrlState > 0) {
        if (state.ctrlState === 1) setCtrlState(0);
        insertNewlineInTextArea(fxInput);
        resizeFxInput();
        return;
      }
      const sheet = getActiveSheet();
      const key = `${state.anchorRow},${state.anchorCol}`;
      const val = fxInput.value;
      if (val === "") delete sheet.cells[key];
      else sheet.cells[key] = val;

      const lines = val.split("\n").length;
      if (lines > 1) {
        const neededH = Math.min(MAX_ROW_HEIGHT, lines * 19 + 10);
        if (getRowHeight(sheet, state.anchorRow) < neededH) applyRowHeight(state.anchorRow, neededH);
      }

      persistSession();
      pushUndo();
      refreshCellValues();
      fxInput.blur();
      setSingleCell(state.anchorRow + 1, state.anchorCol);
    } else if (e.key === "Escape") {
      e.preventDefault();
      syncFormulaAndStatus();
      fxInput.blur();
    }
  });

  fxInput.addEventListener("change", () => {
    const sheet = getActiveSheet();
    const key = `${state.anchorRow},${state.anchorCol}`;
    const val = fxInput.value;
    if (val === "") delete sheet.cells[key];
    else sheet.cells[key] = val;
    const lines = val.split("\n").length;
    if (lines > 1) {
      const neededH = Math.min(MAX_ROW_HEIGHT, lines * 19 + 10);
      if (getRowHeight(sheet, state.anchorRow) < neededH) applyRowHeight(state.anchorRow, neededH);
    }
    persistSession();
    pushUndo();
    refreshCellValues();
  });

  // --- Range Fill, Clear & Formatting ---
  function fillDown() {
    commitCellEditor();
    const sheet = getActiveSheet();
    const { r1, r2, c1, c2 } = getNormRange();
    const prevCells = { ...sheet.cells };

    if (r2 > r1) {
      for (let c = c1; c <= c2; c++) {
        const srcRaw = sheet.cells[`${r1},${c}`] || "";
        for (let r = r1 + 1; r <= r2; r++) {
          const dstKey = `${r},${c}`;
          if (srcRaw === "") delete sheet.cells[dstKey];
          else sheet.cells[dstKey] = shiftFormula(srcRaw, r - r1, 0);
        }
      }
    } else {
      if (r1 === 0) return notify("Nothing above row 1 to fill down");
      for (let c = c1; c <= c2; c++) {
        const srcRaw = sheet.cells[`${r1 - 1},${c}`] || "";
        const dstKey = `${r1},${c}`;
        if (srcRaw === "") delete sheet.cells[dstKey];
        else sheet.cells[dstKey] = shiftFormula(srcRaw, 1, 0);
      }
    }

    if (!persistSession()) {
      sheet.cells = prevCells;
      return;
    }
    pushUndo();
    refreshCellValues();
    notify("Filled Down (Ctrl+D)");
  }

  function fillRight() {
    commitCellEditor();
    const sheet = getActiveSheet();
    const { r1, r2, c1, c2 } = getNormRange();
    const prevCells = { ...sheet.cells };

    if (c2 > c1) {
      for (let r = r1; r <= r2; r++) {
        const srcRaw = sheet.cells[`${r},${c1}`] || "";
        for (let c = c1 + 1; c <= c2; c++) {
          const dstKey = `${r},${c}`;
          if (srcRaw === "") delete sheet.cells[dstKey];
          else sheet.cells[dstKey] = shiftFormula(srcRaw, 0, c - c1);
        }
      }
    } else {
      if (c1 === 0) return notify("Nothing left of col A to fill right");
      for (let r = r1; r <= r2; r++) {
        const srcRaw = sheet.cells[`${r},${c1 - 1}`] || "";
        const dstKey = `${r},${c1}`;
        if (srcRaw === "") delete sheet.cells[dstKey];
        else sheet.cells[dstKey] = shiftFormula(srcRaw, 0, 1);
      }
    }

    if (!persistSession()) {
      sheet.cells = prevCells;
      return;
    }
    pushUndo();
    refreshCellValues();
    notify("Filled Right (Ctrl+R)");
  }

  function clearSelectedRange() {
    commitCellEditor();
    const sheet = getActiveSheet();
    const { r1, r2, c1, c2 } = getNormRange();
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) delete sheet.cells[`${r},${c}`];
    }
    persistSession();
    pushUndo();
    refreshCellValues();
    notify("Cleared selection");
  }

  function toggleRangeBold() {
    commitCellEditor();
    const sheet = getActiveSheet();
    if (!sheet.styles) sheet.styles = {};
    const { r1, r2, c1, c2 } = getNormRange();
    const anchorKey = `${state.anchorRow},${state.anchorCol}`;
    const makeBold = !(sheet.styles[anchorKey] && sheet.styles[anchorKey].b);

    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const k = `${r},${c}`;
        const st = sheet.styles[k] || {};
        if (makeBold) st.b = 1;
        else delete st.b;
        if (!st.b && !st.a) delete sheet.styles[k];
        else sheet.styles[k] = st;
      }
    }
    persistSession();
    refreshCellValues();
  }

  function cycleRangeAlign() {
    commitCellEditor();
    const sheet = getActiveSheet();
    if (!sheet.styles) sheet.styles = {};
    const { r1, r2, c1, c2 } = getNormRange();
    const anchorKey = `${state.anchorRow},${state.anchorCol}`;
    const cur = sheet.styles[anchorKey] && sheet.styles[anchorKey].a;
    const order = [undefined, "left", "center", "right"];
    const next = order[(order.indexOf(cur) + 1) % order.length];

    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const k = `${r},${c}`;
        const st = sheet.styles[k] || {};
        if (next) st.a = next;
        else delete st.a;
        if (!st.b && !st.a) delete sheet.styles[k];
        else sheet.styles[k] = st;
      }
    }
    persistSession();
    refreshCellValues();
    notify(`Align: ${next || "auto"}`);
  }

  // --- Find Bar ---
  function toggleFind(force) {
    commitCellEditor();
    const open = force !== undefined ? force : !findBar.classList.contains("open");
    findBar.classList.toggle("open", open);
    if (open) {
      findInput.focus();
      findInput.select();
    }
  }

  function findNextInSheet() {
    const q = findInput.value.trim().toLowerCase();
    if (!q) return;
    const sheet = getActiveSheet();
    const total = sheet.rows * sheet.cols;
    const startIdx = state.anchorRow * sheet.cols + state.anchorCol + 1;

    for (let step = 0; step < total; step++) {
      const idx = (startIdx + step) % total;
      const r = Math.floor(idx / sheet.cols);
      const c = idx % sheet.cols;
      const raw = String(sheet.cells[`${r},${c}`] || "").toLowerCase();
      const val = String(evalCell(sheet, r, c)).toLowerCase();
      if (raw.includes(q) || val.includes(q)) {
        setSingleCell(r, c, true);
        return notify(`Found ${coordToRef(r, c)}`);
      }
    }
    notify("Not found", true);
  }

  // --- Mobile Modifier & Shortcut Dispatcher ---
  function setCtrlState(val) {
    state.ctrlState = val;
    vCtrlBtn.classList.toggle("armed", val > 0);
    vCtrlBtn.classList.toggle("locked", val === 2);
    vCtrlBtn.textContent = val === 2 ? "Ctrl [LOCK]" : (val === 1 ? "Ctrl *" : "Ctrl");
  }

  function setRangeMode(on) {
    state.rangeMode = on;
    vRangeBtn.classList.toggle("armed", on);
    vRangeBtn.textContent = on ? "Range *" : "Range";
    gridWrap.classList.toggle("range-mode", on);
    if (on) commitCellEditor();
  }

  function handleEsc() {
    if (state.ctrlState > 0) { setCtrlState(0); return notify("Ctrl off"); }
    if (state.rangeMode) { setRangeMode(false); return notify("Range mode off"); }
    if (isEditing) return cancelCellEditor();
    if (findBar.classList.contains("open")) return toggleFind(false);
    const { r1, r2, c1, c2 } = getNormRange();
    if (r1 !== r2 || c1 !== c2) {
      setSingleCell(state.anchorRow, state.anchorCol, false);
      return notify("Selection collapsed");
    }
    if (document.activeElement) document.activeElement.blur();
  }

  function executeCtrlShortcut(key) {
    switch (key) {
      case "d": fillDown(); return true;
      case "r": fillRight(); return true;
      case "c": commitCellEditor(); app.copySelection(); return true;
      case "v": commitCellEditor(); app.pasteClipboard(); return true;
      case "s": commitCellEditor(); app.exportXlsx(); return true;
      case "f": toggleFind(); return true;
      case "z": commitCellEditor(); undo(); return true;
      case "y": commitCellEditor(); redo(); return true;
      case "b": toggleRangeBold(); return true;
      case "a": selectAllCells(); return true;
      default: return false;
    }
  }

  document.addEventListener("keydown", (e) => {
    if (e.target === cellEditor || e.target === fxInput) return;
    if (e.key === "Escape") { e.preventDefault(); return handleEsc(); }

    const isOtherInput = document.activeElement &&
      document.activeElement !== mobileCtrlTrap &&
      ["INPUT", "TEXTAREA"].includes(document.activeElement.tagName);

    if ((e.ctrlKey || e.metaKey || state.ctrlState > 0) && e.key.length === 1) {
      if (executeCtrlShortcut(e.key.toLowerCase())) {
        e.preventDefault();
        if (state.ctrlState === 1) setCtrlState(0);
        return;
      }
    }

    if (isOtherInput) return;

    const extend = e.shiftKey || state.rangeMode;
    const move = extend ? extendSelectionTo : setSingleCell;
    const curR = extend ? state.focusRow : state.anchorRow;
    const curC = extend ? state.focusCol : state.anchorCol;

    if (e.key === "ArrowUp") { e.preventDefault(); move(curR - 1, curC); }
    else if (e.key === "ArrowDown") { e.preventDefault(); move(curR + 1, curC); }
    else if (e.key === "ArrowLeft") { e.preventDefault(); move(curR, curC - 1); }
    else if (e.key === "ArrowRight") { e.preventDefault(); move(curR, curC + 1); }
    else if (e.key === "Tab") { e.preventDefault(); setSingleCell(state.anchorRow, state.anchorCol + (e.shiftKey ? -1 : 1)); }
    else if (e.key === "Enter" || e.key === "F2") {
      e.preventDefault();
      if (e.key === "Enter" && (e.ctrlKey || e.metaKey || state.ctrlState > 0)) {
        if (state.ctrlState === 1) setCtrlState(0);
        const raw = getActiveSheet().cells[`${state.anchorRow},${state.anchorCol}`] || "";
        openCellEditor(state.anchorRow, state.anchorCol, raw + "\n", true);
      } else {
        openCellEditor(state.anchorRow, state.anchorCol);
      }
    }
    else if (e.key === "Delete" || e.key === "Backspace") { e.preventDefault(); clearSelectedRange(); }
    else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
      e.preventDefault();
      openCellEditor(state.anchorRow, state.anchorCol, e.key, true);
    }
  });

  mobileCtrlTrap.addEventListener("beforeinput", (e) => {
    if (state.ctrlState > 0 && e.data && e.data.length === 1) {
      const ran = executeCtrlShortcut(e.data.toLowerCase());
      if (state.ctrlState === 1) setCtrlState(0);
      mobileCtrlTrap.blur();
      if (ran) e.preventDefault();
    }
  });

  // Bottom Shortcut Bar Buttons
  const bindBtn = (id, fn) => { document.getElementById(id).addEventListener("click", fn); };

  bindBtn("vCtrl", () => {
    const now = Date.now();
    const wasJustEditing = lastEditSnapshot && (now - lastEditSnapshot.time) < 400;

    if (state.ctrlState === 0) {
      setCtrlState(1);
      if (wasJustEditing) {
        const sh = getActiveSheet();
        const val = sh.cells[`${lastEditSnapshot.r},${lastEditSnapshot.c}`] || "";
        openCellEditor(lastEditSnapshot.r, lastEditSnapshot.c, val, true, lastEditSnapshot.selStart);
        notify("Ctrl armed — tap Enter for new line");
      } else {
        mobileCtrlTrap.focus();
        notify("Ctrl armed (D, C, V, Z, Y, B, F, S, A)");
      }
    } else if (state.ctrlState === 1 && (now - state.lastCtrlTap) < 450) {
      setCtrlState(2);
      mobileCtrlTrap.focus();
      notify("Ctrl locked");
    } else {
      setCtrlState(0);
      mobileCtrlTrap.blur();
      notify("Ctrl off");
    }
    state.lastCtrlTap = now;
  });

  bindBtn("vEsc", handleEsc);

  bindBtn("vNewLine", () => {
    const now = Date.now();
    const sh = getActiveSheet();
    const useSnap = lastEditSnapshot && (now - lastEditSnapshot.time) < 400;
    const r = useSnap ? lastEditSnapshot.r : state.anchorRow;
    const c = useSnap ? lastEditSnapshot.c : state.anchorCol;
    const raw = sh.cells[`${r},${c}`] || "";
    const start = useSnap ? Math.min(raw.length, lastEditSnapshot.selStart) : raw.length;
    const end = useSnap ? Math.min(raw.length, lastEditSnapshot.selEnd) : raw.length;
    const nextVal = raw.slice(0, start) + "\n" + raw.slice(end);
    openCellEditor(r, c, nextVal, true, start + 1);
  });

  bindBtn("vRange", () => {
    const next = !state.rangeMode;
    setRangeMode(next);
    if (next) notify("Range ON — drag across cells or rows");
  });
  bindBtn("vSelectBox", promptAndSelectRange);
  bindBtn("vCopy", () => { commitCellEditor(); app.copySelection(); });
  bindBtn("vPaste", () => { commitCellEditor(); app.pasteClipboard(); });
  bindBtn("vFillD", fillDown);
  bindBtn("vFillR", fillRight);
  bindBtn("vAll", selectAllCells);
  bindBtn("vEdit", () => openCellEditor(state.anchorRow, state.anchorCol));
  bindBtn("vEq", () => {
    const sh = getActiveSheet();
    const raw = sh.cells[`${state.anchorRow},${state.anchorCol}`] || "";
    const nextVal = raw.startsWith("=") ? raw : ("=" + raw);
    openCellEditor(state.anchorRow, state.anchorCol, nextVal, true);
  });
  bindBtn("vFind", () => toggleFind());
  bindBtn("vDel", clearSelectedRange);

  // Sheet Tabs & Ribbon Wiring
  function renderTabs() {
    sheetTabsEl.innerHTML = "";
    const addBtn = document.createElement("button");
    addBtn.type = "button";
    addBtn.className = "add-sheet-btn";
    addBtn.textContent = "+";
    addBtn.title = "Add Sheet";
    addBtn.onclick = () => {
      commitCellEditor();
      if (state.workbook.sheets.length >= 12) return notify("Max 12 sheets", true);
      const ns = createSheetObj(`Sheet${state.workbook.sheets.length + 1}`);
      state.workbook.sheets.push(ns);
      state.workbook.activeSheetId = ns.id;
      state.anchorRow = state.focusRow = 0;
      state.anchorCol = state.focusCol = 0;
      if (persistSession(true)) {
        pushUndo();
        renderAll();
        notify(`Added ${ns.title}`);
      }
    };
    sheetTabsEl.appendChild(addBtn);

    for (const s of state.workbook.sheets) {
      const tab = document.createElement("button");
      tab.type = "button";
      tab.className = "stab" + (s.id === state.workbook.activeSheetId ? " active" : "");
      tab.textContent = s.title;
      tab.onclick = () => {
        commitCellEditor();
        state.workbook.activeSheetId = s.id;
        state.anchorRow = state.focusRow = 0;
        state.anchorCol = state.focusCol = 0;
        persistSession();
        renderAll();
      };
      sheetTabsEl.appendChild(tab);
    }
  }

  function renderAll() {
    bookNameInput.value = state.workbook.name;
    renderTabs();
    renderGrid(true);
    syncSliderFromBar();
  }

  document.getElementById("dlXlsxBtn").addEventListener("click", () => { commitCellEditor(); app.exportXlsx(); });
  document.getElementById("dlCsvBtn").addEventListener("click", () => { commitCellEditor(); app.exportCsv(); });
  document.getElementById("dlTsvBtn").addEventListener("click", () => { commitCellEditor(); app.exportTsv(); });
  document.getElementById("dlOdsBtn").addEventListener("click", () => { commitCellEditor(); app.exportOds(); });
  document.getElementById("dlJsonBtn").addEventListener("click", () => { commitCellEditor(); app.exportJson(); });
  document.getElementById("dlHtmlBtn").addEventListener("click", () => { commitCellEditor(); app.exportHtml(); });
  document.getElementById("undoBtn").addEventListener("click", () => { commitCellEditor(); undo(); });
  document.getElementById("redoBtn").addEventListener("click", () => { commitCellEditor(); redo(); });
  document.getElementById("boldBtn").addEventListener("click", toggleRangeBold);
  document.getElementById("alignBtn").addEventListener("click", cycleRangeAlign);

  document.getElementById("addRowBtn").addEventListener("click", () => {
    commitCellEditor();
    const sh = getActiveSheet();
    if (sh.rows >= MAX_ROWS) return notify(`Max ${MAX_ROWS} rows`, true);
    sh.rows = Math.min(MAX_ROWS, sh.rows + 10);
    persistSession();
    renderGrid(true);
  });

  document.getElementById("addColBtn").addEventListener("click", () => {
    commitCellEditor();
    const sh = getActiveSheet();
    if (sh.cols >= MAX_COLS) return notify("Max 26 columns (A–Z)", true);
    sh.cols = Math.min(MAX_COLS, sh.cols + 4);
    persistSession();
    renderGrid(true);
  });

  document.getElementById("renameSheetBtn").addEventListener("click", () => {
    const sh = getActiveSheet();
    const next = prompt("Rename sheet:", sh.title);
    if (!next || !next.trim()) return;
    sh.title = next.trim().slice(0, 24);
    persistSession();
    renderTabs();
  });

  document.getElementById("delSheetBtn").addEventListener("click", () => {
    commitCellEditor();
    if (state.workbook.sheets.length <= 1) return notify("Cannot delete only sheet", true);
    state.workbook.sheets = state.workbook.sheets.filter(s => s.id !== state.workbook.activeSheetId);
    state.workbook.activeSheetId = state.workbook.sheets[0].id;
    state.anchorRow = state.focusRow = 0;
    state.anchorCol = state.focusCol = 0;
    persistSession(true);
    pushUndo();
    renderAll();
  });

  document.getElementById("resetBookBtn").addEventListener("click", () => {
    commitCellEditor();
    const s1 = createSheetObj("Sheet1");
    state.workbook = { name: "Untitled spreadsheet", activeSheetId: s1.id, sheets: [s1] };
    state.anchorRow = state.focusRow = 0;
    state.anchorCol = state.focusCol = 0;
    persistSession(true);
    pushUndo();
    renderAll();
    notify("New spreadsheet");
  });

  bookNameInput.addEventListener("change", () => {
    state.workbook.name = bookNameInput.value.trim() || "Untitled spreadsheet";
    persistSession();
  });

  document.getElementById("findNextBtn").addEventListener("click", findNextInSheet);
  document.getElementById("closeFindBtn").addEventListener("click", () => toggleFind(false));
  findInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") { e.preventDefault(); findNextInSheet(); }
    if (e.key === "Escape") { e.preventDefault(); toggleFind(false); }
  });

  // Warn before closing tab or leaving site, but allow seamless internal Docs navigation
  let allowInternalNav = false;
  const docsLink = document.getElementById("docsLink");
  if (docsLink) {
    docsLink.addEventListener("click", () => { allowInternalNav = true; });
  }

  window.addEventListener("beforeunload", (e) => {
    if (allowInternalNav) return;
    e.preventDefault();
    e.returnValue = "";
  });

  app.renderGrid = renderGrid;
  app.renderAll = renderAll;

  // Boot Session
  try {
    const saved = sessionStorage.getItem(SESSION_KEY);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (parsed && Array.isArray(parsed.sheets) && parsed.sheets.length) {
        state.workbook = parsed;
        pushUndo();
        persistSession(true);
        renderAll();
        return;
      }
    }
  } catch (_) {}

  const s1 = createSheetObj("Sheet1");
  state.workbook = { name: "Untitled spreadsheet", activeSheetId: s1.id, sheets: [s1] };
  pushUndo();
  persistSession(true);
  renderAll();
})();
