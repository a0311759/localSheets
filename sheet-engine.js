
/* Segment 1: Core State, sessionStorage Guardrails, Custom Row/Col Sizes & Formula Evaluator */
window.GridApp = (() => {
  const SESSION_KEY = "sheets_local_session_v2";
  const MAX_SESSION_BYTES = 1.5 * 1024 * 1024; // 1.5 MB low-RAM cap
  const MAX_UPLOAD_BYTES = 600 * 1024;         // 600 KB max file import
  const MAX_ROWS = Infinity;
  const MAX_COLS = Infinity;

  const DEFAULT_COL_WIDTH = 120;
  const DEFAULT_ROW_HEIGHT = 28;
  const MIN_COL_WIDTH = 44;
  const MAX_COL_WIDTH = 420;
  const MIN_ROW_HEIGHT = 24;
  const MAX_ROW_HEIGHT = 320;

  const utf8Encoder = new TextEncoder();
  const utf8Decoder = new TextDecoder("utf-8");

  const state = {
    workbook: {
      name: "Untitled spreadsheet",
      activeSheetId: null,
      sheets: []
    },
    anchorRow: 0,
    anchorCol: 0,
    focusRow: 0,
    focusCol: 0,
    rangeMode: false,
    ctrlState: 0,        // 0 = off, 1 = armed, 2 = locked
    lastCtrlTap: 0,
    clipboard: []
  };

  const undoStack = [];
  const redoStack = [];

  function colToLetter(c) {
    let s = "";
    let n = c + 1;
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function letterToCol(letters) {
    let num = 0;
    const up = String(letters).toUpperCase();
    for (let i = 0; i < up.length; i++) {
      num = num * 26 + (up.charCodeAt(i) - 64);
    }
    return num - 1;
  }

  function coordToRef(r, c) {
    return `${colToLetter(c)}${r + 1}`;
  }

  function parseRef(refStr) {
    const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(refStr.trim());
    if (!m) return null;
    const c = letterToCol(m[1]);
    const r = parseInt(m[2], 10) - 1;
    if (c < 0 || r < 0) return null;
    return { r, c };
  }

  function parseRangeStr(rangeStr, maxRowIdx = 39, maxColIdx = 39) {
    const clean = String(rangeStr || "").trim();
    if (!clean) return null;

    const colMatch = /^\$?([A-Z]+)(?:\s*:\s*\$?([A-Z]+))?$/i.exec(clean);
    if (colMatch) {
      const c1 = letterToCol(colMatch[1]);
      const c2 = colMatch[2] ? letterToCol(colMatch[2]) : c1;
      if (c1 < 0 || c2 < 0) return null;
      return { start: { r: 0, c: c1 }, end: { r: maxRowIdx, c: c2 } };
    }

    const rowMatch = /^\$?(\d+)(?:\s*:\s*\$?(\d+))?$/.exec(clean);
    if (rowMatch) {
      const r1 = parseInt(rowMatch[1], 10) - 1;
      const r2 = rowMatch[2] ? parseInt(rowMatch[2], 10) - 1 : r1;
      if (r1 < 0 || r2 < 0) return null;
      return { start: { r: r1, c: 0 }, end: { r: r2, c: maxColIdx } };
    }

    const parts = clean.split(":");
    const p1 = parseRef(parts[0]);
    if (!p1) return null;
    const p2 = parts[1] ? parseRef(parts[1]) : p1;
    if (!p2) return null;
    return { start: p1, end: p2 };
  }

  function getNormRange() {
    return {
      r1: Math.min(state.anchorRow, state.focusRow),
      r2: Math.max(state.anchorRow, state.focusRow),
      c1: Math.min(state.anchorCol, state.focusCol),
      c2: Math.max(state.anchorCol, state.focusCol)
    };
  }

  function getActiveSheet() {
    return state.workbook.sheets.find(s => s.id === state.workbook.activeSheetId) || state.workbook.sheets[0];
  }

  function getColWidth(sheet, c) {
    const w = sheet && sheet.colWidths && sheet.colWidths[c];
    return typeof w === "number" ? Math.max(MIN_COL_WIDTH, Math.min(MAX_COL_WIDTH, w)) : DEFAULT_COL_WIDTH;
  }

  function getRowHeight(sheet, r) {
    const h = sheet && sheet.rowHeights && sheet.rowHeights[r];
    return typeof h === "number" ? Math.max(MIN_ROW_HEIGHT, Math.min(MAX_ROW_HEIGHT, h)) : DEFAULT_ROW_HEIGHT;
  }

  function formatBytes(b) {
    if (b < 1024) return `${b} B`;
    if (b < 1024 * 1024) return `${(b / 1024).toFixed(1)} KB`;
    return `${(b / (1024 * 1024)).toFixed(2)} MB`;
  }

  let toastTimer;
  function notify(msg, isErr = false) {
    const toastEl = document.getElementById("toast");
    if (!toastEl) return;
    toastEl.textContent = msg;
    toastEl.style.color = isErr ? "#d93025" : "#1a73e8";
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { toastEl.textContent = ""; }, 2400);
  }

  function showStoragePopup(msg) {
    const modal = document.getElementById("storageModal");
    const msgEl = document.getElementById("storageModalMsg");
    if (!modal) return notify(msg, true);
    if (msgEl) msgEl.textContent = msg;
    modal.classList.add("open");
    const closeBtn = document.getElementById("closeStorageModal");
    if (closeBtn) {
      closeBtn.onclick = () => modal.classList.remove("open");
    }
  }

  let saveTimer;
  function persistSession(immediate = false) {
    const run = () => {
      const json = JSON.stringify(state.workbook);
      const bytes = utf8Encoder.encode(json).length;
      const memBadge = document.getElementById("memBadge");
      if (memBadge) {
        memBadge.textContent = `${formatBytes(bytes)} / 1.5 MB`;
        memBadge.classList.toggle("warn", bytes > MAX_SESSION_BYTES * 0.8);
      }
      if (bytes > MAX_SESSION_BYTES) {
        showStoragePopup(`Used ${formatBytes(bytes)} of 1.5 MB limit. Download your sheet or clear unused cells/tabs to continue saving.`);
        return false;
      }
      try {
        sessionStorage.setItem(SESSION_KEY, json);
        return true;
      } catch (_) {
        showStoragePopup(`Browser session storage is full (used ${formatBytes(bytes)}). Download your sheet or delete unused tabs.`);
        return false;
      }
    };
    if (immediate) return run();
    clearTimeout(saveTimer);
    saveTimer = setTimeout(run, 250);
    return true;
  }

  function pushUndo() {
    const snap = JSON.stringify(state.workbook.sheets);
    if (undoStack[undoStack.length - 1] === snap) return;
    undoStack.push(snap);
    if (undoStack.length > 30) undoStack.shift();
    redoStack.length = 0;
  }

  function undo() {
    if (undoStack.length <= 1) return notify("Nothing to undo");
    redoStack.push(undoStack.pop());
    state.workbook.sheets = JSON.parse(undoStack[undoStack.length - 1]);
    if (!getActiveSheet()) state.workbook.activeSheetId = state.workbook.sheets[0].id;
    persistSession(true);
    GridApp.renderAll();
    notify("Undo (Ctrl+Z)");
  }

  function redo() {
    if (!redoStack.length) return notify("Nothing to redo");
    const next = redoStack.pop();
    undoStack.push(next);
    state.workbook.sheets = JSON.parse(next);
    if (!getActiveSheet()) state.workbook.activeSheetId = state.workbook.sheets[0].id;
    persistSession(true);
    GridApp.renderAll();
    notify("Redo (Ctrl+Y)");
  }

  function shiftFormula(raw, dRow, dCol) {
    if (!String(raw).startsWith("=")) return raw;
    return "=" + String(raw).slice(1).replace(/(\$?)([A-Z]+)(\$?)(\d+)/gi, (match, absC, colL, absR, rowS) => {
      let c = letterToCol(colL);
      let r = parseInt(rowS, 10) - 1;
      if (!absC) c = Math.max(0, c + dCol);
      if (!absR) r = Math.max(0, r + dRow);
      return `${absC}${colToLetter(c)}${absR}${r + 1}`;
    });
  }

  function evalCell(sheet, r, c, visiting = new Set()) {
    const key = `${r},${c}`;
    const raw = sheet.cells[key];
    if (raw === undefined || raw === "") return "";
    if (!String(raw).startsWith("=")) {
      const strVal = String(raw);
      if (strVal.includes("\n")) return strVal;
      const n = Number(strVal);
      return (!isNaN(n) && strVal.trim() !== "") ? n : strVal;
    }

    if (visiting.has(key)) return "#CIRC!";
    visiting.add(key);

    try {
      let expr = String(raw).slice(1).trim();

      expr = expr.replace(/\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\s*\(\s*(\$?[A-Z]+\$?\d+)\s*:\s*(\$?[A-Z]+\$?\d+)\s*\)/gi, (_, fn, startRef, endRef) => {
        const p1 = parseRef(startRef);
        const p2 = parseRef(endRef);
        if (!p1 || !p2) return "0";
        const rMin = Math.min(p1.r, p2.r), rMax = Math.max(p1.r, p2.r);
        const cMin = Math.min(p1.c, p2.c), cMax = Math.max(p1.c, p2.c);
        const nums = [];
        for (let rr = rMin; rr <= rMax; rr++) {
          for (let cc = cMin; cc <= cMax; cc++) {
            const v = evalCell(sheet, rr, cc, new Set(visiting));
            if (typeof v === "number" && !isNaN(v)) nums.push(v);
          }
        }
        const f = fn.toUpperCase();
        if (f === "COUNT") return String(nums.length);
        if (!nums.length) return "0";
        if (f === "SUM") return String(nums.reduce((a, b) => a + b, 0));
        if (f === "AVERAGE" || f === "AVG") return String(nums.reduce((a, b) => a + b, 0) / nums.length);
        if (f === "MIN") return String(Math.min(...nums));
        if (f === "MAX") return String(Math.max(...nums));
        return "0";
      });

      expr = expr.replace(/\$?[A-Z]+\$?\d+\b/gi, (ref) => {
        const p = parseRef(ref);
        if (!p) return "0";
        const v = evalCell(sheet, p.r, p.c, new Set(visiting));
        if (v === "" || v === undefined) return "0";
        if (typeof v === "number") return String(v);
        return "#VALUE!";
      });

      if (expr.includes("#VALUE!") || expr.includes("#CIRC!")) return "#VALUE!";
      if (!/^[0-9+\-*/().\s]+$/.test(expr)) return "#ERR!";

      const result = Function(`"use strict"; return (${expr});`)();
      if (typeof result === "number" && isFinite(result)) {
        return Math.round(result * 1e10) / 1e10;
      }
      return "#DIV/0!";
    } catch (_) {
      return "#ERR!";
    }
  }

  function createSheetObj(title, rows = 40, cols = 40) {
    return {
      id: "s_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6),
      title,
      rows,
      cols,
      cells: {},
      styles: {},
      colWidths: {},
      rowHeights: {}
    };
  }

  return {
    SESSION_KEY,
    MAX_UPLOAD_BYTES,
    MAX_ROWS,
    MAX_COLS,
    DEFAULT_COL_WIDTH,
    DEFAULT_ROW_HEIGHT,
    MIN_COL_WIDTH,
    MAX_COL_WIDTH,
    MIN_ROW_HEIGHT,
    MAX_ROW_HEIGHT,
    utf8Encoder,
    utf8Decoder,
    state,
    colToLetter,
    letterToCol,
    coordToRef,
    parseRef,
    parseRangeStr,
    getNormRange,
    getActiveSheet,
    getColWidth,
    getRowHeight,
    notify,
    persistSession,
    pushUndo,
    undo,
    redo,
    shiftFormula,
    evalCell,
    createSheetObj
  };
})();
