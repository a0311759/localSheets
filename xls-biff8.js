

<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'self'; style-src 'unsafe-inline'; connect-src 'none'; img-src data:;">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
  <title>Sheets Local — Offline Spreadsheet</title>
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      background: #f9fbfd;
      color: #1f1f1f;
      height: 100dvh;
      display: flex;
      flex-direction: column;
      overflow: hidden;
      font-size: 13px;
    }

    /* Top Bar — Sheet Title + Stacked Docs & Tiny Memory Text (Top Right) */
    .app-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      padding: 6px 12px 4px 12px;
      background: #ffffff;
      border-bottom: 1px solid #e8eaed;
      flex-shrink: 0;
    }
    .book-title {
      flex: 1;
      min-width: 0;
      font-size: 16px;
      font-weight: 600;
      color: #1f1f1f;
      background: transparent;
      border: 1px solid transparent;
      border-radius: 6px;
      padding: 4px 8px;
    }
    .book-title:hover { border-color: #dadce0; }
    .book-title:focus {
      outline: none;
      border-color: #1a73e8;
      background: #f8fafd;
    }
    .header-right-stack {
      display: flex;
      flex-direction: column;
      align-items: flex-end;
      gap: 2px;
      flex-shrink: 0;
    }

    /* Action Bar Below Top Bar */
    .action-bar {
      display: flex;
      align-items: center;
      justify-content: flex-start;
      gap: 8px;
      padding: 6px 12px;
      background: #f9fbfd;
      overflow-x: auto;
      flex-shrink: 0;
    }
    .header-actions {
      display: flex;
      align-items: center;
      gap: 6px;
      flex-shrink: 0;
    }
    .pill-btn {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      padding: 6px 12px;
      border-radius: 99px;
      border: 1px solid #dadce0;
      background: #ffffff;
      color: #1f1f1f;
      font-size: 12px;
      font-weight: 600;
      text-decoration: none;
      cursor: pointer;
      white-space: nowrap;
      flex-shrink: 0;
    }
    .pill-btn:hover { background: #f1f3f4; }
    .pill-btn.primary {
      background: #1a73e8;
      border-color: #1a73e8;
      color: #ffffff;
    }
    .pill-btn.primary:hover { background: #1557b0; }
    .pill-btn.docs-btn {
      padding: 4px 10px;
      font-size: 11px;
      background: #e8f0fe;
      border-color: #c2d7fa;
      color: #174ea6;
    }
    .pill-btn.docs-btn:hover { background: #d2e3fc; }

    /* Ultra-Small Storage Usage Text Directly Below Docs */
    .ram-pill {
      font-size: 8.5px;
      font-weight: 600;
      line-height: 1;
      letter-spacing: 0.2px;
      color: #137333;
      background: transparent;
      padding: 0 2px;
      white-space: nowrap;
      flex-shrink: 0;
    }
    .ram-pill.warn {
      color: #c5221f;
    }

    /* Ribbon Toolbar */
    .ribbon {
      display: flex;
      align-items: center;
      gap: 4px;
      margin: 0 10px 6px 10px;
      padding: 4px 10px;
      background: #edf2fa;
      border-radius: 99px;
      overflow-x: auto;
      flex-shrink: 0;
    }
    .rbtn {
      flex: 0 0 auto;
      height: 26px;
      padding: 0 9px;
      border: none;
      border-radius: 6px;
      background: transparent;
      color: #444746;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      white-space: nowrap;
    }
    .rbtn:hover { background: rgba(68, 71, 70, 0.08); }
    .rbtn.active {
      background: #d3e3fd;
      color: #041e49;
    }
    .rsep {
      width: 1px;
      height: 16px;
      background: #c7c7c7;
      margin: 0 3px;
      flex-shrink: 0;
    }

    /* Find Bar */
    .findbar {
      display: none;
      align-items: center;
      gap: 6px;
      padding: 6px 12px;
      background: #ffffff;
      border-top: 1px solid #e0e0e0;
      border-bottom: 1px solid #e0e0e0;
      flex-shrink: 0;
    }
    .findbar.open { display: flex; }
    .findbar input {
      flex: 1;
      min-width: 110px;
      padding: 5px 10px;
      border: 1px solid #dadce0;
      border-radius: 6px;
      font-size: 12px;
      outline: none;
    }
    .findbar input:focus { border-color: #1a73e8; }

    /* Multi-line Ready Formula Bar */
    .formulabar {
      display: flex;
      align-items: stretch;
      min-height: 32px;
      background: #ffffff;
      border-top: 1px solid #e0e0e0;
      border-bottom: 1px solid #e0e0e0;
      flex-shrink: 0;
    }
    .name-box {
      width: 78px;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 12px;
      font-weight: 600;
      color: #1a73e8;
      background: #f8fafd;
      border: none;
      border-right: 1px solid #e0e0e0;
      flex-shrink: 0;
      cursor: pointer;
    }
    .name-box:hover { background: #e8f0fe; }
    .fx-icon {
      display: flex;
      align-items: center;
      padding: 0 10px;
      font-family: Georgia, serif;
      font-style: italic;
      font-weight: 700;
      font-size: 13px;
      color: #5f6368;
      user-select: none;
      flex-shrink: 0;
    }
    .fx-input {
      flex: 1;
      border: none;
      outline: none;
      resize: none;
      padding: 6px 8px 6px 0;
      font-family: inherit;
      font-size: 13px;
      line-height: 1.35;
      color: #1f1f1f;
      background: transparent;
      max-height: 76px;
      overflow-y: auto;
    }

    /* Spreadsheet Viewport & Stage */
    .grid-viewport {
      flex: 1;
      overflow: auto;
      background: #ffffff;
      position: relative;
      -webkit-overflow-scrolling: touch;
      overscroll-behavior: contain;
    }
    .grid-stage {
      position: relative;
      display: inline-block;
    }
    table.sheet-grid {
      table-layout: fixed;
      border-collapse: separate;
      border-spacing: 0;
      background: #ffffff;
    }
    .sheet-grid th {
      background: #f8f9fa;
      color: #444746;
      font-weight: 600;
      font-size: 12px;
      border-right: 1px solid #d0d7de;
      border-bottom: 1px solid #d0d7de;
      height: 26px;
      position: sticky;
      user-select: none;
      text-align: center;
      cursor: pointer;
      touch-action: none;
      overflow: visible;
    }
    .sheet-grid thead th {
      top: 0;
      z-index: 5;
    }
    .sheet-grid thead th.corner {
      left: 0;
      z-index: 6;
      background: #f1f3f4;
    }
    .sheet-grid tbody th.row-hdr {
      left: 0;
      z-index: 4;
      vertical-align: middle;
    }
    .sheet-grid th.hdr-active {
      background: #d3e3fd;
      color: #041e49;
      font-weight: 700;
    }

    /* Column & Row Resize Handles */
    .col-resizer {
      position: absolute;
      top: 0;
      right: -5px;
      width: 11px;
      height: 100%;
      cursor: col-resize;
      z-index: 8;
      touch-action: none;
    }
    .col-resizer::after {
      content: "";
      position: absolute;
      top: 4px;
      bottom: 4px;
      left: 5px;
      width: 2px;
      border-radius: 1px;
      background: transparent;
      transition: background 0.12s;
    }
    .col-resizer:hover::after,
    .col-resizer.resizing::after { background: #1a73e8; }

    .row-resizer {
      position: absolute;
      left: 0;
      bottom: -5px;
      width: 100%;
      height: 11px;
      cursor: row-resize;
      z-index: 8;
      touch-action: none;
    }
    .row-resizer::after {
      content: "";
      position: absolute;
      left: 6px;
      right: 6px;
      top: 5px;
      height: 2px;
      border-radius: 1px;
      background: transparent;
      transition: background 0.12s;
    }
    .row-resizer:hover::after,
    .row-resizer.resizing::after { background: #1a73e8; }

    /* Multi-line Cells */
    .sheet-grid td {
      padding: 4px 6px;
      border-right: 1px solid #e0e0e0;
      border-bottom: 1px solid #e0e0e0;
      background: #ffffff;
      color: #1f1f1f;
      font-size: 13px;
      line-height: 1.35;
      white-space: pre-wrap;
      word-break: break-word;
      overflow: hidden;
      cursor: cell;
      vertical-align: top;
      user-select: none;
      touch-action: manipulation;
    }
    .grid-viewport.range-mode td { touch-action: none; }
    .sheet-grid td.num {
      text-align: right;
      font-variant-numeric: tabular-nums;
    }
    .sheet-grid td.bold { font-weight: 700; }
    .sheet-grid td.align-center { text-align: center; }
    .sheet-grid td.align-right { text-align: right; }
    .sheet-grid td.align-left { text-align: left; }
    .sheet-grid td.err {
      color: #d93025;
      font-weight: 600;
    }

    /* 60fps Single-Node Selection Overlay */
    .sel-overlay {
      position: absolute;
      left: 0;
      top: 0;
      border: 2px solid #1a73e8;
      background: rgba(26, 115, 232, 0.11);
      pointer-events: none;
      z-index: 2;
      will-change: left, top, width, height;
    }
    .sel-overlay.single { background: transparent; }
    .range-handle {
      position: absolute;
      right: -7px;
      bottom: -7px;
      width: 14px;
      height: 14px;
      background: #1a73e8;
      border: 2px solid #ffffff;
      border-radius: 50%;
      box-shadow: 0 1px 3px rgba(0, 0, 0, 0.35);
      pointer-events: auto;
      touch-action: none;
      cursor: crosshair;
    }
    .range-handle::before {
      content: "";
      position: absolute;
      inset: -11px;
    }

    /* Persistent Multi-line Floating Cell Editor */
    .floating-editor {
      position: absolute;
      display: none;
      z-index: 3;
      border: 2px solid #1a73e8;
      outline: none;
      resize: none;
      padding: 4px 6px;
      font-family: inherit;
      font-size: 16px;
      line-height: 1.35;
      white-space: pre-wrap;
      word-break: break-word;
      background: #ffffff;
      color: #1f1f1f;
      box-shadow: 0 3px 10px rgba(26, 115, 232, 0.25);
      overflow-y: auto;
    }

    /* Footer Sheet Tabs + Live Range Aggregations */
    .sheet-footer {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      padding: 4px 10px;
      background: #f9fbfd;
      border-top: 1px solid #e0e0e0;
      flex-shrink: 0;
    }
    .tabs-scroll {
      display: flex;
      align-items: center;
      gap: 4px;
      overflow-x: auto;
      flex: 1;
    }
    .add-sheet-btn {
      width: 28px;
      height: 28px;
      border-radius: 50%;
      border: none;
      background: transparent;
      color: #444746;
      font-size: 18px;
      font-weight: 600;
      cursor: pointer;
      flex-shrink: 0;
    }
    .add-sheet-btn:hover { background: #e8eaed; }
    .stab {
      padding: 5px 12px;
      border-radius: 6px;
      border: none;
      background: transparent;
      color: #444746;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
      white-space: nowrap;
      flex-shrink: 0;
    }
    .stab:hover { background: #e8eaed; }
    .stab.active {
      background: #e8f0fe;
      color: #1967d2;
    }
    .status-summary {
      font-size: 11px;
      font-weight: 600;
      color: #188038;
      background: #e6f4ea;
      padding: 3px 8px;
      border-radius: 6px;
      white-space: nowrap;
      flex-shrink: 0;
    }
    .toast-msg {
      font-size: 11px;
      font-weight: 600;
      color: #1a73e8;
      white-space: nowrap;
    }

    /* Dedicated Bottom Toolbar Slider */
    .toolbar-slider-bar {
      display: flex;
      align-items: center;
      gap: 8px;
      padding: 4px 12px;
      background: #e8eaed;
      border-top: 1px solid #dadce0;
      flex-shrink: 0;
    }
    .slider-label {
      font-size: 11px;
      font-weight: 700;
      color: #5f6368;
      user-select: none;
      white-space: nowrap;
    }
    .toolbar-slider {
      flex: 1;
      height: 18px;
      accent-color: #1a73e8;
      cursor: ew-resize;
    }

    /* Mobile & Desktop Shortcut Bar */
    .shortcut-bar {
      display: flex;
      align-items: center;
      gap: 6px;
      padding: 6px 8px;
      background: #f1f3f4;
      border-top: 1px solid #dadce0;
      overflow-x: auto;
      -webkit-overflow-scrolling: touch;
      flex-shrink: 0;
    }
    .skey {
      flex: 0 0 auto;
      padding: 7px 11px;
      border-radius: 8px;
      border: 1px solid #dadce0;
      background: #ffffff;
      color: #1f1f1f;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
      user-select: none;
      box-shadow: 0 1px 1px rgba(0, 0, 0, 0.06);
      -webkit-tap-highlight-color: transparent;
    }
    .skey:active { background: #e8eaed; }
    .skey.armed {
      background: #1a73e8;
      border-color: #1a73e8;
      color: #ffffff;
    }
    .skey.locked {
      background: #174ea6;
      border-color: #174ea6;
      color: #ffffff;
      text-decoration: underline;
    }
    .hidden-trap {
      position: fixed;
      left: -9999px;
      top: 0;
      width: 1px;
      height: 1px;
      opacity: 0;
    }

    /* Storage Full Overlay Popup */
    .storage-modal-backdrop {
      position: fixed;
      inset: 0;
      background: rgba(0, 0, 0, 0.45);
      display: none;
      align-items: center;
      justify-content: center;
      z-index: 9999;
      padding: 16px;
    }
    .storage-modal-backdrop.open { display: flex; }
    .storage-modal {
      background: #ffffff;
      border-radius: 12px;
      max-width: 340px;
      width: 100%;
      padding: 18px 20px;
      box-shadow: 0 10px 30px rgba(0, 0, 0, 0.25);
      text-align: center;
    }
    .storage-modal h3 {
      font-size: 15px;
      color: #c5221f;
      margin-bottom: 8px;
    }
    .storage-modal p {
      font-size: 12.5px;
      color: #444746;
      line-height: 1.45;
      margin-bottom: 14px;
    }
  </style>
</head>
<body>

  <!-- Top Bar: Sheet Title + Docs Link & Tiny Memory Usage Below It -->
  <header class="app-header">
    <input type="text" id="bookName" class="book-title" value="Untitled spreadsheet" aria-label="Spreadsheet title">
    <div class="header-right-stack">
      <a class="pill-btn docs-btn" id="docsLink" href="docs.html" title="Open shortcuts & usage guide">Docs</a>
      <span class="ram-pill" id="memBadge">0 KB / 1.5 MB</span>
    </div>
  </header>

  <!-- Action Buttons Row Below Top Bar -->
  <div class="action-bar">
    <div class="header-actions">
      <label class="pill-btn" style="cursor:pointer;" title="Upload Spreadsheet (.XLSX, .XLSM, .XLS, .XML, .ODS, .CSV, .TSV, .JSON, .HTML, .TXT)">
        Upload
        <input type="file" id="uploadInput" accept=".xlsx,.xlsm,.xls,.xml,.csv,.tsv,.txt,.ods,.json,.html,.htm,text/csv,text/tab-separated-values,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.oasis.opendocument.spreadsheet" hidden>
      </label>
      <button type="button" class="pill-btn primary" id="dlXlsxBtn" title="Download .XLSX (Ctrl+S)">.XLSX</button>
      <button type="button" class="pill-btn" id="dlXlsBtn" title="Download binary .XLS (Excel 97-2003)">.XLS</button>
      <button type="button" class="pill-btn" id="dlXmlBtn" title="Download .XML (SpreadsheetML)">.XML</button>
      <button type="button" class="pill-btn" id="dlOdsBtn" title="Download .ODS (LibreOffice)">.ODS</button>
      <button type="button" class="pill-btn" id="dlCsvBtn" title="Download active sheet as .CSV">.CSV</button>
      <button type="button" class="pill-btn" id="dlTsvBtn" title="Download active sheet as .TSV">.TSV</button>
      <button type="button" class="pill-btn" id="dlJsonBtn" title="Download active sheet as .JSON">.JSON</button>
      <button type="button" class="pill-btn" id="dlHtmlBtn" title="Download active sheet as .HTML table">.HTML</button>
    </div>
  </div>

  <!-- Formatting & Sheet Ribbon -->
  <div class="ribbon">
    <button type="button" class="rbtn" id="undoBtn" title="Undo (Ctrl+Z)">↶ Undo</button>
    <button type="button" class="rbtn" id="redoBtn" title="Redo (Ctrl+Y)">↷ Redo</button>
    <div class="rsep"></div>
    <button type="button" class="rbtn" id="boldBtn" title="Bold (Ctrl+B)"><strong>B</strong></button>
    <button type="button" class="rbtn" id="alignBtn" title="Cycle Alignment">Align</button>
    <div class="rsep"></div>
    <button type="button" class="rbtn" id="addRowBtn">+10 Rows</button>
    <button type="button" class="rbtn" id="addColBtn">+4 Cols</button>
    <div class="rsep"></div>
    <button type="button" class="rbtn" id="renameSheetBtn">Rename Tab</button>
    <button type="button" class="rbtn" id="delSheetBtn">Delete Tab</button>
    <button type="button" class="rbtn" id="resetBookBtn">New</button>
  </div>

  <!-- Find Bar -->
  <div class="findbar" id="findBar">
    <input type="text" id="findInput" placeholder="Find in sheet...">
    <button type="button" class="pill-btn" id="findNextBtn">Next</button>
    <button type="button" class="pill-btn" id="closeFindBtn">Esc</button>
  </div>

  <!-- Multi-Line Formula Bar -->
  <div class="formulabar">
    <button type="button" class="name-box" id="cellRef" title="Tap to type range (e.g. A1:C5, 2:6, B:D)">A1</button>
    <span class="fx-icon">fx</span>
    <textarea class="fx-input" id="fxInput" rows="1" placeholder="Value or formula (Ctrl+Enter for new line)"></textarea>
  </div>

  <!-- Spreadsheet Grid -->
  <main class="grid-viewport" id="gridWrap">
    <div class="grid-stage" id="gridStage">
      <table class="sheet-grid" id="sheetTable">
        <colgroup id="gridColGroup"></colgroup>
        <thead id="gridHead"></thead>
        <tbody id="gridBody"></tbody>
      </table>
      <div class="sel-overlay single" id="selOverlay">
        <div class="range-handle" id="rangeHandle" title="Drag to select multiple cells"></div>
      </div>
      <textarea id="cellEditor" class="floating-editor" rows="1" autocomplete="off" autocorrect="off" spellcheck="false" enterkeyhint="done"></textarea>
    </div>
  </main>

  <!-- Sheet Tabs & Live Calculations -->
  <div class="sheet-footer">
    <div class="tabs-scroll" id="sheetTabs"></div>
    <span class="toast-msg" id="toast"></span>
    <span class="status-summary" id="statusCalc">A1</span>
  </div>

  <!-- Dedicated Bottom Toolbar Slider -->
  <div class="toolbar-slider-bar" id="sliderBar">
    <span class="slider-label">⇄ Slide Bar</span>
    <input type="range" id="toolbarSlider" class="toolbar-slider" min="0" max="100" value="0" aria-label="Scroll bottom toolbar">
  </div>

  <!-- Mobile & Desktop Shortcut Bar -->
  <div class="shortcut-bar" id="shortcutBar" role="toolbar" aria-label="Shortcut keys">
    <button type="button" class="skey" id="vCtrl">Ctrl</button>
    <button type="button" class="skey" id="vEsc">Esc</button>
    <button type="button" class="skey" id="vNewLine" title="Insert New Line inside cell (Ctrl+Enter)">↵ Line</button>
    <button type="button" class="skey" id="vRange" title="Drag across cells/rows to select">Range</button>
    <button type="button" class="skey" id="vSelectBox" title="Enter range like A1:C5 or 2:6">Select A1:B2</button>
    <button type="button" class="skey" id="vCopy" title="Copy to mobile clipboard (Ctrl+C)">Copy</button>
    <button type="button" class="skey" id="vPaste" title="Paste (Ctrl+V)">Paste</button>
    <button type="button" class="skey" id="vFillD" title="Fill Down (Ctrl+D)">Fill ↓</button>
    <button type="button" class="skey" id="vFillR" title="Fill Right (Ctrl+R)">Fill →</button>
    <button type="button" class="skey" id="vAll" title="Select all cells (Ctrl+A)">Select All</button>
    <button type="button" class="skey" id="vEdit" title="Edit active cell (F2)">Edit</button>
    <button type="button" class="skey" id="vEq">=</button>
    <button type="button" class="skey" id="vFind" title="Find (Ctrl+F)">Find</button>
    <button type="button" class="skey" id="vDel" title="Clear selection">Clear</button>
  </div>

  <input type="text" id="mobileCtrlTrap" class="hidden-trap" aria-hidden="true" autocomplete="off">

  <!-- Storage Full Overlay Popup -->
  <div class="storage-modal-backdrop" id="storageModal" role="alertdialog" aria-modal="true" aria-labelledby="storageModalTitle">
    <div class="storage-modal">
      <h3 id="storageModalTitle">Session Storage Full</h3>
      <p id="storageModalMsg">The 1.5 MB session storage limit has been reached. Download your spreadsheet (.XLSX / .CSV) or clear unused cells/sheets to free space.</p>
      <button type="button" class="pill-btn primary" id="closeStorageModal">OK</button>
    </div>
  </div>

  <!-- Segmented JS Modules (Root Directory) -->
  <script src="sheet-engine.js"></script>
  <script src="xls-biff8.js"></script>
  <script src="sheet-io.js"></script>
  <script src="sheet-ui.js"></script>
</body>
</html>
