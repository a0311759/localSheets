
/* Segment 2: Multi-Line Safe Clipboard Copy/Paste + Offline .XLSX / .XLSM / .XLS / .XML / .ODS / .CSV / .TSV / .JSON / .HTML Import & Export */
(() => {
  const app = window.GridApp;
  const {
    MAX_UPLOAD_BYTES,
    utf8Encoder, utf8Decoder, state,
    coordToRef, parseRef, getNormRange, getActiveSheet,
    notify, persistSession, pushUndo, evalCell, createSheetObj
  } = app;

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2500);
  }

  function escXml(s) {
    return String(s || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  // Quote-aware delimited text parser (preserves multi-line cells wrapped in "...")
  function parseDelimitedMatrix(text, delim) {
    const rows = [];
    let row = [];
    let cur = "";
    let inQuotes = false;
    const src = String(text || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");

    for (let i = 0; i < src.length; i++) {
      const ch = src[i];
      if (inQuotes) {
        if (ch === '"') {
          if (src[i + 1] === '"') { cur += '"'; i++; }
          else inQuotes = false;
        } else {
          cur += ch;
        }
      } else {
        if (ch === '"' && cur === "") {
          inQuotes = true;
        } else if (ch === delim) {
          row.push(cur);
          cur = "";
        } else if (ch === "\n") {
          row.push(cur);
          rows.push(row);
          row = [];
          cur = "";
        } else {
          cur += ch;
        }
      }
    }
    if (cur !== "" || row.length > 0) {
      row.push(cur);
      rows.push(row);
    }
    return rows;
  }

  function formatDelimitedCell(val, delim) {
    const s = String(val ?? "");
    if (s.includes('"') || s.includes("\n") || s.includes(delim)) {
      return `"${s.replace(/"/g, '""')}"`;
    }
    return s;
  }

  function writeToSystemClipboard(text) {
    let copied = false;
    try {
      const ta = document.createElement("textarea");
      ta.value = text;
      ta.setAttribute("readonly", "");
      ta.style.cssText = "position:fixed;left:0;top:0;width:1px;height:1px;opacity:0;";
      document.body.appendChild(ta);
      ta.focus();
      ta.select();
      ta.setSelectionRange(0, text.length);
      copied = document.execCommand("copy");
      ta.remove();
    } catch (_) {}

    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).catch(() => {});
    }
    return copied;
  }

  function copySelection() {
    const sheet = getActiveSheet();
    const { r1, r2, c1, c2 } = getNormRange();
    const matrix = [];
    const tsvLines = [];

    for (let r = r1; r <= r2; r++) {
      const rowRaw = [];
      const rowEval = [];
      for (let c = c1; c <= c2; c++) {
        rowRaw.push(sheet.cells[`${r},${c}`] || "");
        rowEval.push(formatDelimitedCell(evalCell(sheet, r, c), "\t"));
      }
      matrix.push(rowRaw);
      tsvLines.push(rowEval.join("\t"));
    }

    state.clipboard = matrix;
    state.lastCopiedTsv = tsvLines.join("\n");
    writeToSystemClipboard(state.lastCopiedTsv);

    const count = (r2 - r1 + 1) * (c2 - c1 + 1);
    notify(`Copied ${count} cell(s) to clipboard`);
  }

  async function pasteClipboard() {
    const sheet = getActiveSheet();
    const { r1, c1 } = getNormRange();
    let matrix = state.clipboard;

    try {
      if (navigator.clipboard && navigator.clipboard.readText) {
        const clipText = await navigator.clipboard.readText();
        if (clipText) {
          if (!matrix.length || clipText.trim() !== String(state.lastCopiedTsv || "").trim()) {
            matrix = parseDelimitedMatrix(clipText, "\t");
          }
        }
      }
    } catch (_) {}

    if (!matrix || !matrix.length) {
      return notify("Clipboard empty — copy cells first", true);
    }

    const prevCells = { ...sheet.cells };
    const endR = r1 + matrix.length - 1;
    const maxColsInMatrix = Math.max(...matrix.map(r => r.length));
    const endC = c1 + maxColsInMatrix - 1;

    if (endR >= sheet.rows) sheet.rows = endR + 5;
    if (endC >= sheet.cols) sheet.cols = endC + 2;

    for (let i = 0; i < matrix.length; i++) {
      const targetR = r1 + i;
      for (let j = 0; j < matrix[i].length; j++) {
        const targetC = c1 + j;
        const val = matrix[i][j];
        const key = `${targetR},${targetC}`;
        if (val === "" || val === undefined) delete sheet.cells[key];
        else sheet.cells[key] = String(val);
      }
    }

    if (!persistSession()) {
      sheet.cells = prevCells;
      return;
    }
    pushUndo();
    state.anchorRow = r1;
    state.anchorCol = c1;
    state.focusRow = endR;
    state.focusCol = endC;
    app.renderGrid(true);
    notify(`Pasted ${coordToRef(r1, c1)}:${coordToRef(endR, endC)}`);
  }

  function exportCsv() {
    const sheet = getActiveSheet();
    const lines = [];
    for (let r = 0; r < sheet.rows; r++) {
      const rowVals = [];
      let hasData = false;
      for (let c = 0; c < sheet.cols; c++) {
        const val = String(evalCell(sheet, r, c));
        if (val !== "") hasData = true;
        rowVals.push(formatDelimitedCell(val, ","));
      }
      if (hasData) lines.push(rowVals.join(","));
    }
    const name = `${state.workbook.name || "spreadsheet"}_${sheet.title}.csv`;
    triggerDownload(new Blob([lines.join("\n")], { type: "text/csv;charset=utf-8" }), name);
    notify(`Exported ${name}`);
  }

  function exportTsv() {
    const sheet = getActiveSheet();
    const lines = [];
    for (let r = 0; r < sheet.rows; r++) {
      const rowVals = [];
      let hasData = false;
      for (let c = 0; c < sheet.cols; c++) {
        const val = String(evalCell(sheet, r, c));
        if (val !== "") hasData = true;
        rowVals.push(formatDelimitedCell(val, "\t"));
      }
      if (hasData) lines.push(rowVals.join("\t"));
    }
    const name = `${state.workbook.name || "spreadsheet"}_${sheet.title}.tsv`;
    triggerDownload(new Blob([lines.join("\n")], { type: "text/tab-separated-values;charset=utf-8" }), name);
    notify(`Exported ${name}`);
  }

  function exportJson() {
    const sheet = getActiveSheet();
    const rows = [];
    for (let r = 0; r < sheet.rows; r++) {
      const rowArr = [];
      let hasData = false;
      for (let c = 0; c < sheet.cols; c++) {
        const val = evalCell(sheet, r, c);
        if (val !== "") hasData = true;
        rowArr.push(val);
      }
      if (hasData) rows.push(rowArr);
    }
    const name = `${state.workbook.name || "spreadsheet"}_${sheet.title}.json`;
    triggerDownload(new Blob([JSON.stringify(rows, null, 2)], { type: "application/json;charset=utf-8" }), name);
    notify(`Exported ${name}`);
  }

  function exportHtml() {
    const sheet = getActiveSheet();
    let trs = "";
    for (let r = 0; r < sheet.rows; r++) {
      let tds = "";
      let hasData = false;
      for (let c = 0; c < sheet.cols; c++) {
        const val = String(evalCell(sheet, r, c));
        if (val !== "") hasData = true;
        tds += `<td>${escXml(val).replace(/\n/g, "<br>")}</td>`;
      }
      if (hasData) trs += `<tr>${tds}</tr>\n`;
    }
    const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${escXml(sheet.title)}</title></head><body><table border="1" cellspacing="0" cellpadding="4">${trs}</table></body></html>`;
    const name = `${state.workbook.name || "spreadsheet"}_${sheet.title}.html`;
    triggerDownload(new Blob([html], { type: "text/html;charset=utf-8" }), name);
    notify(`Exported ${name}`);
  }

  function exportBinaryXls() {
    const bytes = window.Biff8.write(state.workbook.sheets, evalCell);
    const filename = `${state.workbook.name || "spreadsheet"}.xls`;
    triggerDownload(new Blob([bytes], { type: "application/vnd.ms-excel" }), filename);
    notify(`Exported ${filename}`);
  }

  function exportExcelXml(ext = "xml") {
    const worksheetsXml = state.workbook.sheets.map(s => {
      let rowsXml = "";
      for (let r = 0; r < s.rows; r++) {
        let cellsXml = "";
        let hasData = false;
        for (let c = 0; c < s.cols; c++) {
          const raw = s.cells[`${r},${c}`];
          if (raw === undefined || raw === "") continue;
          hasData = true;
          const val = evalCell(s, r, c);
          const fAttr = String(raw).startsWith("=") ? ` ss:Formula="=${escXml(String(raw).slice(1))}"` : "";
          const isNum = typeof val === "number" && !isNaN(val);
          const type = isNum ? "Number" : "String";
          cellsXml += `<Cell ss:Index="${c + 1}"${fAttr}><Data ss:Type="${type}">${escXml(val)}</Data></Cell>`;
        }
        if (hasData) rowsXml += `<Row ss:Index="${r + 1}">${cellsXml}</Row>\n`;
      }
      return `<Worksheet ss:Name="${escXml(s.title)}"><Table>${rowsXml}</Table></Worksheet>`;
    }).join("\n");

    const xml = `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
${worksheetsXml}
</Workbook>`;

    const filename = `${state.workbook.name || "spreadsheet"}.${ext}`;
    const mime = ext === "xls" ? "application/vnd.ms-excel;charset=utf-8" : "application/xml;charset=utf-8";
    triggerDownload(new Blob([xml], { type: mime }), filename);
    notify(`Exported ${filename}`);
  }

  function buildStoreZip(files, mime) {
    const crcTable = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      crcTable[i] = c;
    }
    const crc32 = buf => {
      let c = 0xffffffff;
      for (let i = 0; i < buf.length; i++) c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
      return (c ^ 0xffffffff) >>> 0;
    };

    const parts = [], central = [];
    let offset = 0;
    for (const f of files) {
      const nameB = utf8Encoder.encode(f.name);
      const dataB = utf8Encoder.encode(f.data);
      const crc = crc32(dataB);

      const lh = new Uint8Array(30 + nameB.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, 0x0800, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, dataB.length, true);
      lv.setUint32(22, dataB.length, true);
      lv.setUint16(26, nameB.length, true);
      lh.set(nameB, 30);

      const cd = new Uint8Array(46 + nameB.length);
      const cv = new DataView(cd.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, dataB.length, true);
      cv.setUint32(24, dataB.length, true);
      cv.setUint16(28, nameB.length, true);
      cv.setUint32(42, offset, true);
      cd.set(nameB, 46);

      parts.push(lh, dataB);
      central.push(cd);
      offset += lh.length + dataB.length;
    }
    const cdSize = central.reduce((s, c) => s + c.length, 0);
    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, offset, true);

    return new Blob([...parts, ...central, eocd], { type: mime });
  }

  function exportOds() {
    const tablesXml = state.workbook.sheets.map(s => {
      let rowsXml = "";
      for (let r = 0; r < s.rows; r++) {
        let cellsXml = "";
        let hasData = false;
        for (let c = 0; c < s.cols; c++) {
          const val = evalCell(s, r, c);
          if (val !== "") hasData = true;
          if (typeof val === "number") {
            cellsXml += `<table:table-cell office:value-type="float" office:value="${val}"><text:p>${val}</text:p></table:table-cell>`;
          } else {
            cellsXml += `<table:table-cell office:value-type="string"><text:p>${escXml(val)}</text:p></table:table-cell>`;
          }
        }
        if (hasData) rowsXml += `<table:table-row>${cellsXml}</table:table-row>`;
      }
      return `<table:table table:name="${escXml(s.title)}">${rowsXml}</table:table>`;
    }).join("");

    const zipFiles = [
      { name: "mimetype", data: "application/vnd.oasis.opendocument.spreadsheet" },
      { name: "META-INF/manifest.xml", data: `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>` },
      { name: "content.xml", data: `<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2"><office:body><office:spreadsheet>${tablesXml}</office:spreadsheet></office:body></office:document-content>` }
    ];
    const name = `${state.workbook.name || "spreadsheet"}.ods`;
    triggerDownload(buildStoreZip(zipFiles, "application/vnd.oasis.opendocument.spreadsheet"), name);
    notify(`Exported ${name}`);
  }

  function exportXlsx() {
    const sheets = state.workbook.sheets;
    const sheetOverrides = sheets.map((_, i) =>
      `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    ).join("");
    const wbSheets = sheets.map((s, i) =>
      `<sheet name="${escXml(s.title)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`
    ).join("");
    const wbRels = sheets.map((_, i) =>
      `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`
    ).join("");

    const zipFiles = [
      { name: "[Content_Types].xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${sheetOverrides}</Types>` },
      { name: "_rels/.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
      { name: "xl/workbook.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${wbSheets}</sheets></workbook>` },
      { name: "xl/_rels/workbook.xml.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRels}</Relationships>` }
    ];

    sheets.forEach((s, idx) => {
      const rowMap = new Map();
      for (const [k, raw] of Object.entries(s.cells)) {
        const [r, c] = k.split(",").map(Number);
        if (!rowMap.has(r)) rowMap.set(r, []);
        rowMap.get(r).push({ c, raw });
      }
      const rowsXml = [...rowMap.keys()].sort((a, b) => a - b).map(r => {
        const colsXml = rowMap.get(r).sort((a, b) => a.c - b.c).map(({ c, raw }) => {
          const ref = coordToRef(r, c);
          if (String(raw).startsWith("=")) {
            const val = evalCell(s, r, c);
            return `<c r="${ref}"><f>${escXml(String(raw).slice(1))}</f><v>${escXml(val)}</v></c>`;
          }
          if (!String(raw).includes("\n") && !isNaN(Number(raw)) && String(raw).trim() !== "") {
            return `<c r="${ref}"><v>${escXml(raw)}</v></c>`;
          }
          return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escXml(raw)}</t></is></c>`;
        }).join("");
        return `<row r="${r + 1}">${colsXml}</row>`;
      }).join("");

      zipFiles.push({
        name: `xl/worksheets/sheet${idx + 1}.xml`,
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rowsXml}</sheetData></worksheet>`
      });
    });

    const filename = `${state.workbook.name || "spreadsheet"}.xlsx`;
    const blob = buildStoreZip(zipFiles, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    triggerDownload(blob, filename);
    notify(`Saved ${filename} (Ctrl+S)`);
  }

  function importExcelXml(text) {
    const doc = new DOMParser().parseFromString(text, "application/xml");
    const wsList = [...doc.getElementsByTagNameNS("*", "Worksheet")];
    if (!wsList.length) throw new Error("Not a valid XML/SpreadsheetML file");

    const importedSheets = wsList.map((ws, idx) => {
      const name = ws.getAttribute("ss:Name") || ws.getAttribute("Name") || `Sheet${idx + 1}`;
      const sh = createSheetObj(name, 40, 40);
      let rIdx = 0;
      for (const rowEl of ws.getElementsByTagNameNS("*", "Row")) {
        const rAttr = rowEl.getAttribute("ss:Index") || rowEl.getAttribute("Index");
        if (rAttr) rIdx = parseInt(rAttr, 10) - 1;

        let cIdx = 0;
        for (const cellEl of rowEl.getElementsByTagNameNS("*", "Cell")) {
          const cAttr = cellEl.getAttribute("ss:Index") || cellEl.getAttribute("Index");
          if (cAttr) cIdx = parseInt(cAttr, 10) - 1;

          const fAttr = cellEl.getAttribute("ss:Formula") || cellEl.getAttribute("Formula");
          const dataEl = cellEl.getElementsByTagNameNS("*", "Data")[0];
          const val = fAttr ? fAttr : (dataEl ? dataEl.textContent : "");
          if (val !== "") {
            sh.cells[`${rIdx},${cIdx}`] = val;
            sh.rows = Math.max(sh.rows, rIdx + 5);
            sh.cols = Math.max(sh.cols, cIdx + 2);
          }
          cIdx++;
        }
        rIdx++;
      }
      return sh;
    });

    state.workbook.sheets = importedSheets;
    state.workbook.activeSheetId = importedSheets[0].id;
  }

  async function importOds(uint8) {
    const view = new DataView(uint8.buffer, uint8.byteOffset, uint8.byteLength);
    let eocd = -1;
    for (let i = uint8.length - 22; i >= Math.max(0, uint8.length - 65557); i--) {
      if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd === -1) throw new Error("Invalid .ODS file");

    const entries = view.getUint16(eocd + 10, true);
    let cd = view.getUint32(eocd + 16, true);
    let contentXml = null;

    for (let i = 0; i < entries; i++) {
      if (view.getUint32(cd, true) !== 0x02014b50) break;
      const method = view.getUint16(cd + 10, true);
      const compSize = view.getUint32(cd + 20, true);
      const nameLen = view.getUint16(cd + 28, true);
      const extraLen = view.getUint16(cd + 30, true);
      const commentLen = view.getUint16(cd + 32, true);
      const lhOff = view.getUint32(cd + 42, true);
      const name = utf8Decoder.decode(uint8.subarray(cd + 46, cd + 46 + nameLen));
      cd += 46 + nameLen + extraLen + commentLen;
      if (name !== "content.xml") continue;

      const lhName = view.getUint16(lhOff + 26, true);
      const lhExtra = view.getUint16(lhOff + 28, true);
      const dataStart = lhOff + 30 + lhName + lhExtra;
      const comp = uint8.subarray(dataStart, dataStart + compSize);

      if (method === 0) contentXml = utf8Decoder.decode(comp);
      else if (method === 8) {
        const ds = new DecompressionStream("deflate-raw");
        const w = ds.writable.getWriter();
        w.write(comp);
        w.close();
        contentXml = utf8Decoder.decode(new Uint8Array(await new Response(ds.readable).arrayBuffer()));
      }
      break;
    }

    if (!contentXml) throw new Error("No content.xml found in .ODS");
    const doc = new DOMParser().parseFromString(contentXml, "application/xml");
    const tables = [...doc.getElementsByTagNameNS("*", "table")];
    if (!tables.length) throw new Error("No sheets found in .ODS");

    const importedSheets = tables.map((tbl, idx) => {
      const name = tbl.getAttribute("table:name") || `Sheet${idx + 1}`;
      const sh = createSheetObj(name, 40, 40);
      let rIdx = 0;
      for (const rowEl of tbl.getElementsByTagNameNS("*", "table-row")) {
        const rRepeat = parseInt(rowEl.getAttribute("table:number-rows-repeated") || "1", 10);
        let cIdx = 0;
        for (const cellEl of rowEl.getElementsByTagNameNS("*", "table-cell")) {
          const cRepeat = parseInt(cellEl.getAttribute("table:number-columns-repeated") || "1", 10);
          const pEl = cellEl.getElementsByTagNameNS("*", "p")[0];
          const val = pEl ? pEl.textContent : "";
          if (val !== "") {
            for (let k = 0; k < Math.min(cRepeat, 50); k++) {
              sh.cells[`${rIdx},${cIdx + k}`] = val;
            }
            sh.rows = Math.max(sh.rows, rIdx + 5);
            sh.cols = Math.max(sh.cols, cIdx + Math.min(cRepeat, 10) + 1);
          }
          cIdx += cRepeat;
        }
        rIdx += rRepeat;
      }
      return sh;
    });

    state.workbook.sheets = importedSheets;
    state.workbook.activeSheetId = importedSheets[0].id;
  }

  async function importXlsx(uint8) {
    const view = new DataView(uint8.buffer, uint8.byteOffset, uint8.byteLength);
    let eocd = -1;
    for (let i = uint8.length - 22; i >= Math.max(0, uint8.length - 65557); i--) {
      if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd === -1) throw new Error("Invalid .XLSX file");

    const entries = view.getUint16(eocd + 10, true);
    let cd = view.getUint32(eocd + 16, true);
    const files = new Map();

    for (let i = 0; i < entries; i++) {
      if (view.getUint32(cd, true) !== 0x02014b50) break;
      const method = view.getUint16(cd + 10, true);
      const compSize = view.getUint32(cd + 20, true);
      const nameLen = view.getUint16(cd + 28, true);
      const extraLen = view.getUint16(cd + 30, true);
      const commentLen = view.getUint16(cd + 32, true);
      const lhOff = view.getUint32(cd + 42, true);
      const name = utf8Decoder.decode(uint8.subarray(cd + 46, cd + 46 + nameLen));
      cd += 46 + nameLen + extraLen + commentLen;
      if (name.endsWith("/") || !compSize) continue;

      const lhName = view.getUint16(lhOff + 26, true);
      const lhExtra = view.getUint16(lhOff + 28, true);
      const dataStart = lhOff + 30 + lhName + lhExtra;
      const comp = uint8.subarray(dataStart, dataStart + compSize);

      if (method === 0) files.set(name, comp);
      else if (method === 8) {
        const ds = new DecompressionStream("deflate-raw");
        const w = ds.writable.getWriter();
        w.write(comp);
        w.close();
        files.set(name, new Uint8Array(await new Response(ds.readable).arrayBuffer()));
      }
    }

    const parser = new DOMParser();
    const sharedStrings = [];
    if (files.has("xl/sharedStrings.xml")) {
      const ssDoc = parser.parseFromString(utf8Decoder.decode(files.get("xl/sharedStrings.xml")), "application/xml");
      for (const si of ssDoc.getElementsByTagNameNS("*", "si")) {
        sharedStrings.push(si.textContent || "");
      }
    }

    const sheetNames = [];
    if (files.has("xl/workbook.xml")) {
      const wbDoc = parser.parseFromString(utf8Decoder.decode(files.get("xl/workbook.xml")), "application/xml");
      for (const sh of wbDoc.getElementsByTagNameNS("*", "sheet")) {
        sheetNames.push(sh.getAttribute("name") || `Sheet${sheetNames.length + 1}`);
      }
    }

    const sheetPaths = [...files.keys()]
      .filter(k => /^xl\/worksheets\/sheet\d+\.xml$/.test(k))
      .sort((a, b) => parseInt(a.match(/\d+/)[0], 10) - parseInt(b.match(/\d+/)[0], 10));

    if (!sheetPaths.length) throw new Error("No worksheets found");

    const importedSheets = [];
    sheetPaths.forEach((path, idx) => {
      const doc = parser.parseFromString(utf8Decoder.decode(files.get(path)), "application/xml");
      const sh = createSheetObj(sheetNames[idx] || `Sheet${idx + 1}`, 40, 40);
      for (const cEl of doc.getElementsByTagNameNS("*", "c")) {
        const ref = cEl.getAttribute("r");
        const p = ref ? parseRef(ref) : null;
        if (!p) continue;
        sh.rows = Math.max(sh.rows, p.r + 5);
        sh.cols = Math.max(sh.cols, p.c + 2);

        const t = cEl.getAttribute("t");
        const fEl = cEl.getElementsByTagNameNS("*", "f")[0];
        const vEl = cEl.getElementsByTagNameNS("*", "v")[0];
        let cellVal = "";
        if (fEl && fEl.textContent) cellVal = "=" + fEl.textContent;
        else if (t === "s" && vEl) cellVal = sharedStrings[parseInt(vEl.textContent, 10)] || "";
        else if (t === "inlineStr") cellVal = cEl.textContent || "";
        else if (vEl) cellVal = vEl.textContent || "";

        if (cellVal !== "") {
          sh.cells[`${p.r},${p.c}`] = cellVal;
          const nlCount = cellVal.split("\n").length;
          if (nlCount > 1) {
            sh.rowHeights[p.r] = Math.max(sh.rowHeights[p.r] || 28, Math.min(260, nlCount * 19 + 10));
          }
        }
      }
      importedSheets.push(sh);
    });

    state.workbook.sheets = importedSheets;
    state.workbook.activeSheetId = importedSheets[0].id;
  }

  function parseCsvToSheet(text, title) {
    const delim = text.includes("\t") && !text.includes(",") ? "\t" : ",";
    const matrix = parseDelimitedMatrix(text, delim);
    const sh = createSheetObj(title, Math.max(40, matrix.length + 5), 40);

    matrix.forEach((cols, r) => {
      sh.cols = Math.max(sh.cols, cols.length);
      cols.forEach((val, c) => {
        if (val !== "") {
          sh.cells[`${r},${c}`] = val;
          const nlCount = val.split("\n").length;
          if (nlCount > 1) {
            sh.rowHeights[r] = Math.max(sh.rowHeights[r] || 28, Math.min(260, nlCount * 19 + 10));
          }
        }
      });
    });
    return sh;
  }

  const uploadInput = document.getElementById("uploadInput");
  if (uploadInput) {
    uploadInput.addEventListener("change", async (e) => {
      const file = e.target.files[0];
      e.target.value = "";
      if (!file) return;
      if (file.size > MAX_UPLOAD_BYTES) {
        return notify("File exceeds 600 KB memory cap", true);
      }
      try {
        const base = file.name.replace(/\.[^.]+$/, "");
        if (/\.xlsx$|\.xlsm$/i.test(file.name)) {
          await importXlsx(new Uint8Array(await file.arrayBuffer()));
          state.workbook.name = base;
        } else if (/\.ods$/i.test(file.name)) {
          await importOds(new Uint8Array(await file.arrayBuffer()));
          state.workbook.name = base;
        } else if (/\.xls$/i.test(file.name)) {
          const u8 = new Uint8Array(await file.arrayBuffer());
          if (u8[0] === 0xd0 && u8[1] === 0xcf && u8[2] === 0x11 && u8[3] === 0xe0) {
            const parsed = window.Biff8.read(u8);
            if (!parsed.length) throw new Error("No sheets found in binary .xls");
            state.workbook.sheets = parsed.map((p) => {
              const sh = createSheetObj(p.title, 40, 40);
              sh.cells = p.cells;
              for (const k of Object.keys(p.cells)) {
                const [r, c] = k.split(",").map(Number);
                sh.rows = Math.max(sh.rows, r + 5);
                sh.cols = Math.max(sh.cols, c + 2);
              }
              return sh;
            });
            state.workbook.activeSheetId = state.workbook.sheets[0].id;
          } else {
            importExcelXml(await file.text());
          }
          state.workbook.name = base;
        } else if (/\.xml$/i.test(file.name)) {
          importExcelXml(await file.text());
          state.workbook.name = base;
        } else if (/\.json$/i.test(file.name)) {
          const data = JSON.parse(await file.text());
          const sh = createSheetObj(base.slice(0, 20) || "Imported", 40, 40);
          if (Array.isArray(data)) {
            data.forEach((row, r) => {
              const vals = Array.isArray(row) ? row : Object.values(row);
              sh.rows = Math.max(sh.rows, r + 5);
              sh.cols = Math.max(sh.cols, vals.length);
              vals.forEach((v, c) => {
                if (v !== "" && v !== null && v !== undefined) sh.cells[`${r},${c}`] = String(v);
              });
            });
          }
          state.workbook.sheets.push(sh);
          state.workbook.activeSheetId = sh.id;
        } else if (/\.html?$/i.test(file.name)) {
          const doc = new DOMParser().parseFromString(await file.text(), "text/html");
          const sh = createSheetObj(base.slice(0, 20) || "Imported", 40, 40);
          [...doc.querySelectorAll("tr")].forEach((tr, r) => {
            const cells = [...tr.querySelectorAll("th,td")];
            sh.rows = Math.max(sh.rows, r + 5);
            sh.cols = Math.max(sh.cols, cells.length);
            cells.forEach((cell, c) => {
              const t = (cell.textContent || "").trim();
              if (t !== "") sh.cells[`${r},${c}`] = t;
            });
          });
          state.workbook.sheets.push(sh);
          state.workbook.activeSheetId = sh.id;
        } else {
          const text = await file.text();
          const sh = parseCsvToSheet(text, base.slice(0, 20) || "Imported");
          state.workbook.sheets.push(sh);
          state.workbook.activeSheetId = sh.id;
        }
        state.anchorRow = state.focusRow = 0;
        state.anchorCol = state.focusCol = 0;
        if (persistSession(true)) {
          pushUndo();
          app.renderAll();
          notify(`Loaded ${file.name}`);
        }
      } catch (err) {
        notify(`Error: ${err.message}`, true);
      }
    });
  }

  app.copySelection = copySelection;
  app.pasteClipboard = pasteClipboard;
  app.exportXlsx = exportXlsx;
  app.exportXls = exportBinaryXls;
  app.exportXml = () => exportExcelXml("xml");
  app.exportOds = exportOds;
  app.exportCsv = exportCsv;
  app.exportTsv = exportTsv;
  app.exportJson = exportJson;
  app.exportHtml = exportHtml;
})();
