
/* Robust Zero-Dependency Offline CFBF (OLE2) + BIFF8 (.xls) Reader & Writer */
window.Biff8 = (() => {
  const SECTOR = 512;
  const MINI_SECTOR = 64;
  const ENDOFCHAIN = 0xfffffffe;
  const FREESECT = 0xffffffff;
  const FATSECT = 0xfffffffd;
  const MAXREGSECT = 0xfffffffb;

  const utf16Dec = new TextDecoder("utf-16le");

  const ERR_MAP = {
    0x00: "#NULL!",
    0x07: "#DIV/0!",
    0x0f: "#VALUE!",
    0x17: "#REF!",
    0x1d: "#NAME?",
    0x24: "#NUM!",
    0x2a: "#N/A"
  };

  function encodeUtf16LE(str) {
    const raw = String(str);
    const out = new Uint8Array(raw.length * 2);
    for (let i = 0; i < raw.length; i++) {
      const code = raw.charCodeAt(i);
      out[i * 2] = code & 0xff;
      out[i * 2 + 1] = (code >> 8) & 0xff;
    }
    return out;
  }

  function decodeBiffChars(bytes, pos, charLen, is16Bit) {
    if (is16Bit) {
      return utf16Dec.decode(bytes.subarray(pos, pos + charLen * 2));
    }
    let s = "";
    const end = Math.min(bytes.length, pos + charLen);
    for (let i = pos; i < end; i++) s += String.fromCharCode(bytes[i]);
    return s;
  }

  function concatBytes(chunks) {
    let total = 0;
    for (const c of chunks) total += c.length;
    const out = new Uint8Array(total);
    let p = 0;
    for (const c of chunks) {
      out.set(c, p);
      p += c.length;
    }
    return out;
  }

  // --- CFBF (OLE2 Compound File Binary Format) Reader ---
  function readWorkbookStream(bytes) {
    if (bytes.length < 512) throw new Error("File too small to be a binary .xls");
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

    // OLE2 Signature: D0 CF 11 E0 A1 B1 1A E1
    if (dv.getUint32(0, true) !== 0xe011cfd0 || dv.getUint32(4, true) !== 0xe11ab1a1) {
      throw new Error("Invalid OLE2 header");
    }

    const secShift = dv.getUint16(30, true);
    const secSize = 1 << secShift; // 512 (v3) or 4096 (v4)
    const fatCount = dv.getUint32(44, true);
    const firstDirSec = dv.getUint32(48, true);
    const miniCutoff = dv.getUint32(56, true) || 4096;
    const firstMiniFatSec = dv.getUint32(60, true);
    const firstDifatSec = dv.getUint32(68, true);
    const difatCount = dv.getUint32(72, true);

    const secOff = (s) => (s + 1) * secSize;

    // Collect FAT sector indices from header + DIFAT chain
    const fatSectors = [];
    for (let i = 0; i < 109 && fatSectors.length < fatCount; i++) {
      const s = dv.getUint32(76 + i * 4, true);
      if (s <= MAXREGSECT) fatSectors.push(s);
    }

    let difatSec = firstDifatSec;
    const seenDifat = new Set();
    let dGuard = 0;
    while (difatSec <= MAXREGSECT && fatSectors.length < fatCount && dGuard++ <= difatCount + 4) {
      if (seenDifat.has(difatSec)) break;
      seenDifat.add(difatSec);
      const base = secOff(difatSec);
      if (base + secSize > bytes.length) break;
      const perSec = secSize / 4 - 1;
      for (let i = 0; i < perSec && fatSectors.length < fatCount; i++) {
        const s = dv.getUint32(base + i * 4, true);
        if (s <= MAXREGSECT) fatSectors.push(s);
      }
      difatSec = dv.getUint32(base + perSec * 4, true);
    }

    // Build FAT table
    const fat = [];
    for (const s of fatSectors) {
      const base = secOff(s);
      if (base + secSize > bytes.length) continue;
      for (let i = 0; i < secSize; i += 4) fat.push(dv.getUint32(base + i, true));
    }

    function readChain(startSec, maxLen = Infinity) {
      const chunks = [];
      let s = startSec;
      let total = 0;
      const seen = new Set();
      while (s <= MAXREGSECT && !seen.has(s) && total < maxLen) {
        seen.add(s);
        const start = secOff(s);
        if (start >= bytes.length) break;
        const slice = bytes.subarray(start, Math.min(bytes.length, start + secSize));
        chunks.push(slice);
        total += slice.length;
        s = fat[s] !== undefined ? fat[s] : ENDOFCHAIN;
      }
      const out = new Uint8Array(Math.min(total, maxLen));
      let pos = 0;
      for (const ch of chunks) {
        const n = Math.min(ch.length, out.length - pos);
        out.set(ch.subarray(0, n), pos);
        pos += n;
      }
      return out;
    }

    // Scan Directory Entries
    const dirBytes = readChain(firstDirSec);
    const dirDv = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
    let rootEntry = null;
    let wbEntry = null;

    for (let off = 0; off + 128 <= dirBytes.length; off += 128) {
      const nameLen = dirDv.getUint16(off + 64, true);
      if (nameLen < 2 || nameLen > 64) continue;
      const name = utf16Dec.decode(dirBytes.subarray(off, off + nameLen - 2)).toLowerCase();
      const type = dirBytes[off + 66];
      const startSec = dirDv.getUint32(off + 116, true);
      const sizeLow = dirDv.getUint32(off + 120, true);
      if (type === 5) rootEntry = { startSec, size: sizeLow };
      if (type === 2 && (name === "workbook" || name === "book")) {
        wbEntry = { startSec, size: sizeLow };
      }
    }

    if (!wbEntry) throw new Error("No Workbook/Book stream found in .xls file");

    if (wbEntry.size < miniCutoff && rootEntry && firstMiniFatSec <= MAXREGSECT) {
      const miniStream = readChain(rootEntry.startSec, rootEntry.size);
      const miniFatBytes = readChain(firstMiniFatSec);
      const mfDv = new DataView(miniFatBytes.buffer, miniFatBytes.byteOffset, miniFatBytes.byteLength);
      const out = new Uint8Array(wbEntry.size);
      let s = wbEntry.startSec;
      let pos = 0;
      const seen = new Set();
      while (s <= MAXREGSECT && !seen.has(s) && pos < wbEntry.size) {
        seen.add(s);
        const start = s * MINI_SECTOR;
        const n = Math.min(MINI_SECTOR, wbEntry.size - pos);
        if (start < miniStream.length) {
          out.set(miniStream.subarray(start, Math.min(miniStream.length, start + n)), pos);
        }
        pos += n;
        s = (s * 4 + 4 <= miniFatBytes.length) ? mfDv.getUint32(s * 4, true) : ENDOFCHAIN;
      }
      return out;
    }

    return readChain(wbEntry.startSec, wbEntry.size);
  }

  // --- BIFF8 Value & Record Decoders ---
  function decodeRK(rk) {
    const isDiv100 = (rk & 1) !== 0;
    const isInt = (rk & 2) !== 0;
    let val;
    if (isInt) {
      val = rk >> 2;
    } else {
      const buf = new ArrayBuffer(8);
      const dv = new DataView(buf);
      dv.setUint32(0, 0, true);
      dv.setUint32(4, rk & 0xfffffffc, true);
      val = dv.getFloat64(0, true);
    }
    return isDiv100 ? val / 100 : val;
  }

  function decodeBoolErr(val, isErr) {
    if (isErr) return ERR_MAP[val] || "#ERR!";
    return val ? "TRUE" : "FALSE";
  }

  function parseBIFF8(stream) {
    const dv = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
    const sheets = [];
    const sheetByOffset = new Map();
    const sst = [];
    let activeSheet = null;
    let inGlobals = true;
    let pendingFormulaCell = null; // For FORMULA followed by STRING (0x0207)

    let off = 0;
    while (off + 4 <= stream.length) {
      const recType = dv.getUint16(off, true);
      const recLen = dv.getUint16(off + 2, true);
      const dataStart = off + 4;
      const dataEnd = dataStart + recLen;
      if (dataEnd > stream.length) break;

      if (recType === 0x0809 && recLen >= 4) { // BOF
        pendingFormulaCell = null;
        const substream = dv.getUint16(dataStart + 2, true);
        if (substream === 0x0005) {
          inGlobals = true;
          activeSheet = null;
        } else if (substream === 0x0010) {
          inGlobals = false;
          activeSheet = sheetByOffset.get(off);
          if (!activeSheet) {
            activeSheet = { title: `Sheet${sheets.length + 1}`, cells: {} };
            sheets.push(activeSheet);
          }
        } else {
          inGlobals = false;
          activeSheet = null;
        }
      } else if (recType === 0x0085 && inGlobals && recLen >= 8) { // BOUNDSHEET
        const bofOff = dv.getUint32(dataStart, true);
        const nameLen = stream[dataStart + 6];
        const is16 = (stream[dataStart + 7] & 1) !== 0;
        const title = decodeBiffChars(stream, dataStart + 8, nameLen, is16) || `Sheet${sheets.length + 1}`;
        const sh = { title, cells: {} };
        sheets.push(sh);
        sheetByOffset.set(bofOff, sh);
      } else if (recType === 0x00fc && inGlobals && recLen >= 8) { // SST + CONTINUE
        const total = dv.getUint32(dataStart + 4, true);
        let p = dataStart + 8;
        let curEnd = dataEnd;
        let nextOff = dataEnd;

        const jumpContinue = (readEncodingByte) => {
          if (nextOff + 4 <= stream.length && dv.getUint16(nextOff, true) === 0x003c) {
            const cLen = dv.getUint16(nextOff + 2, true);
            p = nextOff + 4;
            curEnd = p + cLen;
            nextOff = curEnd;
            if (readEncodingByte && p < curEnd) {
              const flag = stream[p];
              p += 1;
              return (flag & 1) !== 0;
            }
            return null;
          }
          return null;
        };

        const skipBytes = (n) => {
          let rem = n;
          while (rem > 0) {
            if (p >= curEnd) {
              if (nextOff + 4 <= stream.length && dv.getUint16(nextOff, true) === 0x003c) {
                jumpContinue(false);
              } else break;
            }
            const take = Math.min(rem, curEnd - p);
            p += take;
            rem -= take;
          }
        };

        for (let i = 0; i < total; i++) {
          if (p + 3 > curEnd) {
            const res = jumpContinue(false);
            if (res === null && p + 3 > curEnd) break;
          }
          const charCount = dv.getUint16(p, true);
          const flags = stream[p + 2];
          p += 3;

          let is16 = (flags & 0x01) !== 0;
          const hasExt = (flags & 0x04) !== 0;
          const hasRich = (flags & 0x08) !== 0;

          let richRuns = 0;
          let extSize = 0;
          if (hasRich && p + 2 <= curEnd) {
            richRuns = dv.getUint16(p, true);
            p += 2;
          }
          if (hasExt && p + 4 <= curEnd) {
            extSize = dv.getUint32(p, true);
            p += 4;
          }

          let str = "";
          let rem = charCount;
          while (rem > 0) {
            if (p >= curEnd) {
              const newEnc = jumpContinue(true);
              if (newEnc === null) break;
              is16 = newEnc;
            }
            const bpc = is16 ? 2 : 1;
            const take = Math.min(rem, Math.floor((curEnd - p) / bpc));
            if (take <= 0) break;
            str += decodeBiffChars(stream, p, take, is16);
            p += take * bpc;
            rem -= take;
          }
          skipBytes(richRuns * 4 + extSize);
          sst.push(str);
        }

        off = nextOff;
        continue;
      } else if (activeSheet) {
        if (recType === 0x0207 && pendingFormulaCell && recLen >= 3) { // STRING (cached formula string)
          const len = dv.getUint16(dataStart, true);
          const is16 = (stream[dataStart + 2] & 1) !== 0;
          const val = decodeBiffChars(stream, dataStart + 3, len, is16);
          if (val !== "") activeSheet.cells[`${pendingFormulaCell.r},${pendingFormulaCell.c}`] = val;
          pendingFormulaCell = null;
          off = dataEnd;
          continue;
        }

        pendingFormulaCell = null;

        if (recType === 0x00fd && recLen >= 10) { // LABELSST
          const r = dv.getUint16(dataStart, true);
          const c = dv.getUint16(dataStart + 2, true);
          const idx = dv.getUint32(dataStart + 6, true);
          if (sst[idx] !== undefined && sst[idx] !== "") {
            activeSheet.cells[`${r},${c}`] = sst[idx];
          }
        } else if ((recType === 0x0204 || recType === 0x00d6) && recLen >= 9) { // LABEL / RSTRING
          const r = dv.getUint16(dataStart, true);
          const c = dv.getUint16(dataStart + 2, true);
          const len = dv.getUint16(dataStart + 6, true);
          const is16 = (stream[dataStart + 8] & 1) !== 0;
          const val = decodeBiffChars(stream, dataStart + 9, len, is16);
          if (val !== "") activeSheet.cells[`${r},${c}`] = val;
        } else if (recType === 0x0203 && recLen >= 14) { // NUMBER
          const r = dv.getUint16(dataStart, true);
          const c = dv.getUint16(dataStart + 2, true);
          activeSheet.cells[`${r},${c}`] = String(dv.getFloat64(dataStart + 6, true));
        } else if (recType === 0x027e && recLen >= 10) { // RK
          const r = dv.getUint16(dataStart, true);
          const c = dv.getUint16(dataStart + 2, true);
          activeSheet.cells[`${r},${c}`] = String(decodeRK(dv.getInt32(dataStart + 6, true)));
        } else if (recType === 0x00bd && recLen >= 6) { // MULRK
          const r = dv.getUint16(dataStart, true);
          const cFirst = dv.getUint16(dataStart + 2, true);
          const cLast = dv.getUint16(dataEnd - 2, true);
          let p = dataStart + 4;
          for (let c = cFirst; c <= cLast && p + 6 <= dataEnd - 2; c++, p += 6) {
            activeSheet.cells[`${r},${c}`] = String(decodeRK(dv.getInt32(p + 2, true)));
          }
        } else if (recType === 0x0205 && recLen >= 8) { // BOOLERR
          const r = dv.getUint16(dataStart, true);
          const c = dv.getUint16(dataStart + 2, true);
          activeSheet.cells[`${r},${c}`] = decodeBoolErr(stream[dataStart + 6], stream[dataStart + 7] !== 0);
        } else if (recType === 0x0006 && recLen >= 14) { // FORMULA cached value
          const r = dv.getUint16(dataStart, true);
          const c = dv.getUint16(dataStart + 2, true);
          const marker = dv.getUint16(dataStart + 12, true);
          if (marker !== 0xffff) {
            const num = dv.getFloat64(dataStart + 6, true);
            if (isFinite(num)) activeSheet.cells[`${r},${c}`] = String(num);
          } else {
            const fType = stream[dataStart + 6];
            if (fType === 0x00) {
              pendingFormulaCell = { r, c }; // Next record is STRING (0x0207)
            } else if (fType === 0x01) {
              activeSheet.cells[`${r},${c}`] = decodeBoolErr(stream[dataStart + 8], false);
            } else if (fType === 0x02) {
              activeSheet.cells[`${r},${c}`] = decodeBoolErr(stream[dataStart + 8], true);
            }
          }
        }
      }

      off = dataEnd;
    }

    return sheets.filter(Boolean);
  }

  // --- BIFF8 + CFBF Writer ---
  function makeRec(type, payload) {
    const out = new Uint8Array(4 + payload.length);
    const dv = new DataView(out.buffer);
    dv.setUint16(0, type, true);
    dv.setUint16(2, payload.length, true);
    out.set(payload, 4);
    return out;
  }

  function makeBOF(substream) {
    const b = new Uint8Array(16);
    const dv = new DataView(b.buffer);
    dv.setUint16(0, 0x0600, true); // BIFF8
    dv.setUint16(2, substream, true);
    return makeRec(0x0809, b);
  }

  function buildBIFF8(sheets, evalCell) {
    const sheetStreams = sheets.map((s) => {
      const recs = [makeBOF(0x0010)];
      for (const key of Object.keys(s.cells)) {
        const [r, c] = key.split(",").map(Number);
        const val = evalCell(s, r, c);
        if (val === "" || val === undefined) continue;

        if (typeof val === "number" && isFinite(val)) {
          const p = new Uint8Array(14);
          const dv = new DataView(p.buffer);
          dv.setUint16(0, r, true);
          dv.setUint16(2, c, true);
          dv.setUint16(4, 0, true);
          dv.setFloat64(6, val, true);
          recs.push(makeRec(0x0203, p)); // NUMBER
        } else {
          const text = String(val).slice(0, 32767);
          const strBytes = encodeUtf16LE(text);
          const p = new Uint8Array(9 + strBytes.length);
          const dv = new DataView(p.buffer);
          dv.setUint16(0, r, true);
          dv.setUint16(2, c, true);
          dv.setUint16(4, 0, true);
          dv.setUint16(6, text.length, true);
          p[8] = 1; // UTF-16LE
          p.set(strBytes, 9);
          recs.push(makeRec(0x0204, p)); // LABEL
        }
      }
      recs.push(makeRec(0x000a, new Uint8Array(0))); // EOF
      return concatBytes(recs);
    });

    const globalsHead = makeBOF(0x0005);
    const gEof = makeRec(0x000a, new Uint8Array(0));
    let gLen = globalsHead.length;

    const bsRecs = sheets.map((s) => {
      const title = s.title.slice(0, 31) || "Sheet";
      const nameB = encodeUtf16LE(title);
      const p = new Uint8Array(8 + nameB.length);
      p[6] = title.length;
      p[7] = 1; // UTF-16LE
      p.set(nameB, 8);
      const rec = makeRec(0x0085, p);
      gLen += rec.length;
      return rec;
    });
    gLen += gEof.length;

    let cursor = gLen;
    sheetStreams.forEach((ss, i) => {
      const dv = new DataView(bsRecs[i].buffer);
      dv.setUint32(4, cursor, true);
      cursor += ss.length;
    });

    const wbStream = concatBytes([globalsHead, ...bsRecs, gEof, ...sheetStreams]);
    return wrapInCFBF(wbStream);
  }

  function wrapInCFBF(wbStream) {
    // Keep Workbook >= 4096 bytes so it stays in the regular FAT chain (never mini-stream)
    const wbPadLen = Math.max(4096, Math.ceil(wbStream.length / SECTOR) * SECTOR);
    const wbSecCount = wbPadLen / SECTOR;
    const dirSec = 0;
    const wbStartSec = 1;
    const fatStartSec = 1 + wbSecCount;
    const fatSecCount = Math.ceil((fatStartSec + 1) / 128);
    const totalSecs = fatStartSec + fatSecCount;

    const out = new Uint8Array((1 + totalSecs) * SECTOR);
    const dv = new DataView(out.buffer);

    // CFBF Header
    dv.setUint32(0, 0xe011cfd0, true);
    dv.setUint32(4, 0xe11ab1a1, true);
    dv.setUint16(24, 0x003e, true);
    dv.setUint16(26, 0x0003, true); // v3 (512-byte sectors)
    dv.setUint16(28, 0xfffe, true);
    dv.setUint16(30, 9, true);      // 2^9 = 512
    dv.setUint16(32, 6, true);      // 2^6 = 64
    dv.setUint32(44, fatSecCount, true);
    dv.setUint32(48, dirSec, true);
    dv.setUint32(56, 4096, true);
    dv.setUint32(60, ENDOFCHAIN, true);
    dv.setUint32(68, ENDOFCHAIN, true);

    for (let i = 0; i < 109; i++) {
      dv.setUint32(76 + i * 4, i < fatSecCount ? fatStartSec + i : FREESECT, true);
    }

    // Directory (Sector 0)
    const dirOff = (1 + dirSec) * SECTOR;
    const writeDirName = (off, name) => {
      const b = encodeUtf16LE(name);
      out.set(b, off);
      dv.setUint16(off + 64, b.length + 2, true);
    };

    // Root Entry
    writeDirName(dirOff, "Root Entry");
    out[dirOff + 66] = 5;
    out[dirOff + 67] = 1;
    dv.setUint32(dirOff + 68, FREESECT, true);
    dv.setUint32(dirOff + 72, FREESECT, true);
    dv.setUint32(dirOff + 76, 1, true);
    dv.setUint32(dirOff + 116, ENDOFCHAIN, true);
    dv.setUint32(dirOff + 120, 0, true);

    // Workbook Entry
    const wbDir = dirOff + 128;
    writeDirName(wbDir, "Workbook");
    out[wbDir + 66] = 2;
    out[wbDir + 67] = 1;
    dv.setUint32(wbDir + 68, FREESECT, true);
    dv.setUint32(wbDir + 72, FREESECT, true);
    dv.setUint32(wbDir + 76, FREESECT, true);
    dv.setUint32(wbDir + 116, wbStartSec, true);
    dv.setUint32(wbDir + 120, wbStream.length, true);

    // Workbook Stream Data
    out.set(wbStream, (1 + wbStartSec) * SECTOR);

    // FAT Sectors
    const fatOff = (1 + fatStartSec) * SECTOR;
    for (let i = 0; i < fatSecCount * 128; i++) {
      dv.setUint32(fatOff + i * 4, FREESECT, true);
    }
    dv.setUint32(fatOff + dirSec * 4, ENDOFCHAIN, true);
    for (let i = 0; i < wbSecCount; i++) {
      dv.setUint32(fatOff + (wbStartSec + i) * 4, i === wbSecCount - 1 ? ENDOFCHAIN : wbStartSec + i + 1, true);
    }
    for (let i = 0; i < fatSecCount; i++) {
      dv.setUint32(fatOff + (fatStartSec + i) * 4, FATSECT, true);
    }

    return out;
  }

  return {
    read(uint8) {
      return parseBIFF8(readWorkbookStream(uint8));
    },
    write(sheets, evalCell) {
      return buildBIFF8(sheets, evalCell);
    }
  };
})();
